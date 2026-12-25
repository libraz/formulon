"""Every hand-written null gate of the facades reads the same keys as the ledger's `clearable:` tables.

`packages/npm/common.mjs` (shared by the native entry point) takes its null rules from the generated `PATCH_NULLABLE`
table. The places that cannot are the whole-record setters, which read a `null` as omitted on some keys. Each is
checked here against the ledger:

* every `refuseNullKeys` call, `nullable` binding and explicit `nullable` argument of `checkPatch` /
  `checkForwardedPatch` takes its set from `PATCH_NULLABLE`, except the one in `setSheetProtection`;
* every `withoutNulls` call takes `LEGEND_FIELDS` or `setSheetProtection`'s `fields`; `LEGEND_FIELDS` has exactly the
  keys of the legend record (the generated `Chart.setLegend` and `Chart.updateLegend` rows);
* `setSheetProtection`: its field and `strings(...)` sets together are the keys of `SheetProtectionPatch`, and its
  nullable strings plus the extra field are that record's `clearable:`;
* `DRAWING_PATCH_KEYS` is the writable keys of `DrawingPatch`, and `rawDrawingPatch` maps `null` on exactly its
  `clearable:` keys; a call that names a row source gates that row (`splitDrawingPatch` gates `Drawing.update`);
* every module-level `_CLEARABLE_*` / `*_CLEARABLE` tuple of `packages/python/formulon/*.py` is mapped to a patch
  record and equals its `clearable:`; so do the slicer literal of `_drawing.py` and the `_CF_PAYLOAD_PATCH` rows of
  `_sheet.py`;
* every clearable set that reaches `_refuse_none_keys` (directly or through `_given`, `_present`,
  `_encode_clearable_patch`, `_pack_pivot_patch`) resolves to those tuples: an inline literal, a set or `frozenset(...)`
  of literals, or a starred tuple is refused, and the `extra` keys of `_encode_clearable_patch` are keys of the
  record's `clearable:` or `read_only_keys`;
* every function that calls `_refuse_none_keys` is mapped to its patch record; its clearable set equals that record's
  `clearable:`, and a call with none takes only keys the record does not make clearable;
* a `public=` mapping renames a key to the py name the ledger gives that field of the record.
"""

from __future__ import annotations

import ast
import re
from typing import Dict, List, Optional, Set, Tuple

from .api_conventions import Ledger, load_ledger
from .patch_nullability import _balanced, _split_top
from .surface_files import NPM_COMMON_MJS, PYTHON_PKG_DIR, _read

_PREFIX = "facade-null-gates"
_SET_METHOD = "setSheetProtection"
_SET_SOURCE_RECORD = "SheetProtectionPatch"
_SET_SOURCE_ROW = "Sheet.updateSheetProtection"
_LEGEND_INPUT_ROW = "Chart.setLegend"
_LEGEND_PATCH_ROW = "Chart.updateLegend"
# Python module tuples of each facade file that name a clearable set, and the JS record each one equals. A module-level
# `_CLEARABLE_*` / `*_CLEARABLE` tuple of any file must be listed; so must any other tuple that reaches a clearable sink.
_PY_TUPLES = {
    "_drawing.py": {
        "_CLEARABLE_COMMON_NAMES": "DrawingPatch",
        "_CLEARABLE_SHAPE_NAMES": "ShapePatch",
        "_CLEARABLE_AXIS_NAMES": "ChartAxisPatch",
        "_CLEARABLE_DISPLAY_NAMES": "ChartDisplayPatch",
        "_CLEARABLE_SERIES_NAMES": "ChartSeriesPatch",
    },
    "_sheet.py": {
        "_CLEARABLE_VALIDATION_NAMES": "DataValidationPatch",
        "_CLEARABLE_PROTECTED_RANGE_NAMES": "ProtectedRangePatch",
        "_CLEARABLE_SPARKLINE_GROUP_NAMES": "SparklineGroupPatch",
        "_CLEARABLE_CF_RULE_NAMES": "ConditionalFormatPatch",
        "_CLEARABLE_PAGE_SETUP_NAMES": "PageSetupPatch",
        "_CLEARABLE_SHEET_PROTECTION_NAMES": "SheetProtectionPatch",
    },
    "_pivot.py": {"_PIVOT_OPTION_TEXTS": "PivotOptionsPatch"},
    "_pivot_codec.py": {
        "_PIVOT_FIELD_PATCH_CLEARABLE": "PivotFieldPatch",
        "_PIVOT_ITEM_PATCH_CLEARABLE": "PivotItemPatch",
        "_PIVOT_STYLE_PATCH_CLEARABLE": "PivotStyleOptionsPatch",
    },
    "_chart_codec.py": {
        "_LABELS_PATCH_CLEARABLE": "ChartLabelsPatch",
        "_MARKER_PATCH_CLEARABLE": "ChartMarkerPatch",
    },
    "_drawing_codec.py": {
        "_FILL_PATCH_CLEARABLE": "ChartFillPatch",
        "_LINE_PATCH_CLEARABLE": "ChartLinePatch",
    },
}
_CLEARABLE_NAME_RE = re.compile(r"^_CLEARABLE_|_CLEARABLE$")
# The calls that take a clearable set: `name -> (position of the clearable argument, position of `extra` or None)`.
# A keyword of the same name as the parameter is read too.
_SINKS = {
    "_refuse_none_keys": (1, None),
    "_encode_clearable_patch": (1, 5),
    "_given": (2, None),
    "_present": (3, None),
    "_pack_pivot_patch": (2, None),
}
# The parameters of a sink helper that hold the caller's clearable set or `extra`; its own body passes them on.
_SINK_PARAMS = {
    "_encode_clearable_patch": ("clearable", "extra"),
    "_given": ("clearable",),
    "_present": ("clearable",),
    "_pack_pivot_patch": ("clearable",),
}
# Functions that call `_refuse_none_keys` with a clearable set they were handed or read from a checked table.
_SINK_HELPERS = frozenset({*_SINK_PARAMS, "_cf_payload_fields"})
# `Class.method` of each function that calls `_refuse_none_keys` itself, and the patch record it gates.
_PY_PATCH_FUNCTIONS = {
    "Chart.update_legend": "ChartLegendPatch",
    "Pivot.update_grand_totals": "PivotGrandTotalsPatch",
    "Pivot.update_style_options": "PivotStyleOptionsPatch",
    "Pivot.update_options": "PivotOptionsPatch",
    "Pivot.update_field": "PivotFieldPatch",
    "Pivot.update_field_item": "PivotItemPatch",
    "PivotCache.update_options": "PivotCacheOptionsPatch",
    "Sheet.update_protected_range": "ProtectedRangePatch",
    "Sheet.update_validation": "DataValidationPatch",
    "Sheet.update_sheet_protection": "SheetProtectionPatch",
    "Sheet.update_format_defaults": "SheetFormatDefaultsPatch",
    "Sheet.update_threaded_comment": "ThreadedCommentPatch",
    "Sheet.update_sparkline_group": "SparklineGroupPatch",
    "Sheet.update_view": "SheetViewPatch",
    "Sheet.update_page_setup": "PageSetupPatch",
    "Sheet.update_page_margins": "PageMarginsPatch",
    "Sheet.update_print_options": "PrintOptionsPatch",
    "Sheet.update_header_footer": "HeaderFooterPatch",
    "Sheet.update_cf_rule": "ConditionalFormatPatch",
    "Table.update": "TablePatch",
    "Table.update_style_options": "TableStyleOptionsPatch",
    "Workbook.update_iterative": "IterativeSettingsPatch",
}
# The _sheet.py table whose rows read `(record, input, patch name, keys, clearable keys)`.
_PY_PAYLOAD_TABLE = "_CF_PAYLOAD_PATCH"
# `class.method` of _drawing.py whose `clearable=` expression is the common keys plus the kind's own, and the records
# those keys come from.
_PY_UPDATES = {
    ("Drawing", "update"): ("DrawingPatch",),
    ("Picture", "update"): ("DrawingPatch", "PicturePatch"),
    ("Shape", "update"): ("DrawingPatch", "ShapePatch"),
    ("Slicer", "update"): ("DrawingPatch", "SlicerPatch"),
}
# Functions of common.mjs that gate one record by a row other than their own `where`, and that row.
_FUNCTION_ROWS = {"splitDrawingPatch": "Drawing.update"}
# A null set taken from the generated table: `tableEntry(PATCH_NULLABLE, ...)` or `PATCH_NULLABLE[...]`.
_FROM_TABLE_RE = re.compile(r"\s*(?:tableEntry\(\s*PATCH_NULLABLE\b|PATCH_NULLABLE\[)")
_FIELD_HELPERS = frozenset({"bools", "numbers", "strings", "objects"})
_STRING_RE = re.compile(r"'([^']*)'")


def _camel(snake: str) -> str:
    return re.sub(r"_([a-z0-9])", lambda m: m.group(1).upper(), snake)


def _line(text: str, index: int) -> int:
    return text.count("\n", 0, index) + 1


def _call_args(text: str, open_at: int) -> List[str]:
    return _split_top(_balanced(text, open_at), ",")


def _method_span(text: str, name: str) -> Optional[range]:
    """The offsets of the body of the class method `name(...) { ... }`."""
    match = re.search(rf"\n\s+{re.escape(name)}\([^)]*\)\s*\{{", text)
    if match is None:
        return None
    return range(match.end(), match.end() + len(_balanced(text, match.end() - 1)))


def _function_start(text: str, index: int) -> int:
    """The offset of the nearest top-level `function` declaration before `index`."""
    return text.rfind("\nfunction ", 0, index)


def _row(text: str, table: str, key: str) -> Optional[str]:
    """The expression of `'key': <expr>` in the `const TABLE = Object.freeze({ ... })` of `text`."""
    start = text.find(f"const {table} = Object.freeze({{")
    if start < 0:
        return None
    body = _balanced(text, text.index("(", start))
    match = re.search(rf"'{re.escape(key)}':\s*", body)
    if match is None:
        return None
    rest = body[match.end() :]
    parts = _split_top(rest, ",")
    return parts[0] if parts else None


def _key_row(text: str, table: str, key: str) -> Optional[Set[str]]:
    """The key list of a generated `[position, [keys...]]` row."""
    expr = _row(text, table, key)
    if expr is None:
        return None
    return set(_STRING_RE.findall(expr.split("[", 2)[-1]))


def _field_keys(expr: str) -> Set[str]:
    """The keys of a `{ ...bools('a'), b: 'number' }` / `strings('a')` / `{ ...PATCH_FIELDS[x], c: 'number' }` field
    expression, a spread of anything else not counting."""
    expr = expr.strip()
    if expr.startswith("{"):
        keys: Set[str] = set()
        for part in _split_top(expr[1:-1], ","):
            if part.startswith("..."):
                keys |= _field_keys(part[3:])
            else:
                keys.add(part.split(":", 1)[0].strip().strip("'"))
        return keys
    match = re.match(r"(\w+)\(", expr)
    if match and match.group(1) in _FIELD_HELPERS:
        return set(_STRING_RE.findall(_balanced(expr, match.end() - 1)))
    return set()


def _check_sources(text: str, problems: List[str]) -> None:
    """Gate 1: where each null set of the facade comes from."""
    allowed = _method_span(text, _SET_METHOD) or range(0)
    for match in re.finditer(r"(?<!function )\brefuseNullKeys\(", text):
        args = _call_args(text, match.end() - 1)
        source = args[2] if len(args) > 2 else ""
        line = _line(text, match.start())
        if source == "nullable":
            start = _function_start(text, match.start())
            bound = list(re.finditer(r"\bnullable\s*(?:\?\?)?=\s*([^;]*)", text[start : match.start()]))
            if not (bound and _FROM_TABLE_RE.match(bound[-1].group(1))):
                problems.append(
                    f"{_PREFIX}: common.mjs:{line}: refuseNullKeys reads a `nullable` not bound from PATCH_NULLABLE"
                )
        elif not _FROM_TABLE_RE.match(source):
            problems.append(
                f"{_PREFIX}: common.mjs:{line}: refuseNullKeys takes its nullable set from `{source}`, "
                "not a PATCH_NULLABLE row"
            )
        row = _STRING_RE.search(source) if source.startswith("tableEntry") else None
        row_source = _STRING_RE.search(args[3]) if len(args) > 3 else None
        if row and row_source and row.group(1) != row_source.group(1):
            problems.append(
                f"{_PREFIX}: common.mjs:{line}: refuseNullKeys gates row {row.group(1)} but words its errors "
                f"from {row_source.group(1)}"
            )
        owner = text.rfind("\nfunction ", 0, match.start())
        named = re.match(r"\nfunction (\w+)", text[owner:])
        expected = _FUNCTION_ROWS.get(named.group(1)) if named else None
        if expected is not None and (row is None or row.group(1) != expected):
            problems.append(
                f"{_PREFIX}: common.mjs:{line}: {named.group(1)} must gate the PATCH_NULLABLE row {expected}"
            )
    for match in re.finditer(r"\b(?:const|let)\s+nullable\s*=\s*([^;]+);", text):
        if "PATCH_NULLABLE" in match.group(1) or match.start() in allowed:
            continue
        problems.append(
            f"{_PREFIX}: common.mjs:{_line(text, match.start())}: `nullable` is bound to `{match.group(1).strip()}`, "
            "not a PATCH_NULLABLE row"
        )
    for match in re.finditer(r"(?<!function )\b(?:checkPatch|checkForwardedPatch)\(", text):
        args = _call_args(text, match.end() - 1)
        explicit = args[3] if len(args) > 3 else "undefined"
        if explicit in ("undefined", "nullable") or "PATCH_NULLABLE" in explicit or match.start() in allowed:
            continue
        problems.append(
            f"{_PREFIX}: common.mjs:{_line(text, match.start())}: a null set of `{explicit}` is passed "
            "beside PATCH_NULLABLE"
        )


def _check_drawing_common(text: str, ledger: Ledger, problems: List[str]) -> None:
    """Gate 5: the common drawing keys `splitDrawingPatch` and `rawDrawingPatch` know."""
    declared = re.search(r"const DRAWING_PATCH_KEYS = Object\.freeze\((\{.*?\})\);", text, re.S)
    row = _key_row(text, "PATCH_KEYS", "Drawing.update")
    read_only = _key_row(text, "READ_ONLY_KEYS", "Drawing.update") or set()
    if declared is None or row is None:
        problems.append(f"{_PREFIX}: common.mjs declares no DRAWING_PATCH_KEYS or no Drawing.update key row")
    elif _field_keys(declared.group(1)) != row - read_only:
        problems.append(
            f"{_PREFIX}: DRAWING_PATCH_KEYS is {sorted(_field_keys(declared.group(1)))}, DrawingPatch writes "
            f"{sorted(row - read_only)}"
        )
    raw = re.search(r"\nfunction rawDrawingPatch\(common\) \{(.*?)\n\}", text, re.S)
    clearable = _clearable(ledger, "DrawingPatch")
    if raw is None:
        problems.append(f"{_PREFIX}: common.mjs has no rawDrawingPatch")
    elif clearable is not None:
        mapped = set(re.findall(r"common\.(\w+) === null", raw.group(1)))
        if mapped != {_camel(k) for k in clearable}:
            problems.append(
                f"{_PREFIX}: rawDrawingPatch maps null of {sorted(mapped)}, DrawingPatch clearable is "
                f"{sorted(_camel(k) for k in clearable)}"
            )


def _check_legend(text: str, problems: List[str]) -> None:
    """Gate 2: `withoutNulls` fields and the legend record."""
    allowed = _method_span(text, _SET_METHOD) or range(0)
    for match in re.finditer(r"(?<!function )\bwithoutNulls\(", text):
        args = _call_args(text, match.end() - 1)
        fields = args[1] if len(args) > 1 else ""
        if fields == "LEGEND_FIELDS" or (fields == "fields" and match.start() in allowed):
            continue
        problems.append(f"{_PREFIX}: common.mjs:{_line(text, match.start())}: withoutNulls reads `{fields}`")
    declared = re.search(r"const LEGEND_FIELDS = Object\.freeze\((\{.*?\})\);", text, re.S)
    if declared is None:
        problems.append(f"{_PREFIX}: common.mjs declares no LEGEND_FIELDS")
        return
    literal = _field_keys(declared.group(1))
    for table, key in (("INPUT_KEYS", _LEGEND_INPUT_ROW), ("PATCH_KEYS", _LEGEND_PATCH_ROW)):
        record = _key_row(text, table, key)
        if record is None:
            problems.append(f"{_PREFIX}: {table} has no row for {key}")
        elif record != literal:
            problems.append(
                f"{_PREFIX}: LEGEND_FIELDS is {sorted(literal)}, the legend record of {key} is {sorted(record)}"
            )


def _check_protection(text: str, ledger: Ledger, problems: List[str]) -> None:
    """Gate 3: the literal sets of `setSheetProtection`."""
    span = _method_span(text, _SET_METHOD)
    if span is None:
        problems.append(f"{_PREFIX}: common.mjs has no {_SET_METHOD}")
        return
    body = text[span.start : span.stop]
    fields = re.search(r"const fields = (\{.*?\});", body, re.S)
    nullable = re.search(r"const nullable = ([^;]+);", body)
    row = _row(text, "PATCH_FIELDS", _SET_SOURCE_ROW)
    record = _key_row(text, "PATCH_KEYS", _SET_SOURCE_ROW)
    if not (fields and nullable and row is not None and record is not None):
        problems.append(f"{_PREFIX}: {_SET_METHOD} no longer declares `fields` and `nullable` literals")
        return
    extras = _field_keys(fields.group(1))
    held = _field_keys(row) | extras
    strings = _field_keys(nullable.group(1))
    if held | strings != record:
        problems.append(
            f"{_PREFIX}: {_SET_METHOD} reads fields {sorted(held)} and strings {sorted(strings)}; "
            f"{_SET_SOURCE_RECORD} is {sorted(record)}"
        )
    clearable = _clearable(ledger, _SET_SOURCE_RECORD)
    if clearable is not None and strings | extras != {_camel(k) for k in clearable}:
        problems.append(
            f"{_PREFIX}: {_SET_METHOD} lets {sorted(strings | extras)} read null, "
            f"{_SET_SOURCE_RECORD} clearable is {sorted(_camel(k) for k in clearable)}"
        )


def _patch_entry(ledger: Ledger, js: str) -> Optional[dict]:
    for entry in ledger.entries.values():
        if entry.get("kind") == "record" and entry.get("role") == "patch" and entry.get("js") == js:
            return entry
    return None


def _clearable(ledger: Ledger, js: str) -> Optional[Set[str]]:
    entry = _patch_entry(ledger, js)
    return None if entry is None else set(entry.get("clearable") or [])


def _literal_names(node: ast.AST, tuples: Dict[str, Set[str]]) -> Optional[Set[str]]:
    """The string members of a tuple literal, a module tuple name or a `+` of them."""
    if isinstance(node, ast.Name):
        return tuples.get(node.id)
    if isinstance(node, (ast.Tuple, ast.List)) and all(isinstance(e, ast.Constant) for e in node.elts):
        return {e.value for e in node.elts if isinstance(e.value, str)}
    if isinstance(node, ast.BinOp) and isinstance(node.op, ast.Add):
        left, right = _literal_names(node.left, tuples), _literal_names(node.right, tuples)
        return None if left is None or right is None else left | right
    return None


class _Unresolved(Exception):
    """A clearable expression that does not resolve to a checked tuple."""


def _snake(camel: str) -> str:
    return re.sub(r"(?<!^)([A-Z])", lambda m: "_" + m.group(1).lower(), camel).lower()


def _walk_calls(tree: ast.AST):
    """`(call, Class.method name, innermost function)` of every call below `tree`."""

    def visit(node: ast.AST, stack: List[str], func: Optional[ast.AST]):
        for child in ast.iter_child_nodes(node):
            if isinstance(child, ast.ClassDef):
                yield from visit(child, stack + [child.name], func)
            elif isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)):
                yield from visit(child, stack + [child.name], child)
            else:
                if isinstance(child, ast.Call):
                    yield child, ".".join(stack), func
                yield from visit(child, stack, func)

    yield from visit(tree, [], None)


def _callee(call: ast.Call) -> str:
    """The name a call goes by: `f(...)` and `module.f(...)` both give `f`."""
    func = call.func
    return func.id if isinstance(func, ast.Name) else func.attr if isinstance(func, ast.Attribute) else ""


def _argument(call: ast.Call, position: int, keyword: str) -> Optional[ast.expr]:
    if len(call.args) > position:
        return call.args[position]
    return next((kw.value for kw in call.keywords if kw.arg == keyword), None)


def _local_values(func: Optional[ast.AST], name: str) -> List[ast.expr]:
    """The expressions assigned to the local `name` in `func`; a tuple-unpacked name gives the whole right side."""
    out: List[ast.expr] = []
    for node in ast.walk(func) if func is not None else ():
        if not isinstance(node, ast.Assign):
            continue
        for target in node.targets:
            names = target.elts if isinstance(target, ast.Tuple) else [target]
            if any(isinstance(t, ast.Name) and t.id == name for t in names):
                out.append(node.value)
    return out


def _is_payload_row(node: ast.expr) -> bool:
    return isinstance(node, ast.Subscript) and getattr(node.value, "id", "") == _PY_PAYLOAD_TABLE


_Alt = Tuple[frozenset, Tuple[str, ...]]  # the keys of one resolved clearable set and the records its tuples equal


def _resolve(
    node: ast.expr,
    func: Optional[ast.AST],
    qualname: str,
    tuples: Dict[str, Set[str]],
    records: Dict[str, str],
    allow_literal: bool,
) -> List[_Alt]:
    """The alternatives a clearable expression can take, each a key set and the records its tuples equal."""
    if isinstance(node, ast.Constant) and node.value is None:
        return [(frozenset(), ())]
    if isinstance(node, ast.Name):
        if node.id in tuples:
            return [(frozenset(tuples[node.id]), (records[node.id],))]
        if node.id in _SINK_PARAMS.get(qualname.rsplit(".", 1)[-1], ()):
            return [(frozenset(), ())]
        values = _local_values(func, node.id)
        if values and all(_is_payload_row(v) for v in values):
            return [(frozenset(), ())]
        out: List[_Alt] = []
        for value in values:
            out += _resolve(value, func, qualname, tuples, records, allow_literal)
        if out:
            return out
        raise _Unresolved(f"`{node.id}` is not a mapped clearable tuple")
    if isinstance(node, ast.IfExp):
        return _resolve(node.body, func, qualname, tuples, records, allow_literal) + _resolve(
            node.orelse, func, qualname, tuples, records, allow_literal
        )
    if isinstance(node, ast.BinOp) and isinstance(node.op, ast.Add):
        left = _resolve(node.left, func, qualname, tuples, records, allow_literal)
        right = _resolve(node.right, func, qualname, tuples, records, allow_literal)
        return [(a | c, ar + cr) for a, ar in left for c, cr in right]
    if isinstance(node, (ast.Tuple, ast.List, ast.Set)):
        if not node.elts:
            return [(frozenset(), ())]
        if any(isinstance(e, ast.Starred) for e in node.elts):
            params = _SINK_PARAMS.get(qualname.rsplit(".", 1)[-1], ())
            if all(isinstance(e, ast.Starred) and getattr(e.value, "id", "") in params for e in node.elts):
                return [(frozenset(), ())]
            raise _Unresolved("takes a starred clearable tuple; name one module `_CLEARABLE_*` tuple")
        if allow_literal and all(isinstance(e, ast.Constant) for e in node.elts):
            return [(frozenset(e.value for e in node.elts), ())]
    if isinstance(node, ast.Call) and getattr(node.func, "id", "") in ("set", "frozenset", "tuple", "list"):
        if not node.args:
            return [(frozenset(), ())]
    if isinstance(node, (ast.Tuple, ast.List, ast.Set, ast.Call)):
        raise _Unresolved("takes an inline clearable literal; name a module `_CLEARABLE_*` tuple")
    raise _Unresolved(f"takes `{ast.unparse(node)}`, which is not a mapped clearable tuple")


def _keys_of(node: Optional[ast.expr], func: Optional[ast.AST]) -> Optional[Set[str]]:
    """The literal keys of a dict literal or a `{k: v for k, v in (("a", ...), ...)}` comprehension, else None."""
    if isinstance(node, ast.Dict):
        if any(not isinstance(k, ast.Constant) for k in node.keys):
            return None
        return {k.value for k in node.keys}
    if isinstance(node, ast.DictComp) and len(node.generators) == 1 and isinstance(node.generators[0].iter, ast.Tuple):
        rows = node.generators[0].iter.elts
        if all(isinstance(r, ast.Tuple) and r.elts and isinstance(r.elts[0], ast.Constant) for r in rows):
            return {r.elts[0].value for r in rows}
        return None
    if isinstance(node, ast.Name):
        found = [_keys_of(v, func) for v in _local_values(func, node.id)]
        decoded = [k for k in found if k is not None]
        return set().union(*decoded) if decoded else None
    return None


def _field_py_names(ledger: Ledger, record_js: str, key: str) -> Set[str]:
    """The py names the ledger gives the field of `record_js` that the facade's `key` stands for."""
    out: Set[str] = set()
    for entry in ledger.entries.values():
        if entry.get("kind") != "field":
            continue
        owner = ledger.entries.get(str(entry.get("record")), {})
        was = entry.get("was") or {}
        if owner.get("js") != record_js or key not in (entry.get("c"), entry.get("js"), was.get("js"), was.get("c")):
            continue
        py = entry.get("py")
        js = entry.get("js")
        if isinstance(py, str):
            out.add(py)
        elif isinstance(js, str):
            out.add(_snake(js))
    return out


def _check_public(
    where: str, value: ast.expr, tree: ast.Module, record: str, ledger: Ledger, problems: List[str]
) -> None:
    """A `public=` mapping gives each record key the py name the ledger gives that field."""
    if isinstance(value, ast.Name):
        found = [
            n.value
            for n in tree.body
            if isinstance(n, ast.Assign) and any(getattr(t, "id", "") == value.id for t in n.targets)
        ]
        value = found[-1] if found else value
    if not (
        isinstance(value, ast.Dict)
        and all(isinstance(e, ast.Constant) and isinstance(e.value, str) for e in (*value.keys, *value.values))
    ):
        problems.append(f"{_PREFIX}: {where}: `public=` is not a module dict of string literals")
        return
    base = record[: -len("Patch")] if record.endswith("Patch") else record
    for key, name in zip(value.keys, value.values):
        names = _field_py_names(ledger, base, key.value)
        if name.value not in names:
            problems.append(
                f"{_PREFIX}: {where}: `public=` names {key.value!r} as {name.value!r}, the ledger's py name for "
                f"that key of {base} is {sorted(names) or 'not declared'}"
            )


def _check_clearable_calls(
    file: str,
    tree: ast.Module,
    module_tuples: Dict[str, Set[str]],
    tuples: Dict[str, Set[str]],
    records: Dict[str, str],
    ledger: Ledger,
    seen: Set[str],
    problems: List[str],
) -> None:
    """Every clearable set reaching a null refusal is a mapped tuple and agrees with the record of its function."""
    for node in tree.body:
        if isinstance(node, ast.ImportFrom):
            for alias in node.names:
                if alias.name in _SINKS and alias.asname not in (None, alias.name):
                    problems.append(
                        f"{_PREFIX}: {file}:{node.lineno}: {alias.name} is imported as {alias.asname}, "
                        "which hides its calls from this check"
                    )
    for call, qualname, func in _walk_calls(tree):
        sink = _callee(call)
        if sink not in _SINKS:
            continue
        where = f"{file}:{call.lineno}"
        position, extra_position = _SINKS[sink]
        clearable = _argument(call, position, "clearable")
        verified = qualname in {f"{c}.{m}" for c, m in _PY_UPDATES}
        try:
            alternatives = (
                [(frozenset(), ())]
                if clearable is None
                else _resolve(clearable, func, qualname, tuples, records, verified)
            )
        except _Unresolved as unresolved:
            problems.append(f"{_PREFIX}: {where}: {sink} {unresolved}")
            continue
        extra = _argument(call, extra_position, "extra") if extra_position is not None else None
        if extra is not None:
            extra_keys: Optional[Set[str]] = None
            if isinstance(extra, ast.Name) and extra.id in module_tuples:
                extra_keys = module_tuples[extra.id]
            elif isinstance(extra, ast.Name) and extra.id in _SINK_PARAMS.get(qualname.rsplit(".", 1)[-1], ()):
                extra_keys = set()
            if extra_keys is None:
                problems.append(f"{_PREFIX}: {where}: {sink} takes an inline `extra` literal; name a module tuple")
            for _keys, names in alternatives if extra_keys else ():
                allowed: Set[str] = set()
                for record in names:
                    entry = _patch_entry(ledger, record) or {}
                    allowed |= set(entry.get("clearable") or [])
                    allowed |= {k.split(".")[0] for k in entry.get("read_only_keys") or []}
                if names and not extra_keys <= allowed:
                    problems.append(
                        f"{_PREFIX}: {where}: {sink} lets {sorted(extra_keys - allowed)} through as `extra`; "
                        f"{' / '.join(names)} has no such clearable or read-only key"
                    )
        if sink != "_refuse_none_keys" or qualname.rsplit(".", 1)[-1] in _SINK_HELPERS:
            continue
        seen.add(qualname)
        record = _PY_PATCH_FUNCTIONS.get(qualname)
        expected = _clearable(ledger, record) if record else None
        if expected is None:
            problems.append(
                f"{_PREFIX}: {where}: {qualname or 'module code'} calls _refuse_none_keys but is not mapped to a "
                "patch record in _PY_PATCH_FUNCTIONS"
            )
            continue
        for keys, _names in alternatives:
            if keys:
                if keys != expected:
                    problems.append(
                        f"{_PREFIX}: {where}: {qualname} clears {sorted(keys)}, {record} clearable is {sorted(expected)}"
                    )
            elif expected:
                taken = _keys_of(call.args[0], func) if call.args else None
                if taken is None:
                    problems.append(
                        f"{_PREFIX}: {where}: {qualname} passes no clearable set and its keys are not literal; "
                        f"{record} clears {sorted(expected)}: pass its tuple or `()` with literal keys"
                    )
                elif taken & expected:
                    problems.append(
                        f"{_PREFIX}: {where}: {qualname} passes no clearable set but takes {sorted(taken & expected)}, "
                        f"which {record} clears"
                    )
        public = next((kw.value for kw in call.keywords if kw.arg == "public"), None)
        if public is not None:
            _check_public(where, public, tree, record, ledger, problems)


def _check_payload_table(tree: ast.Module, ledger: Ledger, problems: List[str]) -> None:
    """The per-payload rows of `_CF_PAYLOAD_PATCH` give the `clearable:` of the patch record they name."""
    table = None
    for node in tree.body:
        target = node.target if isinstance(node, ast.AnnAssign) else getattr(node, "targets", [None])[0]
        if isinstance(target, ast.Name) and target.id == _PY_PAYLOAD_TABLE and isinstance(node.value, ast.Dict):
            table = node.value
    if table is None:
        problems.append(f"{_PREFIX}: _sheet.py no longer declares {_PY_PAYLOAD_TABLE}")
        return
    for key, row in zip(table.keys, table.values):
        names = _literal_names(row.elts[4], {}) if isinstance(row, ast.Tuple) and len(row.elts) == 5 else None
        patch = row.elts[2] if isinstance(row, ast.Tuple) and len(row.elts) == 5 else None
        if names is None or not isinstance(patch, ast.Constant):
            problems.append(f"{_PREFIX}: _sheet.py {_PY_PAYLOAD_TABLE} has a row that is not a literal five-tuple")
            continue
        expected = _clearable(ledger, str(patch.value))
        if expected is None:
            expected = set()
        if names != expected:
            problems.append(
                f"{_PREFIX}: _sheet.py {_PY_PAYLOAD_TABLE}[{ast.literal_eval(key)!r}] clears {sorted(names)}, "
                f"{patch.value} clearable is {sorted(expected)}"
            )


def _check_python(sources: Dict[str, str], ledger: Ledger, problems: List[str]) -> None:
    """Gate 4: the clearable tuples and calls of the Python facade, and the kind updates of _drawing.py."""
    trees = {file: ast.parse(source) for file, source in sources.items()}
    tuples: Dict[str, Set[str]] = {}
    records: Dict[str, str] = {}
    module_tuples: Dict[str, Dict[str, Set[str]]] = {}
    mapped = {name: (file, js) for file, rows in _PY_TUPLES.items() for name, js in rows.items()}
    for file, tree in trees.items():
        found: Dict[str, Set[str]] = module_tuples.setdefault(file, {})
        for node in tree.body:
            if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
                name = node.targets[0].id
                names = _literal_names(node.value, found)
                if names is not None:
                    found[name] = names
                if name in mapped and mapped[name][0] == file and names is not None:
                    tuples[name] = names
                    records[name] = mapped[name][1]
                if _CLEARABLE_NAME_RE.search(name) and name not in mapped:
                    problems.append(
                        f"{_PREFIX}: {file}:{node.lineno}: {name} is a clearable tuple with no record in _PY_TUPLES"
                    )
    for name, (file, js) in mapped.items():
        expected = _clearable(ledger, js)
        if file not in trees:
            continue
        if name not in tuples:
            problems.append(f"{_PREFIX}: {file} no longer declares {name}")
        elif expected is not None and tuples[name] != expected:
            problems.append(f"{_PREFIX}: {file} {name} is {sorted(tuples[name])}, {js} clearable is {sorted(expected)}")
    seen: Set[str] = set()
    for file, tree in trees.items():
        _check_clearable_calls(file, tree, module_tuples[file], tuples, records, ledger, seen, problems)
        if file == "_sheet.py":
            _check_payload_table(tree, ledger, problems)
    for qualname in sorted(set(_PY_PATCH_FUNCTIONS) - seen):
        problems.append(f"{_PREFIX}: _PY_PATCH_FUNCTIONS maps {qualname}, which calls no _refuse_none_keys")
    tree = trees["_drawing.py"]
    for node in tree.body:
        if not isinstance(node, ast.ClassDef):
            continue
        for method in node.body:
            records_of = _PY_UPDATES.get((node.name, getattr(method, "name", "")))
            if records_of is None:
                continue
            literal = [
                kw.value
                for call in ast.walk(method)
                if isinstance(call, ast.Call)
                for kw in call.keywords
                if kw.arg == "clearable"
            ]
            expected_sets = [_clearable(ledger, js) for js in records_of]
            if not literal or any(s is None for s in expected_sets):
                problems.append(f"{_PREFIX}: _drawing.py {node.name}.{method.name} has no `clearable=` to compare")
                continue
            expected = set().union(*expected_sets)  # type: ignore[arg-type]
            got = _literal_names(literal[0], tuples)
            if got != expected:
                problems.append(
                    f"{_PREFIX}: _drawing.py {node.name}.{method.name} clears {sorted(got or [])}, "
                    f"{' + '.join(records_of)} clearable is {sorted(expected)}"
                )


def check_facade_null_gates(
    common: Optional[str] = None,
    drawing: Optional[str] = None,
    ledger: Optional[Ledger] = None,
    sheet: Optional[str] = None,
    others: Optional[Dict[str, str]] = None,
) -> List[str]:
    """Problems where a hand-written facade null set differs from the ledger's `clearable:` tables.

    `others` replaces the text of a package file by name; every other `packages/python/formulon/*.py` is read."""
    ledger = load_ledger() if ledger is None else ledger
    if not ledger.entries:
        return list(ledger.problems)
    common = _read(NPM_COMMON_MJS) if common is None else common
    drawing = _read(PYTHON_PKG_DIR / "_drawing.py") if drawing is None else drawing
    sheet = _read(PYTHON_PKG_DIR / "_sheet.py") if sheet is None else sheet
    problems: List[str] = []
    _check_sources(common, problems)
    _check_legend(common, problems)
    _check_drawing_common(common, ledger, problems)
    _check_protection(common, ledger, problems)
    sources = {path.name: _read(path) for path in sorted(PYTHON_PKG_DIR.glob("*.py"))}
    sources.update(others or {})
    sources.update({"_drawing.py": drawing, "_sheet.py": sheet})
    _check_python(sources, ledger, problems)
    return problems
