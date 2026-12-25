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
* the `_CLEARABLE_*` tuples and the slicer literal of `packages/python/formulon/_drawing.py`, the `_CLEARABLE_*` tuples
  and the `_CF_PAYLOAD_PATCH` rows of `_sheet.py` equal the `clearable:` of their record, and no `_refuse_none_keys`
  call of either file takes its clearable keys as an inline literal.
"""

from __future__ import annotations

import ast
import re
from typing import Dict, List, Optional, Set

from .api_conventions import Ledger, load_ledger
from .patch_nullability import _balanced, _split_top
from .surface_files import NPM_COMMON_MJS, PYTHON_PKG_DIR, _read

_PREFIX = "facade-null-gates"
_SET_METHOD = "setSheetProtection"
_SET_SOURCE_RECORD = "SheetProtectionPatch"
_SET_SOURCE_ROW = "Sheet.updateSheetProtection"
_LEGEND_INPUT_ROW = "Chart.setLegend"
_LEGEND_PATCH_ROW = "Chart.updateLegend"
# Python `_CLEARABLE_*` module tuples of each facade file and the JS record each one equals.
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


def _clearable(ledger: Ledger, js: str) -> Optional[Set[str]]:
    for entry in ledger.entries.values():
        if entry.get("kind") == "record" and entry.get("role") == "patch" and entry.get("js") == js:
            return set(entry.get("clearable") or [])
    return None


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


def _check_inline_gates(file: str, tree: ast.Module, problems: List[str]) -> None:
    """A `_refuse_none_keys` call names its clearable keys by a module tuple, never a literal."""
    for call in ast.walk(tree):
        if not (isinstance(call, ast.Call) and getattr(call.func, "id", "") == "_refuse_none_keys"):
            continue
        given = list(call.args[1:2]) + [kw.value for kw in call.keywords if kw.arg == "clearable"]
        if any(isinstance(value, (ast.Tuple, ast.List)) for value in given):
            problems.append(
                f"{_PREFIX}: {file}:{call.lineno}: _refuse_none_keys takes an inline clearable literal; "
                "name a module `_CLEARABLE_*` tuple"
            )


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
    """Gate 4: the `_CLEARABLE_*` tuples of _drawing.py and _sheet.py, and the kind updates of _drawing.py."""
    tuples: Dict[str, Set[str]] = {}
    for file, source in sources.items():
        tree = ast.parse(source)
        _check_inline_gates(file, tree, problems)
        for node in tree.body:
            if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
                names = _literal_names(node.value, tuples)
                if node.targets[0].id in _PY_TUPLES[file] and names is not None:
                    tuples[node.targets[0].id] = names
        for name, js in _PY_TUPLES[file].items():
            expected = _clearable(ledger, js)
            if name not in tuples:
                problems.append(f"{_PREFIX}: {file} no longer declares {name}")
            elif expected is not None and tuples[name] != expected:
                problems.append(
                    f"{_PREFIX}: {file} {name} is {sorted(tuples[name])}, {js} clearable is {sorted(expected)}"
                )
        if file == "_sheet.py":
            _check_payload_table(tree, ledger, problems)
    tree = ast.parse(sources["_drawing.py"])
    for node in tree.body:
        if not isinstance(node, ast.ClassDef):
            continue
        for method in node.body:
            records = _PY_UPDATES.get((node.name, getattr(method, "name", "")))
            if records is None:
                continue
            literal = [
                kw.value
                for call in ast.walk(method)
                if isinstance(call, ast.Call)
                for kw in call.keywords
                if kw.arg == "clearable"
            ]
            expected_sets = [_clearable(ledger, js) for js in records]
            if not literal or any(s is None for s in expected_sets):
                problems.append(f"{_PREFIX}: _drawing.py {node.name}.{method.name} has no `clearable=` to compare")
                continue
            expected = set().union(*expected_sets)  # type: ignore[arg-type]
            got = _literal_names(literal[0], tuples)
            if got != expected:
                problems.append(
                    f"{_PREFIX}: _drawing.py {node.name}.{method.name} clears {sorted(got or [])}, "
                    f"{' + '.join(records)} clearable is {sorted(expected)}"
                )


def check_facade_null_gates(
    common: Optional[str] = None,
    drawing: Optional[str] = None,
    ledger: Optional[Ledger] = None,
    sheet: Optional[str] = None,
) -> List[str]:
    """Problems where a hand-written facade null set differs from the ledger's `clearable:` tables."""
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
    _check_python({"_drawing.py": drawing, "_sheet.py": sheet}, ledger, problems)
    return problems
