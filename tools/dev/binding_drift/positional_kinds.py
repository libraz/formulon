"""A positional argument that must be an array or a `Uint8Array` carries the `array` or `bytes` mask, never `object`.

The N-API registrations in src/node_addon/parts/workbook_class.cc are the single source of the positional guards
(`gen_wasm_positional_guards.py` copies them into the WASM pre-js). `object` accepts any non-null object, a typed
array included, so a position that must be an array or a `Uint8Array` needs `array` or `bytes` to refuse the rest.
A registration whose raw layout follows its d.ts signature (`gen_facade_tables._layout_fits`) is judged by that
signature: a parameter whose type is an array carries `array`, one whose type is a byte input (`BytesInput`, which
the facade converts to a `Uint8Array`) carries `bytes`, and each mask sits only on a parameter whose type holds
that kind. A registration whose raw layout does not follow it (a facade that unpacks a record, a raw call with no
d.ts signature) is judged by `RAW_LAYOUT_KINDS`, which lists its `object`, `array` and `bytes` positions; a
registration that fits, or is absent, must not be listed, so the table cannot outlive the layout it excuses.

An array or bytes mask refuses `null` and absence, so a parameter whose d.ts type admits either carries it only
where the facade substitutes an array for them (`ABSENT_ARGS` of packages/npm/common.mjs). A position that is an
array or `Uint8Array` in the method body but whose raw layout has no generated parameter name stays on `object`
until it can be named, so the refusal keeps its name; `DEFERRED_POSITIONS` lists those with the kind they move to,
and a row goes when its position moves.

A raw op that takes a `_patch_t` reads a missing patch (`null` or `undefined`) as `<Call> <param> is required`, so
its registration carries the `object` mask at the patch position, the last raw argument. `patch-guards` below maps
every C function with a `const fm_*_patch_t*` parameter to its raw method through the ledger and the generated
parameter names, and holds `tools/api/raw_patch_ops.json` (the op table the raw binding tests run over) to that
mapping. `PATCH_EXEMPTION` is the one op whose raw call takes the patch as separate positional arguments.
"""

from __future__ import annotations

import importlib
import json
import re
import sys
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

from .api_conventions import CFunction, parse_header
from .surface_files import CAPI_HEADER, NPM_COMMON_MJS, REPO_ROOT, _read

#: The masks a position of this check is told apart by.
KINDS = ("object", "array", "bytes")

#: `{raw method: {position: kind}}` of every registration whose raw layout does not follow its d.ts signature and
#: that carries an `object`, `array` or `bytes` position. Positions are raw argument indexes.
RAW_LAYOUT_KINDS: Dict[str, Dict[int, str]] = {
    "addBorder": {0: "object"},
    "addCellStyleXf": {0: "object"},
    "addCellXf": {0: "object"},
    "addDxf": {0: "object"},
    "addFill": {0: "object"},
    "addFont": {0: "object"},
    "addImage": {1: "object"},
    "addSlicer": {4: "object"},
    "getCellsInRange": {1: "object"},
    "getRangeXfBases": {1: "object"},
    "getRangeXfBasesExcluding": {1: "object", 2: "object", 3: "object"},
    "remapRangeXfs": {1: "object", 2: "object", 3: "object"},
    "restoreRangeXfs": {1: "bytes"},
    "setArrayFormula": {1: "object"},
    "setBorder": {1: "object"},
    "setCellBlock": {1: "object", 2: "object"},
    "setCellStyleXf": {1: "object"},
    "setCellXf": {1: "object"},
    "setChartFilter": {2: "object", 3: "object"},
    "setDxf": {1: "object"},
    "setFill": {1: "object"},
    "setFont": {1: "object"},
    "setRangeXfIndex": {1: "object"},
    "snapshotRangeXfs": {1: "object"},
}


#: `{raw method: {position: (kind, reason)}}`: raw positions that are arrays or `Uint8Array`s in the method body
#: (`kind`) and still carry `object`.
DEFERRED_POSITIONS: Dict[str, Dict[int, Tuple[str, str]]] = {
    "addImage": {1: ("bytes", "bytes has no generated parameter name")},
    "getRangeXfBasesExcluding": {
        2: ("array", "excludedRows has no generated parameter name"),
        3: ("array", "excludedCols has no generated parameter name"),
    },
    "remapRangeXfs": {
        2: ("array", "fromXfs has no generated parameter name"),
        3: ("array", "toXfs has no generated parameter name"),
    },
    "setCellBlock": {2: ("array", "cells has no generated parameter name")},
    "setChartFilter": {
        2: ("array", "hiddenSeries has no generated parameter name"),
        3: ("array", "hiddenCategories has no generated parameter name"),
    },
    "setThemeColors": {0: ("array", "the d.ts takes a record, so colors would lose its name")},
}

#: What a param of each kind a deferred position can move to is called in a report; these are `KINDS` but `object`.
_DESCRIBED = {"array": "an array", "bytes": "a byte input"}
_HELD = {"array": "array", "bytes": "byte input"}

#: The committed op table of the raw patch tests: one row per raw method that takes a `_patch_t`.
PATCH_OPS_TABLE = REPO_ROOT / "tools" / "api" / "raw_patch_ops.json"

#: `(raw method, C function, position, reason)`: the one raw op that takes a `_patch_t` without an `object` mask at
#: its patch position. `position` is where the patch sits in the facade call, after the leading raw arguments the
#: facade supplies.
PATCH_EXEMPTION = (
    "updatePivotGrandTotals",
    "fm_sheet_update_pivot_grand_totals",
    2,
    "its raw call takes the patch as separate positional arguments, each already required",
)

#: `{C function: reason}`: the C functions that take a `_patch_t` and are published to no JS binding, so they have no
#: raw method. A reason is the ledger entry's own.
C_ONLY_PATCH_FUNCTIONS: Dict[str, str] = {
    "fm_sheet_update_cf_rule_at": (
        "the bindings update by position through update<X>(index); only the C name carries `_at`"
    ),
}

_PATCH_PARAM = re.compile(r"\bconst\s+fm_\w+_patch_t\s*\*")
_ABSENT_ARGS = re.compile(r"const ABSENT_ARGS = Object\.freeze\(\{(.*?)\}\);", re.S)
_ABSENT_ROW = re.compile(r"'([\w.]+)':\s*\[(\d+),\s*(\[)")


def array_substitutions(text: Optional[str] = None) -> Dict[str, int]:
    """`{call: position}` of the facade calls that replace `null` at `position` with an array (`ABSENT_ARGS`)."""
    if text is None:
        text = NPM_COMMON_MJS.read_text(encoding="utf-8")
    found = _ABSENT_ARGS.search(text)
    return {call: int(position) for call, position, _ in _ABSENT_ROW.findall(found.group(1))} if found else {}


def _codegen() -> Any:
    """`tools/codegen/gen_facade_tables.py`, which owns the d.ts type reading and the raw layouts."""
    for path in (str(REPO_ROOT / "tools" / "codegen"), str(REPO_ROOT)):
        if path not in sys.path:
            sys.path.insert(0, path)
    return importlib.import_module("gen_facade_tables")


def _kinds(spec: Mapping[str, int]) -> Dict[int, str]:
    """`{position: kind}` of the `object`, `array` and `bytes` masks of a registration."""
    out: Dict[int, str] = {}
    for kind in KINDS:
        mask = spec.get(kind, 0)
        out.update({index: kind for index in range(mask.bit_length()) if mask >> index & 1})
    return out


def check_positional_kinds(
    entries: Optional[Sequence[Tuple[str, str, int, Mapping[str, int]]]] = None,
    surface: Any = None,
    signatures: Optional[Mapping[str, Sequence[Tuple[str, str]]]] = None,
    table: Optional[Mapping[str, Mapping[int, str]]] = None,
    deferred: Optional[Mapping[str, Mapping[int, Tuple[str, str]]]] = None,
    substitutions: Optional[Mapping[str, int]] = None,
) -> List[str]:
    """One problem per registration whose `object` / `array` / `bytes` positions disagree with the d.ts or the tables.

    `entries` are `gen_facade_tables.raw_layout_entries()` rows, `surface` / `signatures` its `call_signatures()`.
    """
    gen = _codegen()
    if entries is None:
        entries = gen.raw_layout_entries()
    if surface is None or signatures is None:
        surface, signatures = gen.call_signatures()
    table = RAW_LAYOUT_KINDS if table is None else table
    deferred = DEFERRED_POSITIONS if deferred is None else deferred
    substitutions = array_substitutions() if substitutions is None else substitutions
    problems: List[str] = []
    for raw, positions in sorted(deferred.items()):
        for position, (kind, _reason) in sorted(positions.items()):
            if kind not in _DESCRIBED:
                problems.append(
                    f"positional-kinds: {raw} position {position} is deferred to {kind!r}, "
                    f"which is not one of {sorted(_DESCRIBED)}"
                )
                continue
            if table.get(raw, {}).get(position) == kind:
                problems.append(
                    f"positional-kinds: {raw} position {position} is deferred but RAW_LAYOUT_KINDS lists it as "
                    f"{_DESCRIBED[kind]}"
                )
    registered = {entry[0] for entry in entries}
    for raw in sorted(set(deferred) - registered):
        problems.append(f"positional-kinds: DEFERRED_POSITIONS lists {raw}, which has no registration")
    unfit = set()
    for raw, label, supplied, spec in entries:
        kinds = _kinds(spec)
        for position in sorted(deferred.get(raw, {})):
            if kinds.get(position) != "object":
                problems.append(
                    f"positional-kinds: {raw} position {position} is deferred but carries "
                    f"{'the ' + kinds[position] + ' mask' if position in kinds else 'no object mask'}; "
                    "remove it from DEFERRED_POSITIONS once it moves"
                )
        params = signatures.get(label)
        if params is None or not gen._layout_fits(surface, params, supplied, spec):
            unfit.add(raw)
            if kinds != dict(table.get(raw, {})):
                problems.append(
                    f"positional-kinds: {raw} does not follow its d.ts signature and registers {kinds}, "
                    f"but RAW_LAYOUT_KINDS lists {dict(table.get(raw, {}))}"
                )
            continue
        if raw in table:
            problems.append(f"positional-kinds: {raw} follows its d.ts signature; remove it from RAW_LAYOUT_KINDS")
        for index, (name, ptype) in enumerate(params):
            position = supplied + index
            kind = kinds.get(position)
            if gen.is_array_only(surface, ptype):
                want = "array"
            elif gen.is_bytes_only(surface, ptype):
                want = "bytes"
            else:
                if kind in _HELD and not gen._holds(surface, ptype, kind):
                    problems.append(
                        f"positional-kinds: {raw} position {position} ({name}: {ptype}) carries the {kind} mask "
                        f"but its d.ts type holds no {_HELD[kind]}"
                    )
                continue
            nullable = gen.admits_absent(surface, ptype) or name.endswith("?")
            substituted = want == "array" and nullable and substitutions.get(label) == index
            if nullable and not substituted:
                if kind == want:
                    problems.append(
                        f"positional-kinds: {raw} position {position} ({name}: {ptype}) is nullable or optional "
                        f"in the d.ts, so the {want} mask would turn null or absence into 'is required'"
                    )
            elif kind != want:
                problems.append(
                    f"positional-kinds: {raw} position {position} ({name}: {ptype}) is {_DESCRIBED[want]} in the "
                    f"d.ts but carries {'the ' + kind + ' mask' if kind else 'no object, array or bytes mask'}"
                )
    problems.extend(
        f"positional-kinds: RAW_LAYOUT_KINDS lists {raw}, which has no registration of that layout"
        for raw in sorted(set(table) - unfit)
        if raw not in registered
    )
    return problems


def _is_patch(param: Any) -> bool:
    return _PATCH_PARAM.search(param.ctype) is not None


def _placeholder(spec: Mapping[str, int], index: int) -> str:
    """The kind of value a test passes at raw position `index` to get past its guard."""
    for kind in ("object", "array", "bytes", "string"):
        if spec.get(kind, 0) >> index & 1:
            return kind
    return "number"


def patch_ops(
    functions: Sequence[CFunction],
    ledger: Any,
    entries: Sequence[Tuple[str, str, int, Mapping[str, int]]],
    names: Mapping[str, Sequence[str]],
    exemption: Tuple[str, str, int, str] = PATCH_EXEMPTION,
    c_only: Mapping[str, str] = C_ONLY_PATCH_FUNCTIONS,
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """`(rows, problems)`: the op table of every raw method that takes a `_patch_t`, and what stops a mapping.

    A row is `{raw, call, param, position, before}`: the raw method, the call label and parameter name its guard
    words `<call> <param> is required` with (generated `kParamNames`), the patch position (the last raw argument)
    and the kind of placeholder each earlier position needs. The `object` mask at that position is judged here.
    """
    wasm_guards = importlib.import_module("gen_wasm_positional_guards")
    scope = importlib.import_module("facade_scope")
    registered = {entry[0]: entry for entry in entries}
    by_c: Dict[str, List[dict]] = {}
    for entry in ledger.entries.values():
        if isinstance(entry, dict) and isinstance(entry.get("c"), str):
            by_c.setdefault(entry["c"], []).append(entry)
    exempt_raw, exempt_c, exempt_position, _reason = exemption
    by_name = {function.name: function for function in functions}
    rows: List[Dict[str, Any]] = []
    problems: List[str] = []

    stale = None
    function = by_name.get(exempt_c)
    if function is None or not any(_is_patch(param) for param in function.params):
        stale = f"{exempt_c} takes no `_patch_t`"
    elif not any(scope.raw_name(entry, "js") == exempt_raw for entry in by_c.get(exempt_c, [])):
        stale = f"the ledger no longer names {exempt_raw} for {exempt_c}"
    elif exempt_raw not in registered:
        stale = f"{exempt_raw} has no registration"
    elif _kinds(registered[exempt_raw][3]).get(exempt_position) == "object":
        stale = f"{exempt_raw} now takes an object at position {exempt_position}"
    if stale is not None:
        problems.append(f"patch-guards: PATCH_EXEMPTION is stale: {stale}")

    for name in sorted(c_only):
        function = by_name.get(name)
        if function is None:
            problems.append(f"patch-guards: C_ONLY_PATCH_FUNCTIONS is stale: {name} no longer exists")
        elif not any(_is_patch(param) for param in function.params):
            problems.append(f"patch-guards: C_ONLY_PATCH_FUNCTIONS is stale: {name} takes no `_patch_t`")
        elif any(scope._on_language(op, "js") for op in by_c.get(name, [])):
            problems.append(f"patch-guards: C_ONLY_PATCH_FUNCTIONS is stale: {name} now has a js op")

    for function in sorted(functions, key=lambda f: f.name):
        if not any(_is_patch(param) for param in function.params):
            continue
        if function.name == exempt_c:
            continue
        # A C function taking two patches (common + specific: picture, shape, slicer) takes them as one raw object.
        inputs = [param for param in function.params if not param.name.startswith("out_")]
        if not inputs or not _is_patch(inputs[-1]):
            problems.append(f"patch-guards: {function.name} does not take its patch as the last input parameter")
            continue
        ops = by_c.get(function.name, [])
        if not ops:
            problems.append(f"patch-guards: {function.name} has no ledger entry, so no raw method is found")
            continue
        if not any(scope._on_language(op, "js") for op in ops):
            if function.name not in c_only:
                problems.append(
                    f"patch-guards: {function.name} takes a `_patch_t` and has no js op; "
                    "list it in C_ONLY_PATCH_FUNCTIONS or publish it to JS"
                )
            continue
        for op in ops:
            if not scope._on_language(op, "js"):
                continue
            raw = scope.raw_name(op, "js")
            if raw is None:
                problems.append(f"patch-guards: {function.name} is published to JS but names no raw method")
            elif raw not in registered:
                problems.append(f"patch-guards: {function.name} maps to {raw}, which has no registration")
            else:
                _raw, label, supplied, spec = registered[raw]
                _label, call_names = wasm_guards._call(label, supplied, dict(names))
                position = len(call_names) - 1
                param = call_names[position] if call_names else ""
                if not param:
                    problems.append(
                        f"patch-guards: {raw} ({function.name}) has no generated parameter name at its patch position"
                    )
                    continue
                kind = _kinds(spec).get(position)
                if kind != "object":
                    problems.append(
                        f"patch-guards: {raw} ({function.name}) carries "
                        f"{'the ' + kind + ' mask' if kind else 'no object mask'} at its patch position {position}"
                        f" ({param}); a missing patch must read '{label} {param} is required'"
                    )
                rows.append(
                    {
                        "raw": raw,
                        "call": label,
                        "param": param,
                        "position": position,
                        "before": [_placeholder(spec, index) for index in range(position)],
                    }
                )
    rows.sort(key=lambda row: row["raw"])
    return rows, problems


def check_patch_guards(
    functions: Optional[Sequence[CFunction]] = None,
    ledger: Any = None,
    entries: Optional[Sequence[Tuple[str, str, int, Mapping[str, int]]]] = None,
    names: Optional[Mapping[str, Sequence[str]]] = None,
    table: Optional[Sequence[Mapping[str, Any]]] = None,
    exemption: Tuple[str, str, int, str] = PATCH_EXEMPTION,
    c_only: Mapping[str, str] = C_ONLY_PATCH_FUNCTIONS,
) -> List[str]:
    """One problem per raw patch op whose registration lacks the `object` mask at the patch position, per C patch
    function with no raw method, per stale exemption, and per row of `raw_patch_ops.json` that differs from the
    mapping (`python3 tools/api/gen_raw_patch_ops.py --write` rewrites the file)."""
    gen = _codegen()
    if functions is None:
        functions = parse_header(_read(CAPI_HEADER))[0]
    if ledger is None:
        ledger = importlib.import_module("facade_scope").load()
    if entries is None:
        entries = gen.raw_layout_entries(ledger)
    if names is None:
        names = importlib.import_module("gen_wasm_positional_guards")._param_names()
    if table is None:
        table = json.loads(PATCH_OPS_TABLE.read_text(encoding="utf-8"))["ops"]
    rows, problems = patch_ops(functions, ledger, entries, names, exemption, c_only)
    have = {row.get("raw"): row for row in table}
    for row in rows:
        listed = have.pop(row["raw"], None)
        if listed is None:
            problems.append(f"patch-guards: {PATCH_OPS_TABLE.name} lists no row for {row['raw']}")
        elif dict(listed) != row:
            problems.append(
                f"patch-guards: {PATCH_OPS_TABLE.name} row for {row['raw']} is {dict(listed)}, expected {row}"
            )
    problems.extend(
        f"patch-guards: {PATCH_OPS_TABLE.name} lists {raw}, which takes no `_patch_t`" for raw in sorted(have)
    )
    return problems


def check_positional() -> List[str]:
    """`positional-kinds`: the array / bytes / object masks of every registration, and the patch guards."""
    return check_positional_kinds() + check_patch_guards()
