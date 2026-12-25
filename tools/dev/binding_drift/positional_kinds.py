"""A positional argument that must be an array carries the `array` mask, never `object`.

The N-API registrations in src/node_addon/parts/workbook_class.cc are the single source of the positional guards
(`gen_wasm_positional_guards.py` copies them into the WASM pre-js). `object` accepts any non-null object, a typed
array included, so a position that must be an array needs `array` to refuse the rest. A registration whose raw
layout follows its d.ts signature (`gen_facade_tables._layout_fits`) is judged by that signature: a parameter whose
type is an array carries `array`, and `array` sits only on a parameter whose type holds an array. A registration
whose raw layout does not follow it (a facade that unpacks a record, a raw call with no d.ts signature) is judged
by `RAW_LAYOUT_KINDS`, which lists its `object` and `array` positions; a registration that fits, or is absent, must
not be listed, so the table cannot outlive the layout it excuses.

An array mask refuses `null` and absence, so a parameter whose d.ts type admits either carries it only where the
facade substitutes an array for them (`ABSENT_ARGS` of packages/npm/common.mjs). A position that is an array in the
method body but whose raw layout has no generated parameter name stays on `object` until it can be named, so the
refusal keeps its name; `DEFERRED_ARRAY_POSITIONS` lists those, and a row goes when its position moves.
"""

from __future__ import annotations

import importlib
import re
import sys
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

from .surface_files import NPM_COMMON_MJS, REPO_ROOT

#: The masks a position of this check is told apart by.
KINDS = ("object", "array")

#: `{raw method: {position: kind}}` of every registration whose raw layout does not follow its d.ts signature and
#: that carries an `object` or `array` position. Positions are raw argument indexes.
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
    "restoreRangeXfs": {1: "object"},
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


#: `{raw method: {position: reason}}`: raw positions that are arrays in the method body and still carry `object`.
DEFERRED_ARRAY_POSITIONS: Dict[str, Dict[int, str]] = {
    "getRangeXfBasesExcluding": {
        2: "excludedRows has no generated parameter name",
        3: "excludedCols has no generated parameter name",
    },
    "remapRangeXfs": {2: "fromXfs has no generated parameter name", 3: "toXfs has no generated parameter name"},
    "setCellBlock": {2: "cells has no generated parameter name"},
    "setChartFilter": {
        2: "hiddenSeries has no generated parameter name",
        3: "hiddenCategories has no generated parameter name",
    },
    "setThemeColors": {0: "the d.ts takes a record, so colors would lose its name"},
}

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
    """`{position: kind}` of the `object` and `array` masks of a registration."""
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
    deferred: Optional[Mapping[str, Mapping[int, str]]] = None,
    substitutions: Optional[Mapping[str, int]] = None,
) -> List[str]:
    """One problem per registration whose `object` / `array` positions disagree with the d.ts or the tables.

    `entries` are `gen_facade_tables.raw_layout_entries()` rows, `surface` / `signatures` its `call_signatures()`.
    """
    gen = _codegen()
    if entries is None:
        entries = gen.raw_layout_entries()
    if surface is None or signatures is None:
        surface, signatures = gen.call_signatures()
    table = RAW_LAYOUT_KINDS if table is None else table
    deferred = DEFERRED_ARRAY_POSITIONS if deferred is None else deferred
    substitutions = array_substitutions() if substitutions is None else substitutions
    problems: List[str] = []
    for raw, positions in sorted(deferred.items()):
        for position in sorted(positions):
            if table.get(raw, {}).get(position) == "array":
                problems.append(
                    f"positional-kinds: {raw} position {position} is deferred but RAW_LAYOUT_KINDS lists it as an array"
                )
    registered = {entry[0] for entry in entries}
    for raw in sorted(set(deferred) - registered):
        problems.append(f"positional-kinds: DEFERRED_ARRAY_POSITIONS lists {raw}, which has no registration")
    unfit = set()
    for raw, label, supplied, spec in entries:
        kinds = _kinds(spec)
        for position in sorted(deferred.get(raw, {})):
            if kinds.get(position) != "object":
                problems.append(
                    f"positional-kinds: {raw} position {position} is deferred but carries "
                    f"{'the ' + kinds[position] + ' mask' if position in kinds else 'no object mask'}; "
                    "remove it from DEFERRED_ARRAY_POSITIONS once it moves"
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
            if not gen.is_array_only(surface, ptype):
                if kind == "array" and not gen._holds(surface, ptype, "array"):
                    problems.append(
                        f"positional-kinds: {raw} position {position} ({name}: {ptype}) carries the array mask "
                        "but its d.ts type holds no array"
                    )
                continue
            nullable = gen.admits_absent(surface, ptype) or name.endswith("?")
            substituted = nullable and substitutions.get(label) == index
            if nullable and not substituted:
                if kind == "array":
                    problems.append(
                        f"positional-kinds: {raw} position {position} ({name}: {ptype}) is nullable or optional "
                        "in the d.ts, so the array mask would turn null or absence into 'is required'"
                    )
            elif kind != "array":
                problems.append(
                    f"positional-kinds: {raw} position {position} ({name}: {ptype}) is an array in the d.ts "
                    f"but carries {'the ' + kind + ' mask' if kind else 'no object or array mask'}"
                )
    problems.extend(
        f"positional-kinds: RAW_LAYOUT_KINDS lists {raw}, which has no registration of that layout"
        for raw in sorted(set(table) - unfit)
        if raw not in registered
    )
    return problems
