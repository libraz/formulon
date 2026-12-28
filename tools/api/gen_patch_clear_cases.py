#!/usr/bin/env python3
"""Generate the shared patch clear-case table from ``tools/api/names.yaml``.

Every record or typedef entry with ``clearable: [field, ...]`` yields one row
of ``tools/api/patch_clear_cases.json``, keyed by the record's JS type name:

    {"<Record>": {"clearable": [...], "non_clearable": [...]}}

``clearable`` is the ledger's list (an empty or absent list is no clearable
field, and an empty YAML value counts as empty); ``non_clearable`` every other
field of the record's patch type in ``src/wasm/formulon.d.ts``, an interface or
a ``Patch<T, Clearable>`` alias. Field names are snake_case
(the C and Python spelling; JS takes the camelCase of each). The binding tests
read the table to check that clearing a ``non_clearable`` field (``null``,
``None``, ``*_op = CLEAR``) is refused and clearing a ``clearable`` one is not.

The same table, mapped onto ``src/c_api/formulon_c.h``, is written to
``tests/c_api/patch_clear_cases.inc`` for the C suite. A key ``k`` clears through
``k_op`` of the record's C struct (names.yaml ``c:``); ``EXCEPTIONS`` lists every
key that does not, and every entry there must still match the header. A key with
no op and no exception, or a record with no struct or no update path (an
``*_update_*`` / ``*_add_*`` function taking the struct), fails.

Modes:
  (default)  print the table
  --write    write tools/api/patch_clear_cases.json and tests/c_api/patch_clear_cases.inc
  --check    exit 1 when either file differs from the table, or is missing
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Dict, List, NamedTuple, Optional, Sequence, Tuple

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "tools" / "dev"))

from binding_drift.api_conventions import CTypedef, parse_header  # noqa: E402
from binding_drift.api_conventions_arguments import _patch_keys  # noqa: E402
from binding_drift.api_conventions_bindings import JsSurface  # noqa: E402

try:
    from tools.yaml_load import load_yaml
except ImportError:  # run as a script: the repository root holds tools/yaml_load.py
    sys.path.append(str(Path(__file__).resolve().parents[2]))
    from tools.yaml_load import load_yaml

LEDGER_PATH = REPO_ROOT / "tools" / "api" / "names.yaml"
WASM_DTS = REPO_ROOT / "src" / "wasm" / "formulon.d.ts"
OUTPUT = REPO_ROOT / "tools" / "api" / "patch_clear_cases.json"
C_HEADER = REPO_ROOT / "src" / "c_api" / "formulon_c.h"
C_OUTPUT = REPO_ROOT / "tests" / "c_api" / "patch_clear_cases.inc"

Key = Tuple[str, str]
# The C functions that write a patch record; a struct only a getter takes has no update path.
UPDATE_FUNCTION = re.compile(r"_(update|add)_")


class Exceptions(NamedTuple):
    """The keys that do not clear through `<key>_op` of their record's C struct."""

    # The C fields a key is spelled as; a key split over several fields is one row per field.
    renamed: Dict[Key, Tuple[str, ...]] = {}
    # A record with no update function of its own: (parent C struct, its field in the parent).
    via: Dict[str, Tuple[str, str]] = {}
    # A clearable nested record with no op of its own: a clear sets every clearable op of the child.
    nested: Tuple[Key, ...] = ()
    # Keys no C patch op reaches, with the reason.
    unreachable: Dict[Key, str] = {}


EXCEPTIONS = Exceptions(
    renamed={
        ("ConditionalFormatPatch", "operator"): ("op",),
        ("DataValidationPatch", "operator"): ("op",),
        ("SheetViewPatch", "top_left"): ("top_left_row", "top_left_col"),
        ("SheetViewPatch", "pane_top_left"): ("pane_top_left_row", "pane_top_left_col"),
        ("SheetViewPatch", "split_xtwips"): ("split_x_twips",),
        ("SheetViewPatch", "split_ytwips"): ("split_y_twips",),
        ("SparklineGroupPatch", "date_axis_range"): ("date_axis_ref",),
        ("SparklineGroupPatch", "display_xaxis"): ("display_x_axis",),
        ("SparklineGroupPatch", "sparklines"): ("items",),
    },
    via={
        "AlignmentPatch": ("fm_cell_format_patch_t", "alignment"),
        "CellProtectionPatch": ("fm_cell_format_patch_t", "protection"),
        "CfDataBarPatch": ("fm_cf_rule_patch_t", "data_bar"),
        "CfIconSetPatch": ("fm_cf_rule_patch_t", "icon_set"),
        "ChartAreaPaintPatch": ("fm_chart_display_patch_t", "chart_area"),
        "ChartFillPatch": ("fm_chart_series_patch_t", "fill"),
        "ChartLabelsPatch": ("fm_chart_series_patch_t", "labels"),
        "ChartLinePatch": ("fm_chart_series_patch_t", "line"),
        "ChartMarkerPatch": ("fm_chart_series_patch_t", "marker"),
        "FillPatch": ("fm_cell_format_patch_t", "fill"),
        "FontPatch": ("fm_cell_format_patch_t", "font"),
        "TableColumnPatch": ("fm_table_patch_t", "columns[0]"),
    },
    nested=(
        ("ChartAreaPaintPatch", "fill"),
        ("ChartAreaPaintPatch", "line"),
        ("ChartMarkerPatch", "fill"),
        ("ChartMarkerPatch", "line"),
        ("ChartPointPatch", "fill"),
        ("ChartPointPatch", "line"),
        ("ChartSeriesPatch", "fill"),
        ("ChartSeriesPatch", "line"),
        ("ShapePatch", "fill"),
        ("ShapePatch", "line"),
    ),
    unreachable={
        ("ChartDisplayPatch", "chart_area"): "a nested record with no op; its own keys are cleared through it",
        ("ChartDisplayPatch", "plot_area"): "a nested record with no op; its own keys are cleared through it",
        ("ConditionalFormatPatch", "color_scale"): "a nested record with no op of its own",
        ("ConditionalFormatPatch", "data_bar"): "a nested record with no op; its own keys are cleared through it",
        ("ConditionalFormatPatch", "icon_set"): "a nested record with no op; its own keys are cleared through it",
        ("DrawingPatch", "anchor"): "a nested record with no op of its own",
        ("ShapePatch", "adjust_values"): "a pointer and count with no op of its own",
    },
)


class COp(NamedTuple):
    offset: str  # a C offset expression into the record's struct
    c_field: str  # the field as the C refusal names it, without `_op`


class CCase(NamedTuple):
    record: str
    c_struct: str
    key: str
    clearable: bool
    ops: Tuple[COp, ...]


def load_ledger(path: Path = LEDGER_PATH) -> dict:
    data = load_yaml(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or data.get("schema") != 1 or not isinstance(data.get("entries"), dict):
        raise SystemExit(f"gen_patch_clear_cases: {path} is not a `schema: 1` ledger")
    return data


def snake_case(name: str) -> str:
    return re.sub(r"(?<=[a-z0-9])(?=[A-Z])", "_", name).lower()


def cases(data: dict, dts_text: str) -> Dict[str, Dict[str, List[str]]]:
    """`{record: {clearable, non_clearable}}` for every entry with `clearable`."""
    surface = JsSurface(dts_text)
    out: Dict[str, Dict[str, List[str]]] = {}
    for key, entry in sorted(data["entries"].items()):
        if not isinstance(entry, dict) or "clearable" not in entry:
            continue
        name = entry.get("js")
        declared = _patch_keys(surface.decls, surface.raw, name) if isinstance(name, str) else None
        if not declared:
            raise SystemExit(f"gen_patch_clear_cases: `{key}` has no `js` patch type in {WASM_DTS.name}")
        fields = [snake_case(f) for f in declared]
        clearable = entry["clearable"] or []
        if not isinstance(clearable, list) or not all(isinstance(f, str) for f in clearable):
            raise SystemExit(f"gen_patch_clear_cases: `{key}` has a `clearable` that is not a list of field names")
        unknown = sorted(set(clearable) - set(fields))
        if unknown:
            raise SystemExit(f"gen_patch_clear_cases: `{key}` lists fields {name} lacks: {', '.join(unknown)}")
        out[name] = {
            "clearable": sorted(clearable),
            "non_clearable": sorted(f for f in dict.fromkeys(fields) if f not in clearable),
        }
    return out


def render(table: Dict[str, Dict[str, List[str]]]) -> str:
    return json.dumps(table, indent=2, sort_keys=True) + "\n"


def _fail(message: str) -> SystemExit:
    return SystemExit(f"gen_patch_clear_cases: {message}")


def c_cases(
    data: dict, table: Dict[str, Dict[str, List[str]]], header: str, exceptions: Exceptions = EXCEPTIONS
) -> List[CCase]:
    """Every key of `table` as the C ops its clear sets; fails on an unmapped key or a stale exception."""
    functions, typedefs = parse_header(header)
    structs: Dict[str, CTypedef] = {t.name: t for t in typedefs if t.kind == "struct"}
    c_of: Dict[str, str] = {}
    for key, entry in data["entries"].items():
        if isinstance(entry, dict) and "clearable" in entry and isinstance(entry.get("js"), str):
            if not isinstance(entry.get("c"), str) or entry["c"] not in structs:
                raise _fail(f"`{key}` has no `c` struct in {C_HEADER.name}")
            c_of[entry["js"]] = entry["c"]
    record_of = {c: js for js, c in c_of.items()}
    updated = {
        p.base_type for fn in functions if UPDATE_FUNCTION.search(fn.name) for p in fn.params if p.pointer_depth == 1
    }
    fields = {name: {f.name: f for f in t.fields} for name, t in structs.items()}
    used: set = set()

    def stale(what: str) -> SystemExit:
        return _fail(f"stale exception {what}")

    out: List[CCase] = []
    for record in sorted(table):
        c = c_of[record]
        own = fields[c]
        prefix = ""
        if record in exceptions.via:
            parent, path = exceptions.via[record]
            member = fields.get(parent, {}).get(path.split("[")[0])
            if member is None or member.base_type != c:
                raise stale(f"via {record}: {parent} has no `{path}` of {c}")
            used.add(("via", record))
            prefix = f"{path}."
        elif c not in updated:
            raise _fail(f"{record} ({c}) has no update function and no `via`")
        row = table[record]
        for key in sorted(row["clearable"] + row["non_clearable"]):
            clearable = key in row["clearable"]
            k = (record, key)
            has_op = f"{key}_op" in own
            if k in exceptions.unreachable:
                if has_op:
                    raise stale(f"unreachable {record}.{key}: {c} has `{key}_op`")
                used.add(("unreachable", k))
                continue
            if k in exceptions.renamed:
                names = exceptions.renamed[k]
                if has_op or not all(f"{n}_op" in own for n in names):
                    raise stale(f"renamed {record}.{key}: {c} lacks one of {', '.join(names)}")
                used.add(("renamed", k))
                ops = tuple(COp(f"offsetof({c}, {n}_op)", prefix + n) for n in names)
                out.extend(CCase(record, c, key, clearable, (op,)) for op in ops)
                continue
            if k in exceptions.nested:
                member = own.get(key)
                child = record_of.get(member.base_type) if member is not None else None
                if has_op or child is None or not clearable:
                    raise stale(f"nested {record}.{key}: {c} has no clearable record `{key}` without an op")
                used.add(("nested", k))
                child_c = c_of[child]
                child_ops = []
                for child_key in table[child]["clearable"]:
                    if f"{child_key}_op" not in fields[child_c]:
                        raise _fail(f"{child}.{child_key} has no `{child_key}_op` in {child_c}")
                    child_ops.append(
                        COp(f"offsetof({c}, {key}) + offsetof({child_c}, {child_key}_op)", f"{prefix}{key}.{child_key}")
                    )
                out.append(CCase(record, c, key, True, tuple(child_ops)))
                continue
            if not has_op:
                raise _fail(f"{record}.{key} has no `{key}_op` in {c} and no exception")
            out.append(CCase(record, c, key, clearable, (COp(f"offsetof({c}, {key}_op)", prefix + key),)))
    listed = (
        [("renamed", k) for k in exceptions.renamed]
        + [("via", r) for r in exceptions.via]
        + [("nested", k) for k in exceptions.nested]
        + [("unreachable", k) for k in exceptions.unreachable]
    )
    for kind, what in listed:
        if (kind, what) not in used:
            raise stale(f"{kind} {what}: no such key in the table")
    return out


def render_c(cases_: List[CCase], exceptions: Exceptions = EXCEPTIONS) -> str:
    lines = [
        "// Generated by tools/api/gen_patch_clear_cases.py from tools/api/names.yaml and",
        "// src/c_api/formulon_c.h; do not edit.",
        "//",
        "// FM_CLEAR_CASE(record, c_struct, key, clearable, ops...): one key of a patch record;",
        "// `clearable` is the ledger's verdict, which the C update follows.",
        "// FM_CLEAR_OP(offset, c_field): one `<c_field>_op` the clear sets, at `offset` in the",
        "// record's C struct; `c_field` is the field as a C refusal names it.",
    ]
    for (record, key), reason in sorted(exceptions.unreachable.items()):
        lines.append(f"// Unreachable {record}.{key}: {reason}.")
    for case in cases_:
        ops = ",\n".join(f'              FM_CLEAR_OP({op.offset}, "{op.c_field}")' for op in case.ops)
        lines.append(f'FM_CLEAR_CASE({case.record}, {case.c_struct}, "{case.key}", {int(case.clearable)},\n{ops})')
    return "\n".join(lines) + "\n"


def main(argv: Optional[Sequence[str]] = None, exceptions: Exceptions = EXCEPTIONS) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--ledger", type=Path, default=LEDGER_PATH)
    parser.add_argument("--dts", type=Path, default=WASM_DTS)
    parser.add_argument("--output", type=Path, default=OUTPUT)
    parser.add_argument("--header", type=Path, default=C_HEADER)
    parser.add_argument("--c-output", type=Path, default=C_OUTPUT)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--write", action="store_true", help="write the clear-case table")
    mode.add_argument("--check", action="store_true", help="fail when the clear-case table is stale")
    args = parser.parse_args(argv)
    data = load_ledger(args.ledger)
    table = cases(data, args.dts.read_text(encoding="utf-8"))
    text = render(table)
    c_text = render_c(c_cases(data, table, args.header.read_text(encoding="utf-8"), exceptions), exceptions)
    outputs = ((args.output, text), (args.c_output, c_text))
    if args.write:
        for path, body in outputs:
            path.write_text(body, encoding="utf-8")
        return 0
    if args.check:
        rc = 0
        for path, body in outputs:
            current = path.read_text(encoding="utf-8") if path.is_file() else None
            if current != body:
                print(f"gen_patch_clear_cases: {path.name} differs from the ledger; run with --write")
                rc = 1
            else:
                print(f"gen_patch_clear_cases: {path.name} matches the ledger")
        return rc
    sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
