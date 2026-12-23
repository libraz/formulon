#!/usr/bin/env python3
"""Validates the shared case tables under `tools/api/`.

Checks `parse_error_cases.json`, `date_value_cases.json`, `roundtrip_cases.json`,
`roundtrip_pending.json`, `to_native_cases.json` and `host_function_cases.json` for
shape, so a malformed row fails here instead of in a suite that reads the tables:

* parse errors: unique ids, a known entry, `formula` xor `formula_repeat`, every code a
  `ParseErrorCode` member (src/parser/parse_error.h plus the entry codes 29..39), a status
  equal to the one the code maps to, start <= end, and line / column agreeing with start;
* date values: unique ids, a known direction and input kind, an expectation per surface;
* round trips: unique ids, ledger ops that exist, and pending rows naming a real row;
* native values: every row carries a `native`, and a call that exists;
* host functions: call inputs and observations, and registration expectations; the
  hand-written engine tests carry exactly the `call_NN_*` and `async_NN_*` ids of the table.

Exit 0 when every table is well formed. `--self-test` runs the validators over malformed
rows and fails unless each is rejected.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from functools import lru_cache
from pathlib import Path
from typing import Callable, Dict, List

try:
    from tools.yaml_load import load_yaml
except ImportError:  # run as a script: the repository root holds tools/yaml_load.py
    sys.path.append(str(Path(__file__).resolve().parents[2]))
    from tools.yaml_load import load_yaml

TOOLS_API = Path(__file__).resolve().parent
REPO_ROOT = TOOLS_API.parent.parent
PARSE_ERROR_H = REPO_ROOT / "src" / "parser" / "parse_error.h"

# ParseErrorCode values appended after the parser's own enum; the header takes over as it adds them.
ENTRY_CODES = {
    "EntryWrongArity": 29,
    "EntryReferenceRequired": 30,
    "EntryQualifiedBuiltin": 31,
    "EntryRefusedWhitespace": 32,
    "EntryParamShapedName": 33,
    "EntryDoubleEquals": 34,
    "EntryBomNotSupported": 35,
    "StructuredRefInvalid": 36,
    "EntryAnchorArrayCall": 37,
    "EntryMacroCall": 38,
    "EntryLambdaInRule": 39,
}
# Code -> status. Every other code is 1000.
STATUS_OF = {
    "LexerUnterminatedString": 1001,
    "LexerInvalidNumberLiteral": 1003,
    "LexerInvalidReference": 1004,
    "InvalidReference": 1004,
    "InvalidRange": 1004,
    "LexerUnterminatedSheetQuote": 1005,
    "UnbalancedBrackets": 1006,
    "UnbalancedBraces": 1006,
    "ExpectedCloseParen": 1006,
    "NestedFormulaTooDeep": 1007,
    "ArrayRowMismatch": 1009,
    "ExpectedCommaOrSemiInArray": 1009,
    "StructuredRefInvalid": 1010,
    "EntryBomNotSupported": 1013,
    "TooManyErrors": 1014,
}
DEFAULT_STATUS = 1000
PARSE_ENTRIES = {
    "set_formula",
    "set_array_formula",
    "evaluate_formula",
    "evaluate_formula_array",
    "evaluate_cf_formula",
    "defined_name",
    "cf_rule_add",
    "cf_rule_update",
    "validation_add",
    "validation_update",
    "table_column_formula",
    "pivot_calculated_field",
    "pivot_calculated_item",
    "parse_reference",
    "cli_eval",
}
RECORD_ENTRIES = {
    "defined_name",
    "cf_rule_add",
    "cf_rule_update",
    "validation_add",
    "validation_update",
    "table_column_formula",
    "pivot_calculated_field",
    "pivot_calculated_item",
}
BASES = {"measured", "design"}
SURFACES = {"js", "py"}
BINDING_SURFACES = {"wasm", "native", "py"}
WRITE_KINDS = {"date", "datetime", "time", "aware_datetime", "timedelta", "invalid_date", "decimal"}
EFFECTIVE_FORMATS = {"general", "custom", "row_style", "column_style"}
NATIVE_CALLS = {"evaluate_formula", "evaluate_formula_array", "get_value", "get_values"}
ROUNDTRIP_KINDS = {"patch", "readd"}
HOST_CONTEXTS = {"cell", "adhoc", "cf", "dv", "data_table"}
HOST_CALL_FIELDS = {
    "id",
    "sheet",
    "context",
    "params",
    "repeating_count",
    "recalc_always",
    "formula",
    "args_expected",
    "result",
    "expected",
    "calls_expected",
    "caller",
}
HOST_REGISTRATION_FIELDS = {"id", "spec", "c_status", "js_error", "py_error"}
HOST_SPEC_FIELDS = {
    "name",
    "description",
    "callback",
    "params",
    "params_count",
    "repeating_count",
    "recalc_always",
    "unknown_option",
    "struct_size",
    "before",
    "operation",
    "during_callback",
    "only",
    "index",
    "expected_name",
    "mode",
    "on_cancel",
    "expected_mode",
}
# A setup registration takes the registration inputs only, never the row-control keys.
HOST_REGISTER_FIELDS = HOST_SPEC_FIELDS - {
    "before",
    "operation",
    "during_callback",
    "only",
    "index",
    "expected_name",
    "expected_mode",
}
HOST_OPERATIONS = {"add", "remove", "clear", "get", "get_at", "set_value", "destroy"}
HOST_SURFACES = {"c", "js", "py"}
HOST_RECT_FIELDS = {"first_row", "first_col", "last_row", "last_col"}
# Table section, id prefix, and the engine test that carries those rows by hand.
HOST_ENGINE_TESTS = (
    ("calls", "call_", "tests/unit/eval/host_function_eval_test.cpp"),
    ("async", "async_", "tests/unit/eval/host_function_async_test.cpp"),
)


def parse_error_codes() -> Dict[str, int]:
    """ParseErrorCode members (name -> value) from the header, plus the entry codes it does not carry yet."""
    text = PARSE_ERROR_H.read_text(encoding="utf-8")
    body = re.search(r"enum class ParseErrorCode[^{]*\{(.*?)\n\};", text, re.S)
    if body is None:
        raise SystemExit(f"check_case_tables: no ParseErrorCode enum in {PARSE_ERROR_H}")
    codes: Dict[str, int] = {}
    value = 0
    for line in body.group(1).splitlines():
        line = line.split("//", 1)[0].strip()
        for name in [p.strip() for p in line.split(",") if p.strip()]:
            member = re.fullmatch(r"(\w+)(?:\s*=\s*(\d+))?", name)
            if member is None:
                continue
            if member.group(2) is not None:
                value = int(member.group(2))
            codes[member.group(1)] = value
            value += 1
    for name, number in ENTRY_CODES.items():
        if codes.setdefault(name, number) != number:
            raise SystemExit(f"check_case_tables: {name} is {codes[name]} in the header, {number} in the design")
    return codes


def _int(v) -> bool:
    return isinstance(v, int) and not isinstance(v, bool)


@lru_cache(maxsize=None)
def _js_enum_names(name: str) -> set[str]:
    path = REPO_ROOT / "packages" / "npm" / "common.mjs"
    text = path.read_text(encoding="utf-8")
    match = re.search(rf"^export const {name} = Object\.freeze\(\{{(.*?)^\}}\);", text, re.M | re.S)
    if match is None:
        raise SystemExit(f"check_case_tables: no {name} table in {path}")
    return set(re.findall(r"^\s*(\w+):", match.group(1), re.M))


@lru_cache(maxsize=1)
def _host_status_names() -> dict[str, set[str]]:
    c_header = REPO_ROOT / "src" / "c_api" / "formulon_status.h"
    py_package = REPO_ROOT / "packages" / "python" / "formulon"
    c_names = set(re.findall(r"^#define FM_STATUS_(\w+)\b", c_header.read_text(encoding="utf-8"), re.M))
    py_status = (py_package / "_status.py").read_text(encoding="utf-8")
    py_error = (py_package / "_c.py").read_text(encoding="utf-8")
    py_names = set(re.findall(r"^    ([A-Z][A-Z0-9_]+)\s*=", py_status, re.M))
    py_names.update(re.findall(r"^class (\w+Error)\(", py_error, re.M))
    py_names.update(("TypeError", "ValueError"))
    return {
        "c_status": c_names,
        "js_error": _js_enum_names("StatusCode") | {"TypeError", "RangeError"},
        "py_error": py_names,
    }


def _unique(rows: List[dict], table: str) -> List[str]:
    ids = [r.get("id") for r in rows]
    problems = [f"{table}: row {i} has no string id" for i, v in enumerate(ids) if not isinstance(v, str) or not v]
    problems += [
        f"{table}: duplicate id {v}" for v in sorted({v for v in ids if isinstance(v, str) and ids.count(v) > 1})
    ]
    return problems


def _utf16_len(text: str) -> int:
    return len(text.encode("utf-16-le")) // 2


def check_parse_errors(doc: dict, codes: Dict[str, int]) -> List[str]:
    rows = doc.get("cases")
    if not isinstance(rows, list) or not rows:
        return ["parse_error_cases: `cases` is empty"]
    problems = _unique(rows, "parse_error_cases")
    for row in rows:
        w = f"parse_error_cases[{row.get('id')}]"
        if row.get("entry") not in PARSE_ENTRIES:
            problems.append(f"{w}: unknown entry {row.get('entry')!r}")
        if ("formula" in row) == ("formula_repeat" in row):
            problems.append(f"{w}: exactly one of formula / formula_repeat")
        text = None
        if isinstance(row.get("formula"), str):
            text = row["formula"]
        elif isinstance(row.get("formula_repeat"), list):
            segments = row["formula_repeat"]
            if not all(
                isinstance(s, list) and len(s) == 2 and isinstance(s[0], str) and _int(s[1]) and s[1] > 0
                for s in segments
            ):
                problems.append(f"{w}: formula_repeat is a list of [text, count>0]")
            else:
                text = "".join(t * n for t, n in segments)
        elif "formula" in row:
            problems.append(f"{w}: formula is a string")
        if row.get("basis") not in BASES:
            problems.append(f"{w}: basis is one of {sorted(BASES)}")
        if (row.get("entry") in RECORD_ENTRIES) != ("field" in row):
            problems.append(f"{w}: `field` belongs to the record entries, and to them only")
        names = row.get("codes")
        if not isinstance(names, list) or not names or not all(isinstance(n, str) for n in names):
            problems.append(f"{w}: codes is a non-empty list of names")
            continue
        unknown = [n for n in names if n not in codes]
        if unknown:
            problems.append(f"{w}: not ParseErrorCode members: {unknown}")
        status = row.get("status")
        if not _int(status):
            problems.append(f"{w}: status is an integer")
        else:
            wanted = {STATUS_OF.get(n, DEFAULT_STATUS) for n in names}
            if wanted != {status}:
                problems.append(f"{w}: status {status} does not match its codes' status {sorted(wanted)}")
        start, end, line, column = (row.get(k) for k in ("start", "end", "line", "column"))
        if start is None or end is None:
            if not (start is None and end is None and line is None and column is None):
                problems.append(f"{w}: start / end / line / column are all null or all set")
        else:
            if not (_int(start) and _int(end) and _int(line) and _int(column)) or not 0 <= start <= end:
                problems.append(f"{w}: start <= end, all integers")
            elif text is not None:
                units = _utf16_len(text)
                if end > units:
                    problems.append(f"{w}: end {end} is past the {units}-unit text")
                else:
                    prefix = text.encode("utf-16-le")[: start * 2].decode("utf-16-le", "surrogatepass")
                    want_line = 1 + prefix.count("\n")
                    want_col = start - (_utf16_len(prefix[: prefix.rfind("\n") + 1]) if "\n" in prefix else 0) + 1
                    if (line, column) != (want_line, want_col):
                        problems.append(
                            f"{w}: line/column {line}:{column} disagree with start {start} ({want_line}:{want_col})"
                        )
        if row.get("entry") == "parse_reference" and (
            status != 1004 or start != 0 or (text is not None and end != _utf16_len(text))
        ):
            problems.append(f"{w}: parse_reference fails with 1004 over 0..length")
        if row.get("entry") == "cli_eval":
            if row.get("exit") != 65:
                problems.append(f"{w}: cli_eval exits 65")
            if "stderr_suffix" not in row:
                problems.append(f"{w}: cli_eval rows carry stderr_suffix (null when not asserted)")
        elif "exit" in row or "stderr_suffix" in row:
            problems.append(f"{w}: exit / stderr_suffix belong to cli_eval rows")
    return problems


def _expect_ok(expect, w: str, direction: str) -> List[str]:
    if not isinstance(expect, dict):
        return [f"{w}: expect entry is an object"]
    if "error" in expect:
        if not (isinstance(expect["error"], str) and expect.get("layer") in (1, 2)) or set(expect) != {
            "error",
            "layer",
        }:
            return [f"{w}: an error expectation is {{error, layer: 1|2}}"]
        return []
    if direction == "write":
        if set(expect) != {"serial", "format", "format_id"} or not isinstance(expect["serial"], (int, float)):
            return [f"{w}: a write expectation is {{serial, format, format_id}} or {{error, layer}}"]
        if (expect["format"] is None) != (expect["format_id"] is None):
            return [f"{w}: format and format_id are both null or both set"]
        return []
    if "value" in expect and expect["value"] is None and len(expect) == 1:
        return []
    date = expect.get("date")
    sub = {"millisecond", "microsecond"} & set(date or {})
    if not (
        isinstance(date, dict)
        and len(expect) == 1
        and len(sub) == 1
        and {"year", "month", "day", "hour", "minute", "second"} <= set(date)
    ):
        return [
            f"{w}: a read expectation is {{date: {{year..second, millisecond|microsecond}}}}, {{value: null}} or {{error, layer}}"
        ]
    return []


def check_date_values(doc: dict) -> List[str]:
    rows = doc.get("cases")
    if not isinstance(rows, list) or not rows:
        return ["date_value_cases: `cases` is empty"]
    problems = _unique(rows, "date_value_cases")
    for row in rows:
        w = f"date_value_cases[{row.get('id')}]"
        direction = row.get("direction")
        if direction not in ("write", "read"):
            problems.append(f"{w}: direction is write | read")
            continue
        if not isinstance(row.get("date1904"), bool):
            problems.append(f"{w}: date1904 is a bool")
        inp = row.get("input")
        if not isinstance(inp, dict):
            problems.append(f"{w}: input is an object")
            continue
        if direction == "write":
            if inp.get("kind") not in WRITE_KINDS:
                problems.append(f"{w}: input.kind is one of {sorted(WRITE_KINDS)}")
            if row.get("effective_format") not in EFFECTIVE_FORMATS:
                problems.append(f"{w}: effective_format is one of {sorted(EFFECTIVE_FORMATS)}")
        else:
            if ("serial" in inp) == ("cell" in inp) or len(inp) != 1:
                problems.append(f"{w}: a read input is exactly {{serial}} or {{cell}}")
            elif "cell" in inp and inp["cell"] not in ("blank", "text", "bool", "error"):
                problems.append(f"{w}: input.cell is blank | text | bool | error")
            elif "serial" in inp and not (
                isinstance(inp["serial"], (int, float)) or inp["serial"] in ("NaN", "Infinity", "-Infinity")
            ):
                problems.append(f"{w}: input.serial is a number or NaN / Infinity / -Infinity")
        expect = row.get("expect")
        only = row.get("only", sorted(SURFACES))
        if not isinstance(only, list) or not set(only) <= SURFACES or not only:
            problems.append(f"{w}: only lists surfaces from {sorted(SURFACES)}")
            continue
        if not isinstance(expect, dict) or set(expect) != set(only):
            problems.append(f"{w}: expect has exactly one entry per running surface {sorted(only)}")
            continue
        for surface in only:
            problems += _expect_ok(expect[surface], f"{w}.{surface}", direction)
    return problems


def check_roundtrip(doc: dict, pending: dict, ledger_ids) -> List[str]:
    rows = doc.get("cases")
    if not isinstance(rows, list) or not rows:
        return ["roundtrip_cases: `cases` is empty"]
    problems = _unique(rows, "roundtrip_cases")
    for row in rows:
        w = f"roundtrip_cases[{row.get('id')}]"
        if row.get("kind") not in ROUNDTRIP_KINDS:
            problems.append(f"{w}: kind is one of {sorted(ROUNDTRIP_KINDS)}")
        if row.get("scope") not in ("sheet", "workbook"):
            problems.append(f"{w}: scope is sheet | workbook")
        if not isinstance(row.get("record"), str) or not row["record"]:
            problems.append(f"{w}: record names the record type")
        surfaces = row.get("surfaces")
        if not isinstance(surfaces, list) or not surfaces or not set(surfaces) <= BINDING_SURFACES:
            problems.append(f"{w}: surfaces lists binding surfaces from {sorted(BINDING_SURFACES)}")
        ops = [row.get("get"), row.get("set")]
        for op in ops:
            if not (isinstance(op, dict) and all(isinstance(op.get(k), str) and op[k] for k in ("op", "js", "py"))):
                problems.append(f"{w}: get / set are {{op, js, py}}")
            elif ledger_ids is not None and op["op"] not in ledger_ids:
                problems.append(f"{w}: `{op['op']}` is not in names.yaml")
        create = row.get("create")
        if not isinstance(create, list) or not all(isinstance(c, str) for c in create):
            problems.append(f"{w}: create is a list of op ids")
        elif ledger_ids is not None:
            problems += [f"{w}: `{c}` is not in names.yaml" for c in create if c not in ledger_ids]
        if "clear" in row and (row.get("kind") != "readd" or not isinstance(row["clear"], str) or not row["clear"]):
            problems.append(f"{w}: clear names one identity field, on a readd row only")
    ids = {r.get("id") for r in rows}
    pend = pending.get("pending")
    if not isinstance(pend, list):
        return problems + ["roundtrip_pending: `pending` is a list"]
    seen = set()
    for item in pend:
        w = f"roundtrip_pending[{item.get('id') if isinstance(item, dict) else item}]"
        if not isinstance(item, dict) or item.get("id") not in ids:
            problems.append(f"{w}: id names no row of roundtrip_cases.json")
            continue
        if item["id"] in seen:
            problems.append(f"{w}: listed twice")
        seen.add(item["id"])
        for key in ("reason", "unit"):
            if not isinstance(item.get(key), str) or not item[key].strip():
                problems.append(f"{w}: {key} is a non-empty string")
        surfaces = item.get("surfaces")
        if not isinstance(surfaces, list) or not surfaces or not set(surfaces) <= BINDING_SURFACES:
            problems.append(f"{w}: surfaces lists binding surfaces from {sorted(BINDING_SURFACES)}")
    return problems


def _native_ok(value) -> bool:
    if value is None or isinstance(value, (bool, int, float, str)):
        return True
    if isinstance(value, dict):
        return (
            set(value) == {"error"}
            and isinstance(value["error"], str)
            and value["error"] in _js_enum_names("ErrorCode")
        ) or value == {"passthrough": True}
    if isinstance(value, list):
        return bool(value) and all(
            isinstance(r, list) and r and len(r) == len(value[0]) and all(_native_ok(c) for c in r) for r in value
        )
    return False


def check_to_native(doc: dict) -> List[str]:
    problems: List[str] = []
    cases = doc.get("cases")
    if not isinstance(cases, list) or not cases:
        problems.append("to_native_cases: `cases` is empty")
    else:
        for i, row in enumerate(cases):
            w = f"to_native_cases.cases[{i}]"
            if ("formula" in row) == ("cell" in row):
                problems.append(f"{w}: exactly one of formula / cell")
            if "native" not in row or not _native_ok(row["native"]):
                problems.append(
                    f"{w}: native is a scalar, null, {{error}}, {{passthrough}} or a rectangular list of rows"
                )
    typed = doc.get("typed_cases")
    if not isinstance(typed, list) or not typed:
        problems.append("to_native_cases: `typed_cases` is empty")
    else:
        problems += _unique(typed, "to_native_cases.typed_cases")
        for row in typed:
            w = f"to_native_cases.typed_cases[{row.get('id')}]"
            v, n = row.get("value"), row.get("native")
            if not (
                isinstance(v, dict)
                and set(v) == {"kind", "picture_id"}
                and v["kind"] == "picture"
                and isinstance(v["picture_id"], int)
                and not isinstance(v["picture_id"], bool)
                and 0 <= v["picture_id"] < 2**32
            ):
                problems.append(f"{w}: value is {{kind: picture, picture_id: uint32}}")
            elif n != {"picture": v["picture_id"]}:
                problems.append(f"{w}: native is {{picture: <value.picture_id>}}")
    facade = doc.get("facade_cases")
    if not isinstance(facade, list) or not facade:
        return problems + ["to_native_cases: `facade_cases` is empty"]
    problems += _unique(facade, "to_native_cases.facade_cases")
    for row in facade:
        w = f"to_native_cases.facade_cases[{row.get('id')}]"
        call = row.get("call")
        if call not in NATIVE_CALLS:
            problems.append(f"{w}: call is one of {sorted(NATIVE_CALLS)}")
            continue
        source = [k for k in ("formula", "cell", "range") if k in row]
        wanted = ["formula"] if call.startswith("evaluate") else ["cell"] if call == "get_value" else ["range"]
        if source != wanted or not isinstance(row[wanted[0]], str):
            problems.append(f"{w}: {call} takes {wanted[0]}")
        if "native" not in row or not _native_ok(row["native"]):
            problems.append(f"{w}: native is a scalar, null, {{error}} or a rectangular list of rows")
        elif call in ("evaluate_formula_array", "get_values") and not isinstance(row["native"], list):
            problems.append(f"{w}: {call} always returns a two-dimensional list")
    return problems


def _host_native_ok(value) -> bool:
    if isinstance(value, list):
        return (
            bool(value)
            and isinstance(value[0], list)
            and all(
                isinstance(row, list)
                and row
                and len(row) == len(value[0])
                and all(not isinstance(cell, list) and _host_native_ok(cell) for cell in row)
                for row in value
            )
        )
    if isinstance(value, dict) and set(value) == {"picture"}:
        return _int(value["picture"]) and 0 <= value["picture"] < 2**32
    return value != {"passthrough": True} and _native_ok(value)


def _host_area_ok(area) -> bool:
    if not isinstance(area, dict) or set(area) != {"range", "sheet_name", "values"}:
        return False
    range_ = area["range"]
    if not isinstance(range_, dict) or set(range_) != {"sheet", "rect"}:
        return False
    rect = range_["rect"]
    return (
        _int(range_["sheet"])
        and range_["sheet"] >= 0
        and isinstance(area["sheet_name"], str)
        and bool(area["sheet_name"])
        and isinstance(rect, dict)
        and set(rect) == HOST_RECT_FIELDS
        and all(_int(coordinate) and coordinate >= 0 for coordinate in rect.values())
        and rect["first_row"] <= rect["last_row"]
        and rect["first_col"] <= rect["last_col"]
        and isinstance(area["values"], list)
        and _host_native_ok(area["values"])
    )


def _host_arg_ok(argument) -> bool:
    if isinstance(argument, dict):
        if set(argument) == {"omitted"}:
            return argument["omitted"] is True
        if set(argument) == {"areas"}:
            areas = argument["areas"]
            return isinstance(areas, list) and bool(areas) and all(_host_area_ok(area) for area in areas)
    return _host_native_ok(argument)


def _host_result_ok(result) -> bool:
    if isinstance(result, list):
        # Inputs deliberately include empty and ragged arrays.
        return all(
            isinstance(row, list) and all(not isinstance(cell, list) and _host_native_ok(cell) for cell in row)
            for row in result
        )
    if isinstance(result, dict):
        if set(result) == {"unset"}:
            return result["unset"] is True
        if set(result) == {"array_shape"}:
            shape = result["array_shape"]
            return (
                isinstance(shape, dict)
                and set(shape) == {"rows", "cols"}
                and all(_int(dimension) and dimension >= 0 for dimension in shape.values())
            )
        if set(result) == {"utf8", "utf16"}:
            return all(
                isinstance(result[key], list)
                and bool(result[key])
                and all(_int(unit) and 0 <= unit < limit for unit in result[key])
                for key, limit in (("utf8", 2**8), ("utf16", 2**16))
            )
        if set(result) == {"text_repeat"}:
            repeat = result["text_repeat"]
            return (
                isinstance(repeat, list)
                and len(repeat) == 2
                and isinstance(repeat[0], str)
                and _int(repeat[1])
                and repeat[1] > 0
            )
    return _host_native_ok(result)


def _host_caller_ok(caller) -> bool:
    if caller is None:
        return True
    if not isinstance(caller, dict) or set(caller) != {"sheet_index", "cell"}:
        return False
    cell = caller["cell"]
    return (
        _int(caller["sheet_index"])
        and caller["sheet_index"] >= 0
        and isinstance(cell, dict)
        and set(cell) == {"row", "col"}
        and all(_int(coordinate) and coordinate >= 0 for coordinate in cell.values())
    )


def _host_surfaces_ok(only) -> bool:
    return (
        isinstance(only, list)
        and bool(only)
        and all(isinstance(surface, str) and surface in HOST_SURFACES for surface in only)
        and len(set(only)) == len(only)
    )


def _host_cell_ok(cell) -> bool:
    return isinstance(cell, str) and re.fullmatch(r"[A-Z]+[1-9][0-9]*", cell) is not None


def _host_params_ok(params) -> bool:
    return isinstance(params, list) and all(
        isinstance(param, dict)
        and set(param) == {"kind", "optional"}
        and _int(param["kind"])
        and param["kind"] in (0, 1, 2)
        and isinstance(param["optional"], bool)
        for param in params
    )


def _check_host_call(row: dict, w: str) -> List[str]:
    if set(row) - {"only"} != HOST_CALL_FIELDS:
        return [f"{w}: fields are {', '.join(sorted(HOST_CALL_FIELDS))}, with optional only"]
    problems = []
    if "only" in row and not _host_surfaces_ok(row["only"]):
        problems.append(f"{w}: only lists distinct surfaces from {sorted(HOST_SURFACES)}")
    sheet = row["sheet"]
    if not isinstance(sheet, dict) or not all(
        _host_cell_ok(cell) and _host_native_ok(value) for cell, value in sheet.items()
    ):
        problems.append(f"{w}: sheet maps A1 cells to native values")
    context = row["context"]
    if not isinstance(context, str) or context not in HOST_CONTEXTS:
        problems.append(f"{w}: context is one of {sorted(HOST_CONTEXTS)}")
    params = row["params"]
    if not _host_params_ok(params):
        problems.append(f"{w}: params is a list of {{kind: 0 | 1 | 2, optional: bool}}")
    repeat = row["repeating_count"]
    repeat_ok = _int(repeat) and isinstance(params, list) and 0 <= repeat <= len(params)
    if not repeat_ok:
        problems.append(f"{w}: repeating_count is an integer between zero and the parameter count")
    if not isinstance(row["recalc_always"], bool):
        problems.append(f"{w}: recalc_always is a bool")
    if not isinstance(row["formula"], str) or not row["formula"].startswith("=HOSTTEST("):
        problems.append(f"{w}: formula starts with =HOSTTEST(")
    args = row["args_expected"]
    if not isinstance(args, list) or not all(
        isinstance(call, list) and all(_host_arg_ok(arg) for arg in call) for call in args
    ):
        problems.append(f"{w}: args_expected lists one argument list per invocation")
    elif args and repeat_ok:
        arity = len(args[0])
        excess = arity - len(params)
        if excess < 0 or arity > 255 or (excess and (repeat == 0 or excess % repeat)):
            problems.append(f"{w}: invocation arity must fit the parameters and repeating group")
        if any(len(call) != arity for call in args):
            problems.append(f"{w}: every invocation has the same arity")
    count = row["calls_expected"]
    if not (_int(count) and isinstance(args, list) and count == len(args)):
        problems.append(f"{w}: calls_expected matches the number of argument lists")
    callers = row["caller"]
    if not (
        isinstance(callers, list)
        and isinstance(args, list)
        and len(callers) == len(args)
        and all(_host_caller_ok(caller) for caller in callers)
    ):
        problems.append(f"{w}: caller lists null or a caller record for each invocation")
    elif context == "data_table":
        # A lifted formula can invoke the callback more than once per pass.
        passes = (True, False, True) if row["recalc_always"] else (False, True)
        pass_size = len(args) // len(passes)
        if args != args[:pass_size] * len(passes):
            problems.append(f"{w}: data table repeats its arguments in every evaluation pass")
        presence = [present for present in passes for _ in range(pass_size)]
        if [caller is not None for caller in callers] != presence:
            problems.append(
                f"{w}: data table callers are present during settle and restore, absent during substitution"
            )
    elif any((caller is not None) != (context == "cell") for caller in callers):
        problems.append(f"{w}: callers are present only for cell invocations")
    if not _host_result_ok(row["result"]):
        problems.append(f"{w}: result is a callback value or an input recipe")
    if context in ("cf", "dv") and not isinstance(row["expected"], bool):
        problems.append(f"{w}: expected is a bool for cf and dv")
    elif not _host_native_ok(row["expected"]):
        problems.append(f"{w}: expected is a native value")
    return problems


def _check_host_registration_flags(
    spec: dict, path: str, allow_numeric_recalc: bool, w: str, *, allow_mode_type_probe: bool = False
) -> List[str]:
    problems = []
    if "mode" in spec and not _int(spec["mode"]):
        # Only these kinds are a TypeError on every binding; null and fractions are not.
        type_probe = isinstance(spec["mode"], (str, bool, list, dict))
        if not (allow_mode_type_probe and type_probe):
            problems.append(f"{w}: {path}.mode is an integer ordinal")
    if "on_cancel" in spec and not isinstance(spec["on_cancel"], bool):
        problems.append(f"{w}: {path}.on_cancel is a bool")
    if "recalc_always" in spec:
        recalc_always = spec["recalc_always"]
        if not isinstance(recalc_always, bool) and not (_int(recalc_always) and allow_numeric_recalc):
            problems.append(f"{w}: numeric {path}.recalc_always is limited to C-only or binding type-probe rows")
    return problems


def _check_host_registration(row: dict, w: str) -> List[str]:
    if set(row) != HOST_REGISTRATION_FIELDS:
        return [f"{w}: fields are {', '.join(sorted(HOST_REGISTRATION_FIELDS))}"]
    problems = []
    spec = row["spec"]
    if not isinstance(spec, dict):
        problems.append(f"{w}: spec is an object")
    else:
        unknown = set(spec) - HOST_SPEC_FIELDS
        if unknown:
            problems.append(f"{w}: unknown spec fields {sorted(unknown)}")
        only = spec.get("only", ["c", "js", "py"])
        surfaces_ok = _host_surfaces_ok(only)
        if not surfaces_ok:
            problems.append(f"{w}: spec.only lists distinct surfaces from {sorted(HOST_SURFACES)}")
        operation = spec.get("operation", "add")
        if not isinstance(operation, str) or operation not in HOST_OPERATIONS:
            problems.append(f"{w}: spec.operation is one of {sorted(HOST_OPERATIONS)}")
        allow_numeric_recalc = only == ["c"] or row["c_status"] is None
        bindings = [surface for surface in ("js", "py") if surfaces_ok and surface in only]
        allow_mode_type_probe = (
            row["c_status"] is None
            and bool(bindings)
            and all(row[f"{surface}_error"] == "TypeError" for surface in bindings)
        )
        problems.extend(
            _check_host_registration_flags(
                spec, "spec", allow_numeric_recalc, w, allow_mode_type_probe=allow_mode_type_probe
            )
        )
        if "expected_name" in spec:
            name = spec["expected_name"]
            if not (
                (operation == "get" and name is None)
                or (operation in ("add", "get") and isinstance(name, str) and name)
            ):
                problems.append(f"{w}: spec.expected_name names an added or found function, or null for an absent get")
        if "expected_mode" in spec:
            expected_mode = spec["expected_mode"]
            name = spec.get("expected_name")
            present_get = operation == "get" and isinstance(name, str) and bool(name)
            if not _int(expected_mode) or not 0 <= expected_mode <= 2:
                problems.append(f"{w}: spec.expected_mode is a host function mode ordinal")
            if row["c_status"] != "OK" or not (present_get or operation == "get_at"):
                problems.append(f"{w}: spec.expected_mode requires a successful get_at, or a get with expected_name")
        before = spec.get("before")
        if before is not None:
            if not isinstance(before, dict):
                problems.append(f"{w}: spec.before is an object")
            elif "register" in before:
                register = before["register"]
                if isinstance(register, dict):
                    unknown_register_fields = set(register) - HOST_REGISTER_FIELDS
                    if unknown_register_fields:
                        problems.append(
                            f"{w}: before.register has unknown spec fields {sorted(unknown_register_fields)}"
                        )
                    problems.extend(
                        _check_host_registration_flags(register, "before.register", allow_numeric_recalc, w)
                    )
                else:
                    problems.append(f"{w}: before.register is a registration spec object")
    for key, names in _host_status_names().items():
        value = row[key]
        if value is not None and not (isinstance(value, str) and value in names):
            problems.append(f"{w}: unrecognized {key} {value!r}")
    return problems


def _check_host_async(row: dict, w: str) -> List[str]:
    required = {"id", "spec", "fixture", "steps", "invocations", "cancels"}
    if set(row) - {"only", "callback"} != required:
        return [f"{w}: fields are {', '.join(sorted(required))}, with optional callback and only"]
    problems = []

    def is_formula(value) -> bool:
        return isinstance(value, str) and value.startswith("=") and len(value) > 1

    def is_count(value) -> bool:
        return _int(value) and value >= 0

    if "only" in row and not _host_surfaces_ok(row["only"]):
        problems.append(f"{w}: only lists distinct surfaces from {sorted(HOST_SURFACES)}")
    for field in ("invocations", "cancels"):
        if not is_count(row[field]):
            problems.append(f"{w}: {field} is a non-negative integer")

    spec = row["spec"]
    mode = None
    if not isinstance(spec, dict) or set(spec) != {"mode", "params", "on_cancel"}:
        problems.append(f"{w}: spec fields are mode, on_cancel, params")
    else:
        mode = spec["mode"]
        if not _int(mode) or mode not in (1, 2):
            problems.append(f"{w}: spec.mode is 1 (async) or 2 (stream)")
        if spec["on_cancel"] is not True:
            problems.append(f"{w}: spec.on_cancel is true")
        if not _host_params_ok(spec["params"]):
            problems.append(f"{w}: spec.params is a list of {{kind: 0 | 1 | 2, optional: bool}}")

    fixture = row["fixture"]
    calc_mode = None
    if not isinstance(fixture, dict):
        problems.append(f"{w}: fixture is an object")
    else:
        if set(fixture) - {"calc_mode", "sheet", "formulas"}:
            problems.append(f"{w}: fixture fields are calc_mode, formulas, sheet")
        calc_mode = fixture.get("calc_mode")
        if calc_mode not in ("auto", "manual"):
            problems.append(f"{w}: fixture.calc_mode is auto or manual")
        sheet = fixture.get("sheet")
        if not isinstance(sheet, dict) or not all(
            _host_cell_ok(cell) and _host_native_ok(value) for cell, value in sheet.items()
        ):
            problems.append(f"{w}: fixture.sheet maps A1 cells to native values")
        formulas = fixture.get("formulas")
        if not isinstance(formulas, dict) or not all(
            _host_cell_ok(cell) and is_formula(value) for cell, value in formulas.items()
        ):
            problems.append(f"{w}: fixture.formulas maps A1 cells to formulas beginning with =")

    callback = row.get("callback", {"inline": None})
    if not isinstance(callback, dict) or set(callback) != {"inline"}:
        problems.append(f"{w}: callback, when present, is an object with inline")
    elif "callback" in row:
        inline = callback["inline"]
        if not (
            isinstance(inline, dict)
            and set(inline) == {"post", "final"}
            and _host_native_ok(inline["post"])
            and isinstance(inline["final"], bool)
        ):
            problems.append(f"{w}: callback.inline is {{post: native value, final: bool}}")
        elif mode == 1 and not inline["final"]:
            problems.append(f"{w}: an inline async post is final")

    step_fields = {
        "set_formula": {"cell", "formula"},
        "set_value": {"cell", "value"},
        "clear": {"cell"},
        "insert_rows": {"sheet", "at", "count"},
        "recalc": set(),
        "recalc_full": set(),
        "read": {"cell", "expect"},
        "cf": {"cell", "expect"},
        "post": {"token", "final", "thread", "status"},
        "end": {"token", "thread", "status"},
        "remove": set(),
        "expect": {"invocations", "cancels", "pending"},
        "destroy": set(),
    }
    steps = row["steps"]
    if not isinstance(steps, list) or not steps:
        return problems + [f"{w}: steps is a non-empty list"]
    if steps[-1] != {"destroy": {}}:
        problems.append(f"{w}: the last step is destroy")

    observed_tokens = 0
    observed_cancels = 0
    evaluated = False
    for index, step in enumerate(steps):
        step_where = f"{w}.steps[{index}]"
        if not isinstance(step, dict) or len(step) != 1:
            problems.append(f"{step_where}: step has exactly one verb")
            continue
        verb, args = next(iter(step.items()))
        if verb not in step_fields:
            problems.append(f"{step_where}: unknown verb {verb!r}")
            continue
        step_where += f".{verb}"
        if verb == "destroy" and index != len(steps) - 1:
            problems.append(f"{step_where}: destroy is only allowed as the last step")
        if not isinstance(args, dict):
            problems.append(f"{step_where}: step arguments are an object")
            continue
        fields = set(args)
        required = step_fields[verb]
        if verb == "post":
            if fields - {"value", "array"} != required or len(fields & {"value", "array"}) != 1:
                problems.append(
                    f"{step_where}: requires token, final, thread, status and exactly one of value or array"
                )
                continue
        elif verb == "expect":
            if not fields or not fields <= required:
                problems.append(f"{step_where}: expects at least one of invocations, cancels, pending")
                continue
        elif fields != required:
            problems.append(f"{step_where}: fields are {', '.join(sorted(required)) or '(none)'}")
            continue

        if "cell" in args and not _host_cell_ok(args["cell"]):
            problems.append(f"{step_where}: cell is an A1 address")
        if verb == "set_formula" and not is_formula(args["formula"]):
            problems.append(f"{step_where}: formula begins with =")
        if verb == "set_value" and not _host_native_ok(args["value"]):
            problems.append(f"{step_where}: value is a native value")
        if verb == "insert_rows" and not (
            is_count(args["sheet"]) and is_count(args["at"]) and _int(args["count"]) and args["count"] > 0
        ):
            problems.append(f"{step_where}: sheet and at are zero-based indices and count is positive")
        if verb == "read" and not _host_native_ok(args["expect"]):
            problems.append(f"{step_where}: expect is a native value")
        if verb == "cf" and not isinstance(args["expect"], bool):
            problems.append(f"{step_where}: expect is a bool")
        if verb in ("recalc", "recalc_full") or (verb in ("read", "cf") and calc_mode == "auto"):
            evaluated = True
        if verb in ("post", "end"):
            token = args["token"]
            if not _int(token) or not 1 <= token <= observed_tokens:
                problems.append(
                    f"{step_where}: token is a positive ordinal covered by an earlier expect.invocations checkpoint"
                )
            thread = args["thread"]
            if thread not in ("caller", "other"):
                problems.append(f"{step_where}: thread is caller or other")
            elif thread == "other" and row.get("only") != ["c"]:
                problems.append(f'{step_where}: thread other requires only ["c"]')
            if args["status"] not in ("OK", "NOT_FOUND", "INVALID_ARGUMENT", "PRECONDITION_FAILED"):
                problems.append(f"{step_where}: status is OK, NOT_FOUND, INVALID_ARGUMENT or PRECONDITION_FAILED")
        if verb == "post":
            if "value" in args and (isinstance(args["value"], list) or not _host_native_ok(args["value"])):
                problems.append(f"{step_where}: value is a native scalar")
            if "array" in args and (not isinstance(args["array"], list) or not _host_native_ok(args["array"])):
                problems.append(f"{step_where}: array is a rectangular native array")
            if not isinstance(args["final"], bool):
                problems.append(f"{step_where}: final is a bool")
        if verb == "expect":
            if "pending" in args and not isinstance(args["pending"], bool):
                problems.append(f"{step_where}: pending is a bool")
            if "cancels" in args:
                count = args["cancels"]
                if not (is_count(count) and is_count(row["cancels"]) and observed_cancels <= count <= row["cancels"]):
                    problems.append(f"{step_where}: cancels never decreases and fits the row total")
                else:
                    observed_cancels = count
            if "invocations" in args:
                count = args["invocations"]
                if not (
                    is_count(count)
                    and is_count(row["invocations"])
                    and observed_tokens <= count <= row["invocations"]
                    and (count == observed_tokens or evaluated)
                ):
                    problems.append(f"{step_where}: invocations increases only after evaluation and fits the row total")
                else:
                    # Each invocation in these fixtures creates one token.
                    observed_tokens = count
                    evaluated = False
    return problems


def check_host_functions(doc: dict) -> List[str]:
    problems = []
    for section, check in (
        ("calls", _check_host_call),
        ("registrations", _check_host_registration),
        ("async", _check_host_async),
    ):
        table = f"host_function_cases.{section}"
        rows = doc.get(section)
        if not isinstance(rows, list) or not rows or not all(isinstance(row, dict) for row in rows):
            problems.append(f"{table}: expected a non-empty list of objects")
            continue
        problems += _unique(rows, table)
        for row in rows:
            problems += check(row, f"{table}[{row.get('id')}]")
    return problems


def check_host_engine_ids(doc: dict, sources: Dict[str, str]) -> List[str]:
    """Each engine test's quoted `<prefix>NN_*` ids equal the section's ids with that prefix."""
    problems = []
    for section, prefix, path in HOST_ENGINE_TESTS:
        expected = {
            row["id"]
            for row in doc.get(section) or []
            if isinstance(row, dict) and isinstance(row.get("id"), str) and row["id"].startswith(prefix)
        }
        found = set(re.findall(rf'"({prefix}[0-9]{{2}}_[a-z0-9_]+)"', sources[path]))
        missing, extra = sorted(expected - found), sorted(found - expected)
        if missing:
            problems.append(f"{path}: missing host_function_cases.{section} ids: {', '.join(missing)}")
        if extra:
            problems.append(f"{path}: ids not in host_function_cases.{section}: {', '.join(extra)}")
    return problems


def _ledger_ids():
    try:
        return set(load_yaml((TOOLS_API / "names.yaml").read_text(encoding="utf-8"))["entries"])
    except ImportError:
        return None


def _load(name: str) -> dict:
    return json.loads((TOOLS_API / name).read_text(encoding="utf-8"))


def check_all() -> List[str]:
    return (
        check_parse_errors(_load("parse_error_cases.json"), parse_error_codes())
        + check_date_values(_load("date_value_cases.json"))
        + check_roundtrip(_load("roundtrip_cases.json"), _load("roundtrip_pending.json"), _ledger_ids())
        + check_to_native(_load("to_native_cases.json"))
        + check_host_functions(_load("host_function_cases.json"))
        + check_host_engine_ids(
            _load("host_function_cases.json"),
            {path: (REPO_ROOT / path).read_text(encoding="utf-8") for _, _, path in HOST_ENGINE_TESTS},
        )
    )


def self_test() -> List[str]:
    """Malformed rows each validator must reject; returns the ones it let through."""
    codes = parse_error_codes()
    good_parse = {
        "id": "x",
        "entry": "set_formula",
        "formula": "=(1+2",
        "codes": ["ExpectedCloseParen"],
        "status": 1006,
        "start": None,
        "end": None,
        "line": None,
        "column": None,
        "basis": "design",
    }
    good_date = {
        "id": "x",
        "direction": "read",
        "date1904": False,
        "input": {"serial": 1.0},
        "expect": {
            "js": {"date": {"year": 1900, "month": 1, "day": 1, "hour": 0, "minute": 0, "second": 0, "millisecond": 0}},
            "py": {"date": {"year": 1900, "month": 1, "day": 1, "hour": 0, "minute": 0, "second": 0, "microsecond": 0}},
        },
    }
    good_rt = {
        "id": "x",
        "kind": "patch",
        "scope": "sheet",
        "record": "R",
        "get": {"op": "a.get", "js": "a", "py": "a"},
        "set": {"op": "a.set", "js": "b", "py": "b"},
        "create": [],
        "surfaces": ["py"],
    }
    good_native = {
        "cases": [{"formula": "=1", "native": 1}],
        "typed_cases": [{"id": "p", "value": {"kind": "picture", "picture_id": 3}, "native": {"picture": 3}}],
        "facade_cases": [{"id": "x", "call": "evaluate_formula", "formula": "=1", "native": 1}],
    }
    good_host_call = {
        "id": "one_argument",
        "sheet": {"A1": 1},
        "context": "cell",
        "params": [{"kind": 0, "optional": False}],
        "repeating_count": 0,
        "recalc_always": False,
        "formula": "=HOSTTEST(A1)",
        "args_expected": [[1]],
        "result": 7,
        "expected": 7,
        "calls_expected": 1,
        "caller": [{"sheet_index": 0, "cell": {"row": 4, "col": 3}}],
    }
    good_host_registration = {
        "id": "no_parameters",
        "spec": {"params": []},
        "c_status": "OK",
        "js_error": None,
        "py_error": None,
    }
    good_host_mode_registration = {
        "id": "get_mode",
        "spec": {
            "operation": "get",
            "name": "HOSTTEST",
            "before": {"register": {"mode": 1, "on_cancel": True}},
            "expected_name": "HOSTTEST",
            "expected_mode": 1,
            "only": ["c"],
        },
        "c_status": "OK",
        "js_error": None,
        "py_error": None,
    }
    good_host_mode_type_probe = {
        "id": "wrong_mode_type",
        "spec": {"mode": "1"},
        "c_status": None,
        "js_error": "TypeError",
        "py_error": "TypeError",
    }
    async_post = {"token": 1, "value": 42, "final": False, "thread": "other", "status": "OK"}
    async_read = {"read": {"cell": "D5", "expect": {"error": "Busy"}}}
    async_setup = [{"recalc": {}}, {"expect": {"invocations": 1}}]
    async_destroy = {"destroy": {}}
    good_host_async = {
        "id": "stream_post",
        "spec": {"mode": 2, "params": good_host_call["params"], "on_cancel": True},
        "fixture": {"calc_mode": "manual", "sheet": {"A1": 1}, "formulas": {"D5": "=HOSTTEST(A1)"}},
        "steps": [*async_setup, {"post": async_post}, async_read, async_destroy],
        "invocations": 1,
        "cancels": 1,
        "only": ["c"],
    }
    async_end_on_async = {
        "spec": {"mode": 1, "params": good_host_call["params"], "on_cancel": True},
        "steps": [
            *async_setup,
            {"end": {"token": 1, "thread": "caller", "status": "PRECONDITION_FAILED"}},
            async_destroy,
        ],
    }
    pending_ok = {"pending": []}

    def with_(base: dict, **kw) -> dict:
        out = dict(base)
        out.update(kw)
        return out

    def parse(row):
        return check_parse_errors({"cases": [row]}, codes)

    def date(row):
        return check_date_values({"cases": [row]})

    def rt(row, pending=pending_ok):
        return check_roundtrip({"cases": [row]}, pending, {"a.get", "a.set"})

    def host(call=good_host_call, registration=good_host_registration, async_case=good_host_async):
        return check_host_functions({"calls": [call], "registrations": [registration], "async": [async_case]})

    def host_async(**overrides):
        return host(async_case=with_(good_host_async, **overrides))

    engine_doc = {"calls": [{"id": "call_01_x"}, {"id": "named_row"}], "async": [{"id": "async_01_y"}]}
    engine_sources = {
        HOST_ENGINE_TESTS[0][2]: '{"call_01_x", Context::kCell}',
        HOST_ENGINE_TESTS[1][2]: 'AsyncCase{"async_01_y",',
    }

    def engine(**sources):
        return check_host_engine_ids(engine_doc, {**engine_sources, **sources})

    table_call = with_(
        good_host_call,
        context="data_table",
        args_expected=[[1], [1]],
        calls_expected=2,
        caller=[None, good_host_call["caller"][0]],
    )
    volatile_table_call = with_(
        table_call,
        recalc_always=True,
        args_expected=[[1]] + table_call["args_expected"],
        calls_expected=3,
        caller=good_host_call["caller"] + table_call["caller"],
    )
    # The well-formed rows must pass, or the negatives below prove nothing.
    baseline = parse(good_parse) + date(good_date) + rt(good_rt) + check_to_native(good_native)
    baseline += host() + host(table_call) + host(volatile_table_call) + host_async(**async_end_on_async)
    baseline += host(registration=good_host_mode_registration)
    baseline += host(registration=good_host_mode_type_probe)
    baseline += host(registration=with_(good_host_mode_type_probe, spec={"mode": "1", "only": ["js"]}, py_error=None))
    if baseline:
        return [f"well-formed fixture rejected: {baseline}"]
    negatives: Dict[str, Callable[[], List[str]]] = {
        "unknown code": lambda: parse(with_(good_parse, codes=["NoSuchCode"])),
        "status disagrees with code": lambda: parse(with_(good_parse, status=1001)),
        "unknown entry": lambda: parse(with_(good_parse, entry="nope")),
        "both formula and formula_repeat": lambda: parse(with_(good_parse, formula_repeat=[["=", 1]])),
        "start past end": lambda: parse(with_(good_parse, start=5, end=2, line=1, column=6)),
        "line/column off": lambda: parse(with_(good_parse, start=2, end=3, line=1, column=9)),
        "end past text": lambda: parse(with_(good_parse, start=0, end=99, line=1, column=1)),
        "partial position": lambda: parse(with_(good_parse, start=1)),
        "bad basis": lambda: parse(with_(good_parse, basis="guess")),
        "field on a plain entry": lambda: parse(with_(good_parse, field="formula1")),
        "duplicate id": lambda: check_parse_errors({"cases": [good_parse, good_parse]}, codes),
        "date: bad direction": lambda: date(with_(good_date, direction="sideways")),
        "date: surface missing from expect": lambda: date(with_(good_date, expect={"js": good_date["expect"]["js"]})),
        "date: error without layer": lambda: date(
            with_(good_date, expect={"js": {"error": "X"}, "py": {"error": "X"}})
        ),
        "round trip: op not in ledger": lambda: rt(with_(good_rt, set={"op": "z.set", "js": "b", "py": "b"})),
        "round trip: bad surface": lambda: rt(with_(good_rt, surfaces=["java"])),
        "pending names no row": lambda: rt(
            good_rt, {"pending": [{"id": "ghost", "surfaces": ["py"], "reason": "r", "unit": "U"}]}
        ),
        "pending without reason": lambda: rt(
            good_rt, {"pending": [{"id": "x", "surfaces": ["py"], "reason": "", "unit": "U"}]}
        ),
        "native: ragged grid": lambda: check_to_native(
            {
                "cases": good_native["cases"],
                "typed_cases": good_native["typed_cases"],
                "facade_cases": [{"id": "x", "call": "evaluate_formula", "formula": "=1", "native": [[1, 2], [3]]}],
            }
        ),
        "native: array call returning a scalar": lambda: check_to_native(
            {
                "cases": good_native["cases"],
                "typed_cases": good_native["typed_cases"],
                "facade_cases": [{"id": "x", "call": "evaluate_formula_array", "formula": "=1", "native": 1}],
            }
        ),
        "native: typed row with a non-picture kind": lambda: check_to_native(
            with_(
                good_native,
                typed_cases=[{"id": "p", "value": {"kind": "text", "picture_id": 3}, "native": {"picture": 3}}],
            )
        ),
        "native: typed row with a different id": lambda: check_to_native(
            with_(
                good_native,
                typed_cases=[{"id": "p", "value": {"kind": "picture", "picture_id": 3}, "native": {"picture": 4}}],
            )
        ),
        "native: unknown error member": lambda: check_to_native(
            with_(good_native, cases=[{"formula": "=NA()", "native": {"error": "#N/A"}}])
        ),
        "host: non-boolean recalc flag": lambda: host(with_(good_host_call, recalc_always=1)),
        "host: call count disagrees": lambda: host(with_(good_host_call, calls_expected=2)),
        "host: malformed native grid": lambda: host(with_(good_host_call, expected=[1, [2]])),
        "host: unknown error member": lambda: host(with_(good_host_call, expected={"error": "NoSuchError"})),
        "host: malformed registration": lambda: host(registration=with_(good_host_registration, js_error=4005)),
        "host: unknown C status": lambda: host(registration=with_(good_host_registration, c_status="NOPE_STATUS")),
        "host: unknown JS error": lambda: host(registration=with_(good_host_registration, js_error="Whatever")),
        "host: unknown Python error": lambda: host(registration=with_(good_host_registration, py_error="BogusError")),
        "host: unexpected builtin Python error": lambda: host(
            registration=with_(good_host_registration, py_error="KeyError")
        ),
        "host: unknown registration field": lambda: host(registration=with_(good_host_registration, c_error="OK")),
        "host: non-object spec": lambda: host(registration=with_(good_host_registration, spec=[])),
        "host: unknown context": lambda: host(with_(good_host_call, context="sheet")),
        "host: parameter kind out of range": lambda: host(
            with_(good_host_call, params=[{"kind": 3, "optional": False}])
        ),
        "host: non-boolean optional flag": lambda: host(with_(good_host_call, params=[{"kind": 0, "optional": 0}])),
        "host: repeating count exceeds parameters": lambda: host(with_(good_host_call, repeating_count=2)),
        "host: malformed result recipe": lambda: host(with_(good_host_call, result={"text_repeat": ["a", 0]})),
        "host: sheet key is not an A1 cell": lambda: host(with_(good_host_call, sheet={"A0": 1})),
        "host: sheet value is not native": lambda: host(with_(good_host_call, sheet={"A1": {"passthrough": True}})),
        "host: misspelled spec field": lambda: host(registration=with_(good_host_registration, spec={"nmae": "x"})),
        "host: invalid registration surface": lambda: host(
            registration=with_(good_host_registration, spec={"only": ["rust"]})
        ),
        "host: invalid call surface": lambda: host(with_(good_host_call, only=["wasm"])),
        "host: invalid registration operation": lambda: host(
            registration=with_(good_host_registration, spec={"operation": "get_param_at"})
        ),
        "host: fractional mode as a type probe": lambda: host(
            registration=with_(good_host_mode_type_probe, spec={**good_host_mode_type_probe["spec"], "mode": 1.5})
        ),
        "host: null mode as a type probe": lambda: host(
            registration=with_(good_host_mode_type_probe, spec={**good_host_mode_type_probe["spec"], "mode": None})
        ),
        "host: non-integer registration mode": lambda: host(
            registration=with_(good_host_mode_type_probe, c_status="INVALID_ARGUMENT")
        ),
        "host: non-integer mode without a type error on every binding": lambda: host(
            registration=with_(good_host_mode_type_probe, py_error=None)
        ),
        "host: non-integer mode with no binding surface": lambda: host(
            registration=with_(good_host_mode_type_probe, spec={"mode": "1", "only": ["c"]})
        ),
        "host: non-boolean cancellation callback": lambda: host(
            registration=with_(good_host_registration, spec={"mode": 1, "on_cancel": 1})
        ),
        "host: expected mode outside getter": lambda: host(
            registration=with_(good_host_registration, spec={"expected_mode": 0})
        ),
        "host: expected mode on a get without a found name": lambda: host(
            registration=with_(
                good_host_mode_registration,
                spec={k: v for k, v in good_host_mode_registration["spec"].items() if k != "expected_name"},
            )
        ),
        "host: row-control key in a setup registration": lambda: host(
            registration=with_(
                good_host_mode_registration,
                spec={
                    **good_host_mode_registration["spec"],
                    "before": {"register": {"mode": 1, "on_cancel": True, "operation": "get"}},
                },
            )
        ),
        "host: setup registration as a string": lambda: host(
            registration=with_(
                good_host_mode_registration,
                spec={**good_host_mode_registration["spec"], "before": {"register": "HOSTTEST"}},
            )
        ),
        "host: numeric recalc flag on mixed surfaces": lambda: host(
            registration=with_(good_host_registration, spec={"recalc_always": 1})
        ),
        "host: invalid expected name": lambda: host(
            registration=with_(good_host_registration, spec={"operation": "get", "expected_name": 1})
        ),
        "host: obsolete reference area shape": lambda: host(
            with_(
                good_host_call,
                args_expected=[
                    [
                        {
                            "areas": [
                                {
                                    "sheet": 0,
                                    "sheet_name": "Sheet1",
                                    "rect": {"first_row": 0, "first_col": 0, "last_row": 0, "last_col": 0},
                                    "values": [[1]],
                                }
                            ]
                        }
                    ]
                ],
            )
        ),
        "host engine ids: baseline accepted": lambda: not engine(),
        "host engine ids: call row missing": lambda: engine(**{HOST_ENGINE_TESTS[0][2]: ""}),
        "host engine ids: extra call id": lambda: engine(**{HOST_ENGINE_TESTS[0][2]: '"call_01_x" "call_02_z"'}),
        "host engine ids: async row missing": lambda: engine(**{HOST_ENGINE_TESTS[1][2]: '"async_1_y"'}),
        "host engine ids: extra async id": lambda: engine(**{HOST_ENGINE_TESTS[1][2]: '"async_01_y" "async_02_z"'}),
        "host: caller on validation": lambda: host(with_(good_host_call, context="dv", expected=True)),
        "host: caller missing from cell invocation": lambda: host(with_(good_host_call, caller=[None])),
        "host: caller without invocation": lambda: host(with_(good_host_call, args_expected=[], calls_expected=0)),
        "host: caller present during substitution": lambda: host(
            with_(table_call, caller=good_host_call["caller"] * 2)
        ),
        "host: caller missing during restore": lambda: host(with_(table_call, caller=[None, None])),
        "host: volatile data table omits settle": lambda: host(with_(table_call, recalc_always=True)),
        "host: caller missing during settle": lambda: host(
            with_(volatile_table_call, caller=[None] + table_call["caller"])
        ),
        "host: different substitution and restore arguments": lambda: host(with_(table_call, args_expected=[[1], [2]])),
        "host: non-boolean CF result": lambda: host(with_(good_host_call, context="cf", caller=[None], expected=[[7]])),
        "host: invocation has an extra argument": lambda: host(with_(good_host_call, args_expected=[[1, 2]])),
        "host: invocation has too few arguments": lambda: host(with_(good_host_call, args_expected=[[]])),
        "host: inconsistent invocation arity": lambda: host(
            with_(
                good_host_call,
                repeating_count=1,
                args_expected=[[1], [1, 2]],
                calls_expected=2,
                caller=good_host_call["caller"] * 2,
            )
        ),
        "host: unexpected function name": lambda: host(with_(good_host_call, formula="=SUM(1)")),
        "async host: unknown verb": lambda: host_async(steps=[{"unknown": {}}, *good_host_async["steps"]]),
        "async host: post without token": lambda: host_async(
            steps=[*async_setup, {"post": {k: v for k, v in async_post.items() if k != "token"}}, async_destroy]
        ),
        "async host: destroy before last step": lambda: host_async(steps=[*good_host_async["steps"], {"recalc": {}}]),
        "async host: missing calc mode": lambda: host_async(
            fixture={k: v for k, v in good_host_async["fixture"].items() if k != "calc_mode"}
        ),
        "async host: background post on binding surface": lambda: host_async(only=["c", "js"]),
        "async host: token beyond earlier invocations": lambda: host_async(
            invocations=2,
            steps=[*async_setup, {"post": with_(async_post, token=2)}, async_destroy],
        ),
        "async host: post before invocation checkpoint": lambda: host_async(
            steps=[{"post": async_post}, *async_setup, async_destroy]
        ),
        "async host: non-scalar post value": lambda: host_async(
            steps=[*async_setup, {"post": with_(async_post, value=[1, 2])}, async_destroy]
        ),
        "async host: unknown error value": lambda: host_async(
            steps=[
                *async_setup,
                {"post": async_post},
                {"read": {"cell": "D5", "expect": {"error": "#BUSY!"}}},
                async_destroy,
            ]
        ),
        "async host: background end on binding surface": lambda: host_async(
            only=["c", "js"],
            steps=[*async_setup, {"end": {"token": 1, "thread": "other", "status": "OK"}}, async_destroy],
        ),
        "async host: unknown thread": lambda: host_async(
            steps=[*async_setup, {"post": with_(async_post, thread="worker")}, async_destroy]
        ),
        "async host: malformed inline callback": lambda: host_async(callback={"inline": {"post": 42}}),
        "async host: empty callback": lambda: host_async(callback={}),
        "async host: cancels checkpoint decreases": lambda: host_async(
            steps=[*async_setup, {"expect": {"cancels": 1}}, {"expect": {"cancels": 0}}, async_destroy]
        ),
        "async host: cancels checkpoint beyond row total": lambda: host_async(
            steps=[*async_setup, {"expect": {"cancels": 2}}, async_destroy]
        ),
        "async host: unknown end status": lambda: host_async(
            steps=[*async_setup, {"end": {"token": 1, "thread": "caller", "status": "UNKNOWN"}}, async_destroy]
        ),
    }
    return [name for name, run in negatives.items() if not run()]


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--self-test", action="store_true", help="only prove the validators reject malformed rows")
    args = parser.parse_args(argv)
    leaked = self_test()
    if leaked:
        print("check_case_tables self-test: malformed rows accepted: " + "; ".join(leaked), file=sys.stderr)
        return 1
    if args.self_test:
        return 0
    problems = check_all()
    for p in problems:
        print(p, file=sys.stderr)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
