#!/usr/bin/env python3
"""Generate the required-field case table from the d.ts, the ledger, the C header and the Python package.

Every required key of a record an op takes whole (`tools/dev/binding_drift/required_fields.py` derives which)
yields one row of ``tools/api/required_field_cases.json``: the op's JS and Python calls, the parameter position,
the key path under the parameter, the records on the way to it and the exact TypeError message. A required key is
nulled; a required key whose `null` is a value (`x: T | null`) is left out.

The binding suites build each argument from ``tools/api/required_field_baselines.json``: ``records`` holds one
valid input per record (``js``, and ``py`` where a Python case uses it, a ``{"$record": <class>}`` object), and
``calls`` the target and the other arguments of each call. A call may also name ``before``, the calls that set up
what it acts on (``{target, method, args}``; the Python ones under ``py``), ``records``, its own baseline of a
record in place of the shared one, and under ``py`` the ``kwargs`` of a keyword-only argument. A record or call a
case needs and the baselines lack, or a baseline no case uses, fails. ``tools/api/required_field_pending.json`` lists the outcomes a binding does not
produce yet, as ``{case, binding}``; its row count is ``PENDING_CEILING`` of the checker.

Modes:
  (default)  print the table
  --write    write tools/api/required_field_cases.json
  --check    exit 1 when the table is stale or missing, or the baselines do not cover it
  --release  exit 1 while tools/api/required_field_pending.json exists
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "tools" / "dev"))

from binding_drift import required_fields as rf  # noqa: E402
from binding_drift.api_conventions import load_ledger  # noqa: E402
from binding_drift.surface_files import CAPI_HEADER, WASM_DTS, _read  # noqa: E402


def build() -> List[rf.Case]:
    ledger = load_ledger()
    dts = rf.Dts(_read(WASM_DTS), ledger)
    return rf.build_cases(ledger, dts, _read(CAPI_HEADER), rf.load_python())


def _py_class(value: object) -> Optional[str]:
    return value.get("$record") if isinstance(value, dict) else None


_CALL_KEYS = {"target", "args", "py", "before", "records", "paths"}
_PY_CALL_KEYS = {"target", "call", "args", "before", "kwargs"}
_PATH_KEYS = {"before", "records", "py", "outcome"}


def path_key(case: rf.Case) -> str:
    """The key of a call's `paths` section that applies to a case: its innermost record's `at`, joined with "."."""
    return ".".join(str(segment) for segment in case.records[-1][0])


def refused_paths(baselines: dict) -> int:
    """How many `paths` sections state that their baseline call is refused."""
    return sum(
        1
        for entry in (baselines.get("calls") or {}).values()
        if isinstance(entry, dict)
        for section in (entry.get("paths") or {}).values()
        if isinstance(section, dict) and "outcome" in section
    )


def _check_outcome(where: str, outcome: object, has_py: bool) -> List[str]:
    if not isinstance(outcome, dict) or set(outcome) != ({"js", "py"} if has_py else {"js"}):
        return [f"baselines: {where} outcome is not {{js{', py' if has_py else ''}}}"]
    return [
        f"baselines: {where} outcome {binding} is not {{type, message}}"
        for binding, stated in sorted(outcome.items())
        if not isinstance(stated, dict)
        or set(stated) != {"type", "message"}
        or not all(isinstance(v, str) and v for v in stated.values())
    ]


def _check_paths(call: str, paths: object, cases: Sequence[rf.Case]) -> List[str]:
    """A `paths` section names the innermost record path of a case of its call, overrides only records those cases
    use, and gives Python the same `before` and `outcome` the JavaScript bindings get where the cases have a twin."""
    if not isinstance(paths, dict):
        return [f"baselines: call {call} paths is not an object"]
    problems: List[str] = []
    for key, section in sorted(paths.items()):
        where = f"call {call} path {key!r}"
        at_path = [c for c in cases if path_key(c) == key]
        if not key or not at_path:
            problems.append(f"baselines: {where} is the innermost record path of no case of it")
            continue
        if not isinstance(section, dict) or not section or set(section) - _PATH_KEYS:
            problems.append(f"baselines: {where} is not a non-empty object of {sorted(_PATH_KEYS)}")
            continue
        has_py = any(c.py is not None for c in at_path)
        if "before" in section:
            problems += _check_before(where, section["before"])
        py = section.get("py")
        if py is not None and (not has_py or not isinstance(py, dict) or set(py) != {"before"}):
            problems.append(f"baselines: {where} py is not {{before}} on a path with Python cases")
        elif py is not None:
            problems += _check_before(f"{where} py", py["before"])
        if has_py and ("before" in section) != (py is not None):
            problems.append(f"baselines: {where} has a before for one of JavaScript and Python only")
        if "outcome" in section:
            problems += _check_outcome(where, section["outcome"], has_py)
        used: Dict[str, Optional[str]] = {}
        for c in at_path:
            for (_at, record), py_record in zip(c.records, _py_records(c)):
                used[record] = used.get(record) or py_record
        records = section.get("records", {})
        if not isinstance(records, dict):
            problems.append(f"baselines: {where} records is not an object")
            continue
        for record, override in sorted(records.items()):
            if record not in used:
                problems.append(f"baselines: {where} overrides record {record} no case of it uses")
            elif not isinstance(override, dict) or "js" not in override or set(override) - {"js", "py"}:
                problems.append(f"baselines: {where} record {record} is not {{js, py}}")
            elif _py_class(override.get("py")) != used[record]:
                problems.append(f"baselines: {where} record {record} needs the Python baseline of its cases")
    return problems


def _py_records(case: rf.Case) -> List[Optional[str]]:
    """The Python class of each JS record of `case`, None above the records a keyword twin starts at."""
    if case.py is None:
        return [None] * len(case.records)
    py = [r["record"] for r in case.py["records"]]
    return [None] * (len(case.records) - len(py)) + py


def _check_before(where: str, before: object) -> List[str]:
    if not isinstance(before, list):
        return [f"baselines: {where} before is not a list"]
    return [
        f"baselines: {where} before[{i}] is not {{target, method, args}}"
        for i, step in enumerate(before)
        if not isinstance(step, dict) or set(step) != {"target", "method", "args"} or not isinstance(step["args"], list)
    ]


def check_baselines(cases: Sequence[rf.Case], baselines: dict) -> List[str]:
    """Every record and call a case needs has a baseline, and every baseline is needed."""
    problems: List[str] = []
    records: Dict[str, dict] = baselines.get("records") or {}
    calls: Dict[str, dict] = baselines.get("calls") or {}
    unknown = set(baselines) - {"note", "records", "calls"}
    if unknown:
        problems.append(f"baselines: unknown top-level keys {sorted(unknown)}")
    need_js: Dict[str, str] = {}
    need_py: Dict[str, str] = {}
    py_seen: Set[str] = set()
    need_calls: Dict[str, str] = {}
    need_py_calls: Dict[str, str] = {}
    call_records: Dict[str, Dict[str, Optional[str]]] = {}
    for case in cases:
        need_calls.setdefault(case.call, case.id)
        used = call_records.setdefault(case.call, {})
        for _at, record in case.records:
            need_js.setdefault(record, case.id)
            used.setdefault(record, None)
        if case.py is not None:
            for (_at, record), py_record in zip(case.records, _py_records(case)):
                if py_record is not None:
                    used[record] = py_record
        if case.py is not None:
            need_py_calls.setdefault(case.py["call"], case.id)
            call_entry = calls.get(case.call) or {}
            section = (call_entry.get("paths") or {}).get(path_key(case)) or {}
            overridden = {**(call_entry.get("records") or {}), **(section.get("records") or {})}
            for (_at, record), py_record in zip(case.records, _py_records(case)):
                if py_record is None:
                    continue
                py_seen.add(record)
                # A call's or path's own baseline of a record carries its own Python class; the shared one need not
                # match it.
                if record in overridden:
                    continue
                if need_py.setdefault(record, py_record) != py_record:
                    problems.append(f"baselines: {record} is Python {need_py[record]} and {py_record}")
    for record, case_id in sorted(need_js.items()):
        entry = records.get(record)
        if not isinstance(entry, dict) or "js" not in entry:
            problems.append(f"baselines: no JS baseline for record {record} (case {case_id})")
    for record, py_class in sorted(need_py.items()):
        entry = records.get(record) or {}
        if _py_class(entry.get("py")) != py_class:
            problems.append(f"baselines: record {record} needs a Python baseline {{'$record': '{py_class}'}}")
    for record, entry in sorted(records.items()):
        if record not in need_js:
            problems.append(f"baselines: unknown record {record}")
        elif set(entry) - {"js", "py"}:
            problems.append(f"baselines: record {record} has unknown keys {sorted(set(entry) - {'js', 'py'})}")
        elif "py" in entry and record not in py_seen:
            problems.append(f"baselines: record {record} has a Python baseline no case uses")
    for call, case_id in sorted(need_calls.items()):
        entry = calls.get(call)
        if not isinstance(entry, dict) or "target" not in entry or "args" not in entry:
            problems.append(f"baselines: no call baseline for {call} (case {case_id})")
    for call, entry in sorted(calls.items()):
        if call not in need_calls:
            problems.append(f"baselines: unknown call {call}")
            continue
        if set(entry) - _CALL_KEYS:
            problems.append(f"baselines: call {call} has unknown keys {sorted(set(entry) - _CALL_KEYS)}")
        if "before" in entry:
            problems += _check_before(f"call {call}", entry["before"])
        if "paths" in entry:
            problems += _check_paths(call, entry["paths"], [c for c in cases if c.call == call])
        for record, override in sorted((entry.get("records") or {}).items()):
            used = call_records[call]
            if record not in used:
                problems.append(f"baselines: call {call} overrides record {record} no case of it uses")
            elif not isinstance(override, dict) or "js" not in override or set(override) - {"js", "py"}:
                problems.append(f"baselines: call {call} record {record} is not {{js, py}}")
            elif _py_class(override.get("py")) != used[record]:
                problems.append(f"baselines: call {call} record {record} needs the Python baseline of its cases")
        py = entry.get("py")
        if isinstance(py, dict):
            if set(py) - _PY_CALL_KEYS:
                problems.append(f"baselines: call {call} py has unknown keys {sorted(set(py) - _PY_CALL_KEYS)}")
            if "before" in py:
                problems += _check_before(f"call {call} py", py["before"])
            if not isinstance(py.get("kwargs", {}), dict):
                problems.append(f"baselines: call {call} py kwargs is not an object")
    py_calls = {
        e["py"]["call"]: e["py"] for e in calls.values() if isinstance(e, dict) and isinstance(e.get("py"), dict)
    }
    for call, case_id in sorted(need_py_calls.items()):
        entry = py_calls.get(call)
        if entry is None or "target" not in entry or "args" not in entry:
            problems.append(f"baselines: no Python call baseline for {call} (case {case_id})")
    for call in sorted(set(py_calls) - set(need_py_calls)):
        problems.append(f"baselines: unknown Python call {call}")
    return problems


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--output", type=Path, default=rf.CASES)
    parser.add_argument("--baselines", type=Path, default=rf.BASELINES)
    parser.add_argument("--pending", type=Path, default=rf.PENDING)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--write", action="store_true", help="write the case table")
    mode.add_argument("--check", action="store_true", help="fail when the case table is stale")
    mode.add_argument("--release", action="store_true", help="fail while the pending file exists")
    args = parser.parse_args(argv)
    if args.release:
        if args.pending.exists():
            print(f"gen_required_field_cases: {args.pending.name} exists; a release ships no pending required field")
            return 1
        print(f"gen_required_field_cases: no {args.pending.name}")
        return 0
    cases = build()
    text = rf.render_cases(cases)
    if args.write:
        args.output.write_text(text, encoding="utf-8")
        return 0
    if args.check:
        rc = 0
        current = args.output.read_text(encoding="utf-8") if args.output.is_file() else None
        if current != text:
            print(f"gen_required_field_cases: {args.output.name} differs; run with --write")
            rc = 1
        else:
            print(f"gen_required_field_cases: {args.output.name} matches")
        baselines = json.loads(args.baselines.read_text(encoding="utf-8")) if args.baselines.is_file() else {}
        for problem in check_baselines(cases, baselines):
            print(f"gen_required_field_cases: {problem}")
            rc = 1
        print(f"gen_required_field_cases: {refused_paths(baselines)} baseline paths are expected to be refused")
        return rc
    sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
