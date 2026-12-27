"""``None`` on a required field of a whole input record is a ``TypeError`` ``<Class>.<method> <path> is required``.

Each row of ``tools/api/required_field_cases.json`` with a ``py`` twin calls ``py.call`` with the argument built
from ``tools/api/required_field_baselines.json``: the baseline of each record of ``py.records`` installed at its
``at``, then ``py.keys`` set to ``None``. Each baseline call succeeds, or is refused as its path's ``outcome`` states.
A ``py`` row of ``tools/api/required_field_pending.json`` expects the
refusal not to happen yet, and fails once it does.
"""

from __future__ import annotations

import base64
import copy
import datetime
import json
import unittest
from pathlib import Path
from typing import Any, Dict, List, Optional

import formulon
from formulon import (
    ChartInput,
    ChartPlotType,
    DrawingAnchorInput,
    DxfInput,
    Font,
    PersonInput,
    PivotAxis,
    PivotDataFieldInput,
    PivotInput,
    ShapeInput,
    TableInput,
    ThreadedCommentInput,
    Workbook,
)

_API = Path(__file__).resolve().parents[3] / "tools" / "api"
_CASES = json.loads((_API / "required_field_cases.json").read_text(encoding="utf-8"))["cases"]
_BASELINES = json.loads((_API / "required_field_baselines.json").read_text(encoding="utf-8"))
_PENDING_PATH = _API / "required_field_pending.json"
_PENDING = (
    {(r["case"], r["binding"]) for r in json.loads(_PENDING_PATH.read_text(encoding="utf-8"))["pending"]}
    if _PENDING_PATH.exists()
    else set()
)
_PY_CALLS = {e["py"]["call"]: e["py"] for e in _BASELINES["calls"].values() if "py" in e}
_CALL_RECORDS = {e["py"]["call"]: e.get("records", {}) for e in _BASELINES["calls"].values() if "py" in e}
_CALL_PATHS = {e["py"]["call"]: e.get("paths", {}) for e in _BASELINES["calls"].values() if "py" in e}


def _section(case: dict) -> dict:
    """The ``paths`` section of the case's call for the path of its innermost record, or an empty one."""
    path = ".".join(str(segment) for segment in case["records"][-1]["at"])
    return _CALL_PATHS[case["py"]["call"]].get(path, {})


def _fixture(wb: Workbook) -> Dict[str, Any]:
    """The objects and values a call's ``target`` and a ``$target`` name, on a workbook holding one of each."""
    ws = wb.sheet(0)
    ws.set_text(0, 0, "Product")
    ws.set_number(1, 1, 5)
    ws.set_text(0, 12, "Name")
    ws.set_text(0, 13, "Qty")
    table = ws.add_table(TableInput(range="M1:N2", name="Tbl"))
    cache = wb.add_pivot_cache()
    for name in ("Region", "Amount", "Date"):
        cache.add_field(name)
    for region, amount, date in (("East", 10, datetime.date(2024, 1, 1)), ("West", 30, datetime.date(2024, 2, 1))):
        record = cache.add_record()
        cache.set_record_value(record, 0, region)
        cache.set_record_value(record, 1, amount)
        cache.set_record_value(record, 2, date)
    pivot = ws.add_pivot(PivotInput(name="P", cache_id=cache.cache_id, anchor="E1"))
    pivot.set_field_axis("Region", PivotAxis.ROW)
    pivot.set_field_axis("Amount", PivotAxis.VALUE)
    pivot.add_data_field(PivotDataFieldInput(field_index=1, name="Sum of Amount"))
    person_id = wb.add_person(PersonInput(display_name="Bob"))
    return {
        "workbook": wb,
        "sheet": ws,
        "workbook.ooxml": wb.ooxml,
        "sheet.ooxml": ws.ooxml,
        "table": table,
        "chart": ws.add_chart(ChartInput(type=ChartPlotType.BAR, range="Sheet1!$A$1:$B$2")),
        "pivot": pivot,
        "pivotCache": cache,
        "cacheId": cache.cache_id,
        "personId": person_id,
        "threadedCommentId": ws.add_threaded_comment(ThreadedCommentInput(cell="Z9", person_id=person_id, text="hi")),
        "shape": ws.add_shape(
            ShapeInput(preset_geometry="rect", anchor=DrawingAnchorInput(from_row=1, from_col=1, to_row=5, to_col=4))
        ),
        "dxfIndex": wb.ooxml.add_dxf(DxfInput(font=Font(bold=True))),
    }


def _revive(value: Any, fx: Dict[str, Any]) -> Any:
    """Builds the ``$record``, ``$enum``, ``$bytes``, ``$map``, ``$fn`` and ``$target`` forms of the tables."""
    if isinstance(value, list):
        return [_revive(v, fx) for v in value]
    if not isinstance(value, dict):
        return value
    if "$enum" in value:
        enum, member = value["$enum"].split(".")
        return getattr(getattr(formulon, enum), member)
    if "$bytes" in value:
        return base64.b64decode(value["$bytes"])
    if "$map" in value:
        return {k: v for k, v in _revive(value["$map"], fx)}
    if "$fn" in value:
        result = value["$fn"]
        return lambda *_args: result
    if "$target" in value:
        return fx[value["$target"]]
    fields = {k: _revive(v, fx) for k, v in value.items() if k != "$record"}
    if "$record" in value:
        return getattr(formulon, value["$record"])(**fields)
    return fields


def _install(root: Any, at: List[Any], value: Any) -> Any:
    if not at:
        return value
    top = root if root is not None else ([] if isinstance(at[0], int) else {})
    node = top
    for i, key in enumerate(at[:-1]):
        child = (
            node[key]
            if isinstance(node, list) and key < len(node)
            else (node.get(key) if isinstance(node, dict) else None)
        )
        if not isinstance(child, (dict, list)):
            child = [] if isinstance(at[i + 1], int) else {}
            _put(node, key, child)
        node = child
    _put(node, at[-1], value)
    return top


def _put(node: Any, key: Any, value: Any) -> None:
    if isinstance(node, list):
        while len(node) <= key:
            node.append(None)
    node[key] = value


def _argument(case: dict, null: bool) -> Any:
    """Each record's Python baseline (the path's own, else the call's, where one names it) installed at its ``at``,
    then ``py.keys`` set to ``None``."""
    twin = case["py"]
    overrides = {**_CALL_RECORDS[twin["call"]], **_section(case).get("records", {})}
    arg = None
    # A keyword twin's records start below the JS patch the keyword's key belongs to.
    for js, py in zip(case["records"][len(case["records"]) - len(twin["records"]) :], twin["records"]):
        baseline = overrides.get(js["record"]) or _BASELINES["records"][js["record"]]
        arg = _install(arg, py["at"], copy.deepcopy(baseline["py"]))
    if null:
        node = arg
        for key in twin["keys"][:-1]:
            node = node[key]
        node[twin["keys"][-1]] = None
    return arg


def _attempt(case: dict, null: bool) -> Optional[BaseException]:
    twin = case["py"]
    call = _PY_CALLS[twin["call"]]
    with Workbook.create_default() as wb:
        fx = _fixture(wb)
        for step in call.get("before", []) + _section(case).get("py", {}).get("before", []):
            getattr(fx[step["target"]], step["method"])(*_revive(step["args"], fx))
        args = copy.deepcopy(call["args"])
        kwargs = _revive(call.get("kwargs", {}), fx)
        if "keyword" in twin:
            kwargs[twin["keyword"]] = _revive(_argument(case, null), fx)
        else:
            args[twin["position"]] = _argument(case, null)
        method = getattr(fx[call["target"]], twin["call"].split(".", 1)[1])
        try:
            method(*_revive(args, fx), **kwargs)
        except Exception as exc:  # noqa: BLE001 - the case compares the type and the message
            return exc
    return None


def _outcome_mismatch(stated: Optional[dict], error: Optional[BaseException]) -> Optional[str]:
    """What differs between ``error`` and the outcome ``stated`` (no error when none is stated), or ``None``."""
    if stated is None:
        return None if error is None else f"expected no error, got {error!r}"
    if error is not None and type(error).__name__ == stated["type"] and str(error) == stated["message"]:
        return None
    return f'expected {stated["type"]} "{stated["message"]}", got {error!r}'


class RequiredFieldTests(unittest.TestCase):
    def test_the_outcome_check_tells_a_stated_refusal_from_any_other_outcome(self) -> None:
        stated = {"type": "ValueError", "message": "refused"}
        self.assertIsNone(_outcome_mismatch(stated, ValueError("refused")))
        self.assertIsNotNone(_outcome_mismatch(stated, ValueError("other")))
        self.assertIsNotNone(_outcome_mismatch(stated, TypeError("refused")))
        self.assertIsNotNone(_outcome_mismatch(stated, None))
        self.assertIsNone(_outcome_mismatch(None, None))
        self.assertIsNotNone(_outcome_mismatch(None, TypeError("refused")))

    def test_each_baseline_has_its_stated_outcome(self) -> None:
        seen = set()
        for case in _CASES:
            twin = case["py"]
            if twin is None:
                continue
            key = (twin["call"], json.dumps(twin["records"]))
            if key in seen:
                continue
            seen.add(key)
            with self.subTest(call=twin["call"], records=twin["records"]):
                mismatch = _outcome_mismatch(_section(case).get("outcome", {}).get("py"), _attempt(case, null=False))
                self.assertIsNone(mismatch, mismatch)

    def test_none_on_a_required_field_is_required(self) -> None:
        twins = [c for c in _CASES if c["py"] is not None]
        self.assertTrue(twins, "the table holds no Python case")
        for case in twins:
            twin = case["py"]
            with self.subTest(case=case["id"]):
                error = _attempt(case, null=True)
                refused = isinstance(error, TypeError) and str(error) == twin["message"]
                if (case["id"], "py") in _PENDING:
                    self.assertFalse(refused, f"{case['id']} is refused; remove it from required_field_pending.json")
                else:
                    self.assertTrue(refused, f'expected TypeError "{twin["message"]}", got {error!r}')


if __name__ == "__main__":
    unittest.main()
