"""The JS and Python bindings word the same failure the same way, after the camelCase / snake_case mapping.

Each case fails one call per binding for one reason; the JS half (``fixtures/message_parity.mjs``) runs the
same case ids against the staged npm package (``packages/npm/dist``) under Node. The comparison maps every
camelCase identifier of the JS message to snake_case, so ``Workbook.setDefinedName definedName.name`` and
``Workbook.set_defined_name defined_name.name`` agree.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import unittest
from pathlib import Path
from typing import Any, Callable, Dict

import formulon
from formulon import (
    ArrayFormula,
    CellRect,
    DefinedNameInput,
    FormulonError,
    TableInput,
    Value,
    ValueKind,
    Workbook,
)

HERE = Path(__file__).resolve().parent
REPO_ROOT = HERE.parents[2]
NPM_PACKAGE = REPO_ROOT / "packages" / "npm"
NPM_ENTRY = (
    NPM_PACKAGE / json.loads((NPM_PACKAGE / "package.json").read_text(encoding="utf-8"))["exports"]["."]["import"]
)
JS_CASES = HERE / "fixtures" / "message_parity.mjs"

CASES: Dict[str, Callable[[Workbook, Any], Any]] = {
    "sheet past the count": lambda wb, ws: wb.sheet(5),
    "sheet name matching none": lambda wb, ws: wb.sheet("Nope"),
    "malformed defined name": lambda wb, ws: wb.set_defined_name(DefinedNameInput(name="A1", formula="1")),
    "malformed table name": lambda wb, ws: ws.add_table(
        TableInput(range="A1:B3", name="Has Space", columns=["a", "b"])
    ),
    "write into part of an array": lambda wb, ws: (
        ws.set_array_formula(ArrayFormula(range="E1:E3", formula="=A1:A3*2")),
        ws.get_value("E2"),
        ws.set_value("E2", 5),
    ),
    "setValues given a non-array": lambda wb, ws: ws.set_values(0, 0, "ab"),
    "setValues row that is not an array": lambda wb, ws: ws.set_values(0, 0, [[1], "x"]),
    "setValues rows of unequal length": lambda wb, ws: ws.set_values(0, 0, [[1, 2], [3]]),
    "setValues element that is not a cell value": lambda wb, ws: ws.set_values(0, 0, [[1, object()]]),
    "setValues non-finite number": lambda wb, ws: ws.set_values(0, 0, [[1], [float("nan")]]),
    "getValues past the cell cap": lambda wb, ws: ws.get_values(CellRect(0, 0, 1048575, 16383)),
    "getCollationClasses element that is not a Value": lambda wb, ws: formulon.get_collation_classes(
        [Value(kind=ValueKind.TEXT, text="a"), 5], formulon.CollationStrength.DYNAMIC, "win-365-en_US"
    ),
    "toNative of a non-Value": lambda wb, ws: formulon.to_native(5),
    "table insertRows last without first": lambda wb, ws: ws.add_table(
        TableInput(range="A1:B3", name="T", columns=["a", "b"])
    ).insert_rows(None, 1),
    "table insertRows first past the end": lambda wb, ws: ws.add_table(
        TableInput(range="A1:B3", name="T", columns=["a", "b"])
    ).insert_rows(3),
    "table insertColumns last below first": lambda wb, ws: ws.add_table(
        TableInput(range="A1:B3", name="T", columns=["a", "b"])
    ).insert_columns(2, 1),
    "removed drawing object": lambda wb, ws: _remove_shape(ws).get_properties(),
    "drawing id naming no object": lambda wb, ws: ws.drawing(999),
    "drawing id of another kind": lambda wb, ws: ws.chart(_add_shape(ws).object_id),
    "workbook table name naming none": lambda wb, ws: wb.table("Nope"),
    "table name naming none on a sheet": lambda wb, ws: ws.table("Nope"),
    "pivot name naming none": lambda wb, ws: ws.pivot("Nope"),
    "pivot cache id naming none": lambda wb, ws: wb.pivot_cache(99),
    "cache field naming none": lambda wb, ws: _cache_with_field(wb).list_field_shared_items("Nope"),
    "table column naming none": lambda wb, ws: ws.add_slicer(
        ws.add_table(TableInput(range="A1:B3", name="T", columns=["a", "b"])),
        "Nope",
        formulon.SlicerInput(anchor=formulon.DrawingAnchorInput(from_row=4, from_col=3, to_row=14, to_col=5)),
    ),
    "cf rule id naming none": lambda wb, ws: ws.update_cf_rule("nope", stop_if_true=True),
    "table handle of another sheet": lambda wb, ws: ws.table(
        wb.add_sheet("Other").add_table(TableInput(range="A1:B3", name="T", columns=["a", "b"]))
    ),
    "cell address naming a sheet": lambda wb, ws: ws.get_value("Sheet1!A1"),
    "cell address naming a range": lambda wb, ws: ws.get_value("A1:B2"),
    "range naming a sheet": lambda wb, ws: ws.get_values("Sheet1!A1:B2"),
    "setValues reaching past the last row": lambda wb, ws: ws.set_values(1048575, 0, [[1], [2]]),
    "geometry mode that is no member": lambda wb, ws: ws.get_column_width_pt(0, 99),
    "getDate of a text cell": lambda wb, ws: (ws.set_text(0, 0, "x"), ws.get_date(0, 0)),
    "sheet of another workbook": lambda wb, ws: _sheet_of_another_workbook(wb),
    "pivot source sheet differing from the range": lambda wb, ws: (
        wb.add_sheet("Other"),
        wb.add_pivot_cache().set_worksheet_source(
            formulon.PivotWorksheetSourceInput(range="Sheet1!A1:B3", sheet="Other")
        ),
    ),
    "table range naming a sheet": lambda wb, ws: ws.add_table(
        TableInput(range="Sheet1!A1:B3", name="T", columns=["a", "b"])
    ),
    "threaded comment cell naming a sheet": lambda wb, ws: ws.add_threaded_comment(
        formulon.ThreadedCommentInput(person_id="p", text="t", cell="Sheet1!A1")
    ),
    "threaded comment cell naming a range": lambda wb, ws: ws.add_threaded_comment(
        formulon.ThreadedCommentInput(person_id="p", text="t", cell="A1:B2")
    ),
    "host callback reentry from a method": lambda wb, ws: _reenter(wb, ws, lambda: wb.list_sheets()),
    "host callback reentry from a getter": lambda wb, ws: _reenter(wb, ws, lambda: ws.name),
    "progress callback reentry from a method": lambda wb, ws: _reenter_progress(wb, ws, lambda: wb.list_sheets()),
    "progress callback reentry from a getter": lambda wb, ws: _reenter_progress(wb, ws, lambda: ws.name),
    "removed sheet read by a getter": lambda wb, ws: _removed_sheet(wb).name,
    "removed sheet read by a method": lambda wb, ws: _removed_sheet(wb).get_value("A1"),
}


def _add_shape(ws: Any) -> Any:
    return ws.add_shape(
        formulon.ShapeInput(
            preset_geometry="rect",
            anchor=formulon.DrawingAnchorInput(
                kind=formulon.AnchorKind.ONE_CELL, from_row=2, width_emu=914400, height_emu=457200
            ),
        )
    )


def _remove_shape(ws: Any) -> Any:
    shape = _add_shape(ws)
    ws.remove_drawing(shape.object_id)
    return shape


def _cache_with_field(wb: Workbook) -> Any:
    cache = wb.add_pivot_cache()
    cache.add_field("Region")
    return cache


def _sheet_of_another_workbook(wb: Workbook) -> Any:
    with Workbook.create_default() as other:
        return wb.sheet(other.sheet(0))


def _reenter(wb: Workbook, ws: Any, reenter: Callable[[], Any]) -> None:
    """Raise the refusal ``reenter`` meets inside a host function callback."""
    caught = []

    def callback(_call: Any) -> int:
        try:
            reenter()
        except FormulonError as error:
            caught.append(error)
        return 7

    wb.add_host_function(formulon.HostFunctionInput(name="HOSTTEST"), callback)
    ws.set_formula("D5", "=HOSTTEST()")
    ws.get_value("D5")
    raise caught[0]


def _reenter_progress(wb: Workbook, ws: Any, reenter: Callable[[], Any]) -> None:
    """Raise the refusal ``reenter`` meets inside an iterative progress callback."""
    caught = []

    def callback(*_args: Any) -> bool:
        try:
            reenter()
        except FormulonError as error:
            caught.append(error)
        return False

    wb.update_iterative(enabled=True, max_iterations=100, max_change=0.0001)
    wb.set_iterative_progress(callback)
    ws.set_formula("A1", "=(A1+10)/2")
    raise caught[0]


def _removed_sheet(wb: Workbook) -> Any:
    removed = wb.add_sheet("Other")
    wb.remove_sheet(removed)
    return removed


def _snake(text: str) -> str:
    # The JS namespace object `Formulon` is the Python module `formulon`.
    text = re.sub(r"^Formulon\.", "formulon.", text)
    # Only a lower-case identifier is a camelCase member; a class or enum name keeps its spelling.
    return re.sub(
        r"\b[a-z][A-Za-z0-9]*",
        lambda word: re.sub(r"(?<=[a-z0-9])([A-Z])", lambda m: "_" + m.group(1).lower(), word.group(0)),
        text,
    )


def _code_name(error: BaseException) -> str:
    if isinstance(error, FormulonError):
        return "".join(part.capitalize() for part in error.code.name.split("_"))
    return type(error).__name__


class MessageParityTest(unittest.TestCase):
    def test_js_and_python_word_each_failure_alike(self) -> None:
        node = shutil.which("node")
        if node is None or not NPM_ENTRY.is_file():
            self.skipTest("needs node and a staged npm package (make npm-package)")
        run = subprocess.run(  # noqa: S603 -- node on the repo's own fixture
            [node, str(JS_CASES), NPM_ENTRY.as_uri()], capture_output=True, text=True, check=True
        )
        js: Dict[str, Any] = json.loads(run.stdout)
        self.assertEqual(sorted(js), sorted(CASES))
        for case, call in CASES.items():
            with self.subTest(case=case):
                self.assertIsNotNone(js[case], "the JS call did not fail")
                with Workbook.create_default() as wb:
                    with self.assertRaises(Exception) as caught:
                        call(wb, wb.sheet(0))
                error = caught.exception
                message = getattr(error, "message", None) or str(error)
                self.assertEqual((_code_name(error), message), (js[case][0], _snake(js[case][1])))


if __name__ == "__main__":
    unittest.main()
