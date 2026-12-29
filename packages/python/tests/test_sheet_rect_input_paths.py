"""A SheetRect given as a range input is refused under the caller's own path, as the JS facade names it."""

from __future__ import annotations

import unittest

from formulon import (
    CellRect,
    ChartInput,
    ChartPlotType,
    FormulonError,
    InvalidArgumentError,
    PivotWorksheetSourceInput,
    SheetRect,
    StatusCode,
    Workbook,
)


def _grid(ws) -> None:
    for c, name in enumerate(("Name", "North", "South")):
        ws.set_text(0, c, name)
    for r in range(1, 4):
        ws.set_text(r, 0, f"row{r}")
        ws.set_number(r, 1, float(r))
        ws.set_number(r, 2, float(r * 2))


class SheetRectInputPathTests(unittest.TestCase):
    def test_a_chart_range_coordinate_outside_the_grid_names_the_input_member(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            with self.assertRaises(InvalidArgumentError) as caught:
                ws.add_chart(ChartInput(type=ChartPlotType.BAR, range=SheetRect(sheet=0, rect=CellRect(-1, 0, 3, 2))))
            self.assertIn("input.range.rect.first_row -1 is outside the grid", str(caught.exception))
            self.assertEqual(caught.exception.context, "input.range.rect.first_row=-1")

    def test_a_negative_chart_range_sheet_names_the_input_member(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            with self.assertRaises(FormulonError) as caught:
                ws.add_chart(ChartInput(type=ChartPlotType.BAR, range=SheetRect(sheet=-1, rect=CellRect(0, 0, 3, 2))))
            self.assertEqual(caught.exception.code, StatusCode.SHEET_INDEX_OUT_OF_RANGE)
            self.assertIn("input.range.sheet -1 is out of range", str(caught.exception))
            self.assertEqual(caught.exception.context, "input.range.sheet=-1")

    def test_a_bool_chart_range_sheet_is_a_type_error_naming_the_input_member(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            with self.assertRaises(TypeError) as caught:
                ws.add_chart(ChartInput(type=ChartPlotType.BAR, range=SheetRect(sheet=True, rect=CellRect(0, 0, 3, 2))))
            self.assertIn("input.range.sheet must be an integer", str(caught.exception))

    def test_a_negative_pivot_source_range_sheet_names_the_source_member(self) -> None:
        with Workbook.create_default() as wb:
            _grid(wb.sheet(0))
            cache = wb.add_pivot_cache()
            with self.assertRaises(FormulonError) as caught:
                cache.set_worksheet_source(
                    PivotWorksheetSourceInput(range=SheetRect(sheet=-1, rect=CellRect(0, 0, 3, 2)))
                )
            self.assertEqual(caught.exception.code, StatusCode.SHEET_INDEX_OUT_OF_RANGE)
            self.assertEqual(caught.exception.context, "source.range.sheet=-1")


if __name__ == "__main__":
    unittest.main()
