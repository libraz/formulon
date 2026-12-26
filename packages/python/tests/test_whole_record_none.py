"""``None`` on a ``*_stated`` key is ignored; ``None`` on an optional field of a whole record reads as its default.

``None`` on a required field of a whole record is ``<call> <path> is required``.
"""

from __future__ import annotations

import unittest
from pathlib import Path

import _chart_input

from formulon import (
    ChartLegend,
    ChartLegendPosition,
    ChartsheetProtection,
    ChartsheetProtectionInput,
    SheetProtection,
    SheetProtectionInput,
    Workbook,
)


class StatedNoneTests(unittest.TestCase):
    def test_none_on_a_stated_key_is_ignored(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.update_page_setup(paper_size=9, paper_size_stated=None, scale_pct_stated=None)
            self.assertEqual(ws.get_page_setup().paper_size, 9)
            ws.update_page_margins(left_in=0.5, left_in_stated=None)
            self.assertEqual(ws.get_page_margins().left_in, 0.5)
            ws.update_print_options(grid_lines=True, grid_lines_stated=None)
            self.assertTrue(ws.get_print_options().grid_lines)
            ws.update_header_footer(scale_with_doc=False, scale_with_doc_stated=None)
            self.assertFalse(ws.get_header_footer().scale_with_doc)

    def test_a_stated_key_alone_as_none_changes_nothing(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            before = (ws.get_page_setup(), ws.get_page_margins(), ws.get_print_options(), ws.get_header_footer())
            ws.update_page_setup(fit_to_page_stated=None)
            ws.update_page_margins(top_in_stated=None)
            ws.update_print_options(headings_stated=None)
            ws.update_header_footer(different_first_stated=None)
            after = (ws.get_page_setup(), ws.get_page_margins(), ws.get_print_options(), ws.get_header_footer())
            self.assertEqual(before, after)

    def test_a_stated_key_that_is_not_a_bool_is_still_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError):
                wb.sheet(0).update_page_setup(paper_size_stated=1)

    def test_none_on_a_value_key_is_still_refused(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError):
                wb.sheet(0).update_page_setup(paper_size=None)


class WholeRecordNoneTests(unittest.TestCase):
    def test_sheet_protection_none_fields_read_as_their_defaults(self) -> None:
        for record in (
            SheetProtection(spin_count=None, allow_sort=None, allow_select_locked_cells=None),  # type: ignore[arg-type]
            SheetProtectionInput(spin_count=None, allow_sort=None, allow_select_locked_cells=None),  # type: ignore[arg-type]
        ):
            with self.subTest(record=type(record).__name__), Workbook.create_default() as wb:
                ws = wb.sheet(0)
                ws.set_sheet_protection(record)
                read = ws.get_sheet_protection()
                self.assertIsNotNone(read)
                self.assertEqual(read.spin_count, 0)
                self.assertFalse(read.allow_sort)
                self.assertTrue(read.allow_select_locked_cells)

    def test_sheet_protection_still_refuses_a_wrong_type(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError):
                wb.sheet(0).set_sheet_protection(SheetProtectionInput(allow_sort=1))  # type: ignore[arg-type]

    def test_chartsheet_protection_none_fields_read_as_their_defaults(self) -> None:
        fixture = Path(__file__).resolve().parents[3] / "tests/fixtures/excel/chartsheet_twins/cs_protect_hash.xlsx"
        with Workbook.load(fixture.read_bytes()) as wb:
            chartsheet = wb.sheet(1)
            chartsheet.set_chartsheet_protection(
                ChartsheetProtectionInput(spin_count=None, allow_edit_content=None, allow_edit_objects=None)  # type: ignore[arg-type]
            )
            self.assertEqual(
                chartsheet.get_chartsheet_protection(),
                ChartsheetProtection(spin_count=0, allow_edit_content=False, allow_edit_objects=False),
            )

    def test_legend_none_hidden_entries_reads_as_none_hidden(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for row in range(3):
                ws.set_number(row, 0, float(row))
            chart = _chart_input.add_chart(ws, _chart_input.COLUMN, "A1:A3")
            chart.set_legend(ChartLegend(ChartLegendPosition.BOTTOM, True, [0]))
            chart.set_legend(ChartLegend(ChartLegendPosition.BOTTOM, True, None))  # type: ignore[arg-type]
            legend = chart.get_properties().legend
            self.assertEqual(legend, ChartLegend(ChartLegendPosition.BOTTOM, True, []))

    def test_legend_refuses_none_position_or_overlay(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for row in range(3):
                ws.set_number(row, 0, float(row))
            chart = _chart_input.add_chart(ws, _chart_input.COLUMN, "A1:A3")
            chart.set_legend(ChartLegend(ChartLegendPosition.BOTTOM, True, [0]))
            before = chart.get_properties().legend
            for legend, key in (
                (ChartLegend(None, False), "position"),  # type: ignore[arg-type]
                (ChartLegend(ChartLegendPosition.RIGHT, None), "overlay"),  # type: ignore[arg-type]
            ):
                with self.assertRaises(TypeError) as caught:
                    chart.set_legend(legend)
                self.assertEqual(str(caught.exception), f"Chart.set_legend legend.{key} is required")
            self.assertEqual(chart.get_properties().legend, before)

    def test_legend_still_refuses_a_wrong_type(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_number(0, 0, 1.0)
            chart = _chart_input.add_chart(ws, _chart_input.COLUMN, "A1:A1")
            with self.assertRaises(TypeError):
                chart.set_legend(ChartLegend(ChartLegendPosition.RIGHT, 1, []))  # type: ignore[arg-type]


if __name__ == "__main__":
    unittest.main()
