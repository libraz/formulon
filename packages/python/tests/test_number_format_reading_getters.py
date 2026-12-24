"""The getters that return a number-format code read a built-in id as Excel's NumberFormat reads it, and a locale's
rendering of that id as entered: differential formats, a cell's effective style and pivot value cells."""

from __future__ import annotations

import unittest
from typing import List, Optional

import formulon
from formulon import DxfInput, PivotAggregation, PivotAxis, PivotCellKind, PivotDataFieldInput, Workbook

# ja-JP reads id 14 as m/d/yy and id 27 as the Japanese-era date below; it renders id 27 in another order.
_READ_14 = "m/d/yy"
_READ_27 = "[$-411]m.d.ge"
_RENDERED_27 = "[$-411]ge\\.m\\.d"


class NumberFormatReadingGetterTests(unittest.TestCase):
    def test_a_differential_format_reads_a_builtin_code_as_excel_reads_its_id_and_a_rendering_as_entered(
        self,
    ) -> None:
        with Workbook.create_default() as wb:
            wb.set_profile_id("mac-365-ja_JP")
            ooxml = wb.ooxml
            for code in (_READ_14, _READ_27, _RENDERED_27):
                with self.subTest(code=code):
                    self.assertEqual(ooxml.get_dxf(ooxml.add_dxf(DxfInput(number_format=code))).number_format, code)

    def test_a_cells_effective_style_reads_a_builtin_code_as_excel_reads_its_id_and_a_rendering_as_entered(
        self,
    ) -> None:
        with Workbook.create_default() as wb:
            wb.set_profile_id("mac-365-ja_JP")
            ws = wb.sheet(0)
            for cell, code in (("A1", _READ_14), ("A2", _READ_27), ("A3", _RENDERED_27)):
                ws.update_cell_format(cell, number_format=code)
            for cell, code in (("A1", _READ_14), ("A2", _READ_27), ("A3", _RENDERED_27)):
                with self.subTest(cell=cell):
                    self.assertEqual(ws.ooxml.get_effective_style(cell).number_format, code)

    def test_a_pivot_value_cell_reads_its_data_fields_builtin_code_as_excel_reads_the_id(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_profile_id("mac-365-ja_JP")
            ws = wb.sheet(0)
            ws.set_text(0, 0, "Region")
            ws.set_text(0, 1, "Amount")
            ws.set_text(1, 0, "East")
            ws.set_number(1, 1, 10)
            cache = wb.add_pivot_cache()
            cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(range="A1:B2", sheet="Sheet1"))
            cache.add_field("Region")
            cache.add_field("Amount")
            record = cache.add_record()
            cache.set_record_value(record, 0, "East")
            cache.set_record_value(record, 1, 10)
            pivot = ws.add_pivot(
                formulon.PivotInput(name="P1", cache_id=cache.cache_id, anchor=formulon.CellAddress(0, 4))
            )
            pivot.set_field_axis("Region", PivotAxis.ROW)
            pivot.set_field_axis("Amount", PivotAxis.VALUE)

            def data_field(code: str) -> PivotDataFieldInput:
                return PivotDataFieldInput(
                    name="Sum of Amount", field_index=1, aggregation=PivotAggregation.SUM, number_format=code
                )

            def data_codes() -> List[Optional[str]]:
                return [cell.number_format for cell in pivot.get_layout().cells if cell.kind == PivotCellKind.DATA]

            pivot.add_data_field(data_field(_READ_27))
            self.assertEqual(data_codes(), [_READ_27])
            pivot.set_data_field(0, data_field(_RENDERED_27))
            self.assertEqual(data_codes(), [_RENDERED_27])


if __name__ == "__main__":
    unittest.main()
