"""Page-setup paper size and date-time pivot item labels through the public API."""

from __future__ import annotations

import unittest

from formulon import (
    CellAddress,
    CellXfInput,
    PageOrientation,
    PivotAggregation,
    PivotAxis,
    PivotCellKind,
    PivotDataFieldInput,
    PivotInput,
    PivotWorksheetSourceInput,
    Workbook,
)


class PaperSizeTests(unittest.TestCase):
    def test_unstated_reads_letter_and_a_setter_keeps_the_locale_paper(self) -> None:
        for profile, after_setter in (("mac-365-ja_JP", 9), ("mac-365-en_US", 1)):
            with self.subTest(profile=profile), Workbook.create_for_profile(profile) as wb:
                sheet = wb.sheet(0)
                sheet.update_page_setup(orientation=PageOrientation.LANDSCAPE)
                self.assertEqual(sheet.get_page_setup().paper_size, after_setter)
                sheet.ooxml.set_page_setup_xml('<pageSetup orientation="portrait"/>')
                self.assertFalse(sheet.get_page_setup().paper_size_stated)
                self.assertEqual(sheet.get_page_setup().paper_size, 1)


class PivotDateLabelTests(unittest.TestCase):
    def test_an_item_with_a_time_reads_date_time_and_a_whole_day_short_date(self) -> None:
        with_time, whole_day = 45366.375, 45367.0
        with Workbook.create_default() as wb:
            sheet = wb.sheet(0)
            short_date = wb.ooxml.add_cell_xf(
                CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=14, apply_number_format=True)
            )
            sheet.set_text("A1", "Date")
            sheet.set_text("B1", "Amount")
            for row, date in enumerate((with_time, whole_day), start=1):
                sheet.set_number(row, 0, date)
                sheet.ooxml.set_cell_xf_index(row, 0, short_date)
                sheet.set_number(row, 1, 10.0)
            cache = wb.add_pivot_cache()
            cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:B3", sheet="Sheet1"))
            for name in ("Date", "Amount"):
                cache.add_field(name)
            cache.refresh()
            pivot = sheet.add_pivot(PivotInput(name="Pivot1", cache_id=cache.cache_id, anchor=CellAddress(0, 4)))
            pivot.set_field_axis("Date", PivotAxis.ROW)
            pivot.add_data_field(PivotDataFieldInput(field_index="Amount", aggregation=PivotAggregation.SUM))

            date_time = wb.ooxml.get_number_format(22)
            date_only = wb.ooxml.get_number_format(14)
            self.assertNotEqual(date_time, date_only)
            # Item labels are text drawn with their code; the items sort ascending, so the timed one comes first.
            codes = [
                cell.number_format
                for cell in pivot.get_layout().cells
                if cell.kind == PivotCellKind.ROW_LABEL and cell.number_format
            ]
            self.assertEqual(codes, [date_time, date_only])


if __name__ == "__main__":
    unittest.main()
