"""A number-format code a setter takes reads as typed in the profile's locale; one a file holds reads as stored."""

from __future__ import annotations

import io
import unittest
import zipfile

import formulon
from formulon import PivotAggregation, PivotAxis, PivotDataFieldInput, Workbook, WorkbookFormat

# yyyy/mm/dd followed by an ideographic comma.
_DATE_JA_COMMA = "yyyy/mm/dd\u3001"


def _bare_comma(package: bytes) -> bytes:
    """`package` with the en-US save's escaped comma written bare in its styles part."""
    escaped, bare = "yyyy/mm/dd\\\u3001".encode(), _DATE_JA_COMMA.encode()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(package)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/styles.xml":
                assert data.count(escaped) == 1
                data = data.replace(escaped, bare)
            dst.writestr(info, data)
    return out.getvalue()


class NumberFormatEntryReadingTests(unittest.TestCase):
    def test_a_date_section_narrows_as_typed_under_ja_jp_and_en_us_narrows_neither(self) -> None:
        with Workbook.create_default() as wb:
            ooxml = wb.ooxml
            wb.set_profile_id("mac-365-ja_JP")
            self.assertEqual(ooxml.get_number_format(ooxml.add_number_format(_DATE_JA_COMMA)), "yyyy/mm/dd,")
            wb.set_profile_id("mac-365-en_US")
            self.assertEqual(ooxml.get_number_format(ooxml.add_number_format("0\uff05")), "0\uff05")
            self.assertEqual(ooxml.get_number_format(ooxml.add_number_format(_DATE_JA_COMMA)), _DATE_JA_COMMA)

    def test_a_code_a_file_holds_reads_back_as_stored_and_narrows_when_passed_back(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_profile_id("mac-365-en_US")
            wb.sheet(0).update_cell_format("A1", number_format=_DATE_JA_COMMA)
            with Workbook.load(_bare_comma(wb.save(format=WorkbookFormat.XLSX))) as back:
                back.set_profile_id("mac-365-ja_JP")
                ws = back.sheet(0)
                stored = ws.get_cell_format("A1").number_format
                self.assertEqual(stored, _DATE_JA_COMMA)
                ws.update_cell_format("A2", number_format=stored)
                self.assertEqual(ws.get_cell_format("A2").number_format, "yyyy/mm/dd,")

    def test_a_pivot_data_field_number_format_reads_as_typed_in_the_profile_locale(self) -> None:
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

            pivot.add_data_field(data_field("0\u3001"))
            self.assertEqual(pivot.list_data_fields()[0].number_format, "0,")
            pivot.set_data_field(0, data_field("0\uff05"))
            self.assertEqual(pivot.list_data_fields()[0].number_format, "0%")

    def test_format_value_draws_the_code_a_builtin_id_reads_as_the_way_a_cell_on_that_id_shows(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_profile_id("mac-365-ja_JP")
            # ja-JP reads id 14 as m/d/yy and shows it as yyyy/m/d.
            self.assertEqual(wb.ooxml.get_number_format(14), "m/d/yy")
            ws = wb.sheet(0)
            ws.set_number(0, 0, 45356.25)
            ws.update_cell_format("A1", number_format="m/d/yy")
            self.assertEqual(ws.get_cell_format("A1").number_format, "m/d/yy")
            self.assertEqual(ws.get_display_text("A1").text, "2024/3/5")
            self.assertEqual(wb.format_value(45356.25, "m/d/yy").text, "2024/3/5")


if __name__ == "__main__":
    unittest.main()
