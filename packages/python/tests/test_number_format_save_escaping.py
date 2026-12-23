"""A number format code entered through each setter reads back as entered until a save, and as the file stores it,
with its literals escaped as Excel writes them, after a save and reload."""

from __future__ import annotations

import unittest
from typing import Callable, Optional

import formulon
from formulon import (
    CfExpressionRuleInput,
    DxfInput,
    PivotAggregation,
    PivotAxis,
    PivotDataFieldInput,
    Workbook,
    WorkbookFormat,
)

# Each kind's code as entered and as a save stores it.
CODES = {
    "date_comma": ("d,", "d\\,"),
    "leading_colon": (":d", "\\:d"),
    "general_percent": ("General%", "General\\%"),
    "general_text_section": ("0;0;0;General", "0;0;0"),
}
# Pairwise over setter x container x code x locale. A pivot is read back after an .xlsx save only: an .xlsb
# PivotTable is kept as stored on load and not listed.
ROWS = (
    ("set_dxf", "xlsb", "date_comma", "en_US"),
    ("update_cell_format", "xlsb", "general_text_section", "ja_JP"),
    ("pivot_update_field", "xlsx", "date_comma", "ja_JP"),
    ("set_dxf", "xlsx", "leading_colon", "en_US"),
    ("pivot_add_data_field", "xlsx", "general_percent", "en_US"),
    ("update_cell_format", "xlsx", "date_comma", "en_US"),
    ("add_dxf", "xlsb", "general_percent", "ja_JP"),
    ("pivot_set_data_field", "xlsx", "date_comma", "ja_JP"),
    ("add_dxf", "xlsx", "general_text_section", "en_US"),
    ("add_number_format", "xlsb", "date_comma", "ja_JP"),
    ("pivot_set_data_field", "xlsx", "general_percent", "en_US"),
    ("add_dxf", "xlsb", "leading_colon", "ja_JP"),
    ("set_dxf", "xlsx", "general_text_section", "ja_JP"),
    ("pivot_set_data_field", "xlsx", "general_text_section", "ja_JP"),
    ("update_cell_format", "xlsx", "general_percent", "ja_JP"),
    ("pivot_add_data_field", "xlsx", "general_text_section", "ja_JP"),
    ("pivot_set_data_field", "xlsx", "leading_colon", "en_US"),
    ("add_number_format", "xlsx", "general_text_section", "en_US"),
    ("pivot_add_data_field", "xlsx", "date_comma", "en_US"),
    ("pivot_update_field", "xlsx", "leading_colon", "en_US"),
    ("add_dxf", "xlsb", "date_comma", "ja_JP"),
    ("pivot_update_field", "xlsx", "general_percent", "ja_JP"),
    ("set_dxf", "xlsb", "general_percent", "ja_JP"),
    ("update_cell_format", "xlsb", "leading_colon", "en_US"),
    ("add_number_format", "xlsx", "general_percent", "ja_JP"),
    ("add_number_format", "xlsb", "leading_colon", "en_US"),
    ("pivot_update_field", "xlsx", "general_text_section", "en_US"),
    ("pivot_add_data_field", "xlsx", "leading_colon", "ja_JP"),
)

Reader = Callable[[Workbook], Optional[str]]


def _data_field(name: str, code: Optional[str]) -> PivotDataFieldInput:
    return PivotDataFieldInput(name=name, field_index=1, aggregation=PivotAggregation.SUM, number_format=code)


def _book_with_pivot(locale: str) -> Workbook:
    """A book of the locale with a pivot over A1:B2 whose data field is Sum of Amount."""
    wb = Workbook.create_default()
    wb.set_profile_id(f"mac-365-{locale}")
    ws = wb.sheet(0)
    ws.set_text(0, 0, "Region")
    ws.set_text(0, 1, "Amount")
    ws.set_text(1, 0, "East")
    ws.set_number(1, 1, 10)
    ws.set_number(9, 0, 45356.25)
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(range="A1:B2", sheet="Sheet1"))
    cache.add_field("Region")
    cache.add_field("Amount")
    record = cache.add_record()
    cache.set_record_value(record, 0, "East")
    cache.set_record_value(record, 1, 10)
    pivot = ws.add_pivot(formulon.PivotInput(name="P1", cache_id=cache.cache_id, anchor=formulon.CellAddress(0, 4)))
    pivot.set_field_axis("Region", PivotAxis.ROW)
    pivot.set_field_axis("Amount", PivotAxis.VALUE)
    pivot.add_data_field(_data_field("Sum of Amount", None))
    return wb


def _rule_dxf(b: Workbook) -> Optional[str]:
    index = b.sheet(0).list_cf_rules()[0].dxf_index
    assert index is not None
    return b.ooxml.get_dxf(index).number_format


def _apply(wb: Workbook, name: str, code: str) -> Reader:
    """Apply `code` through the setter and return a reader of the code the same record holds in a book."""
    ooxml = wb.ooxml
    ws = wb.sheet(0)
    pivot = ws.pivot(0)

    def rule(dxf_index: int) -> None:
        ws.add_cf_rule(CfExpressionRuleInput(ranges="D1:D10", formula1="TRUE", dxf_index=dxf_index))

    if name == "add_number_format":
        num_fmt_id = ooxml.add_number_format(code)
        # A cell uses the record, which keeps its id through the save.
        ws.update_cell_format("A10", number_format=code)
        return lambda b: b.ooxml.get_number_format(num_fmt_id)
    if name == "add_dxf":
        rule(ooxml.add_dxf(DxfInput(number_format=code)))
        return _rule_dxf
    if name == "set_dxf":
        index = ooxml.add_dxf(DxfInput(number_format="0.00"))
        rule(index)
        ooxml.set_dxf(index, DxfInput(number_format=code))
        return _rule_dxf
    if name == "update_cell_format":
        ws.update_cell_format("A10", number_format=code)
        return lambda b: b.sheet(0).get_cell_format("A10").number_format
    if name == "pivot_update_field":
        pivot.update_field(1, number_format=code)
        return lambda b: b.sheet(0).pivot(0).list_fields()[1].number_format
    if name == "pivot_add_data_field":
        pivot.add_data_field(_data_field("Formatted", code))
        return lambda b: b.sheet(0).pivot(0).list_data_fields()[-1].number_format
    assert name == "pivot_set_data_field"
    pivot.set_data_field(0, _data_field("Sum of Amount", code))
    return lambda b: b.sheet(0).pivot(0).list_data_fields()[0].number_format


class NumberFormatSaveEscapingTests(unittest.TestCase):
    def test_a_code_reads_as_entered_then_as_stored_after_a_round_trip(self) -> None:
        for name, container, kind, locale in ROWS:
            entered, stored = CODES[kind]
            fmt = WorkbookFormat.XLSB if container == "xlsb" else WorkbookFormat.XLSX
            with self.subTest(setter=name, container=container, code=kind, locale=locale):
                with _book_with_pivot(locale) as wb:
                    read = _apply(wb, name, entered)
                    self.assertEqual(read(wb), entered)
                    with Workbook.load(wb.save(format=fmt)) as back:
                        self.assertEqual(read(back), stored)

    def test_add_number_format_returns_the_record_of_a_held_code_that_saves_alike(self) -> None:
        for held, alike in (("d\\,", "d,"), ("d,", "d\\,")):
            with self.subTest(held=held), Workbook.create_default() as wb:
                num_fmt_id = wb.ooxml.add_number_format(held)
                self.assertEqual(wb.ooxml.add_number_format(alike), num_fmt_id)
                self.assertEqual(wb.ooxml.get_number_format(num_fmt_id), held)


if __name__ == "__main__":
    unittest.main()
