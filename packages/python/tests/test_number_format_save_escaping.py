"""A number format code entered through each setter reads back as entered until a save, and as the file stores it,
with its literals escaped as Excel writes them and a currency sign as the profile's quoted symbol, after a save
and reload. A number-format record reads that code in Excel's spelling, which drops some of its backslashes."""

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

# The symbol a save writes, quoted, for a currency sign under each locale.
CURRENCY = {
    "ja_JP": "\u00a5",
    "en_US": "$",
    "de_DE": "\u20ac",
    "fr_FR": "\u20ac",
    "zh_CN": "\u00a5",
    "ko_KR": "\u20a9",
    "th_TH": "\u0e3f",
    "ru_RU": "\u20bd",
    "zh_TW": "$",
    "it_IT": "\u20ac",
    "es_ES": "\u20ac",
    "nl_NL": "\u20ac",
    "es_MX": "$",
    "pt_BR": "R$",
}
# Each kind's code as entered and as a save stores it; a currency sign's stored symbol follows the locale.
CODES = {
    "date_comma": ("d,", "d\\,"),
    "leading_colon": (":d", "\\:d"),
    "general_percent": ("General%", "General\\%"),
    "general_text_section": ("0;0;0;General", "0;0;0"),
    "currency_sign": ("$0", None),
    "two_currency_signs": ("$$0", '"\u00a5""\u00a5"0'),
    "signed_currency": ("$0;-$0", '"\u00a5"0;\\-"\u00a5"0'),
}
# A number-format record reads the stored code in Excel's spelling, which drops the backslash before a literal such
# as `-`; a dxf reads the stored code. The kinds whose spelling differs from the stored code:
SPELLED = {"signed_currency": '"\u00a5"0;-"\u00a5"0'}
DXF_SETTERS = ("add_dxf", "set_dxf")
# Pairwise over setter x container x code x locale. A pivot is read back after an .xlsx save only: an .xlsb
# PivotTable is kept as stored on load and not listed. The currency kinds go through .xlsx only; locales past ja-JP
# and en-US carry currency_sign only, and two_currency_signs and signed_currency are read under ja-JP.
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
    ("pivot_update_field", "xlsx", "currency_sign", "de_DE"),
    ("set_dxf", "xlsx", "signed_currency", "ja_JP"),
    ("set_dxf", "xlsx", "currency_sign", "es_ES"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "ko_KR"),
    ("add_number_format", "xlsx", "currency_sign", "zh_TW"),
    ("add_dxf", "xlsx", "signed_currency", "ja_JP"),
    ("pivot_add_data_field", "xlsx", "signed_currency", "ja_JP"),
    ("update_cell_format", "xlsx", "currency_sign", "es_MX"),
    ("pivot_update_field", "xlsx", "signed_currency", "ja_JP"),
    ("pivot_update_field", "xlsx", "two_currency_signs", "ja_JP"),
    ("add_dxf", "xlsx", "currency_sign", "es_ES"),
    ("update_cell_format", "xlsx", "two_currency_signs", "ja_JP"),
    ("update_cell_format", "xlsx", "signed_currency", "ja_JP"),
    ("pivot_update_field", "xlsx", "currency_sign", "ko_KR"),
    ("add_number_format", "xlsx", "signed_currency", "ja_JP"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "fr_FR"),
    ("add_dxf", "xlsx", "currency_sign", "it_IT"),
    ("add_dxf", "xlsx", "two_currency_signs", "ja_JP"),
    ("set_dxf", "xlsx", "two_currency_signs", "ja_JP"),
    ("set_dxf", "xlsx", "currency_sign", "ja_JP"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "zh_CN"),
    ("update_cell_format", "xlsx", "currency_sign", "th_TH"),
    ("add_number_format", "xlsx", "two_currency_signs", "ja_JP"),
    ("pivot_set_data_field", "xlsx", "signed_currency", "ja_JP"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "pt_BR"),
    ("pivot_update_field", "xlsx", "currency_sign", "ru_RU"),
    ("add_dxf", "xlsx", "currency_sign", "nl_NL"),
    ("pivot_set_data_field", "xlsx", "two_currency_signs", "ja_JP"),
    ("pivot_update_field", "xlsx", "currency_sign", "zh_CN"),
    ("add_dxf", "xlsx", "currency_sign", "ru_RU"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "nl_NL"),
    ("pivot_add_data_field", "xlsx", "two_currency_signs", "ja_JP"),
    ("set_dxf", "xlsx", "currency_sign", "nl_NL"),
    ("update_cell_format", "xlsx", "currency_sign", "de_DE"),
    ("pivot_update_field", "xlsx", "currency_sign", "en_US"),
    ("add_dxf", "xlsx", "currency_sign", "fr_FR"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "es_ES"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "ru_RU"),
    ("pivot_update_field", "xlsx", "currency_sign", "zh_TW"),
    ("add_dxf", "xlsx", "currency_sign", "zh_TW"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "zh_TW"),
    ("add_dxf", "xlsx", "currency_sign", "ko_KR"),
    ("set_dxf", "xlsx", "currency_sign", "zh_TW"),
    ("add_number_format", "xlsx", "currency_sign", "it_IT"),
    ("set_dxf", "xlsx", "currency_sign", "fr_FR"),
    ("update_cell_format", "xlsx", "currency_sign", "zh_TW"),
    ("add_number_format", "xlsx", "currency_sign", "pt_BR"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "ko_KR"),
    ("pivot_update_field", "xlsx", "currency_sign", "it_IT"),
    ("update_cell_format", "xlsx", "currency_sign", "zh_CN"),
    ("set_dxf", "xlsx", "currency_sign", "it_IT"),
    ("add_dxf", "xlsx", "currency_sign", "th_TH"),
    ("update_cell_format", "xlsx", "currency_sign", "es_ES"),
    ("set_dxf", "xlsx", "currency_sign", "de_DE"),
    ("set_dxf", "xlsx", "currency_sign", "zh_CN"),
    ("update_cell_format", "xlsx", "currency_sign", "nl_NL"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "th_TH"),
    ("update_cell_format", "xlsx", "currency_sign", "fr_FR"),
    ("add_number_format", "xlsx", "currency_sign", "ru_RU"),
    ("pivot_update_field", "xlsx", "currency_sign", "pt_BR"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "th_TH"),
    ("add_dxf", "xlsx", "currency_sign", "es_MX"),
    ("add_dxf", "xlsx", "currency_sign", "zh_CN"),
    ("set_dxf", "xlsx", "currency_sign", "es_MX"),
    ("add_number_format", "xlsx", "currency_sign", "ko_KR"),
    ("set_dxf", "xlsx", "currency_sign", "ko_KR"),
    ("add_number_format", "xlsx", "currency_sign", "es_ES"),
    ("update_cell_format", "xlsx", "currency_sign", "pt_BR"),
    ("set_dxf", "xlsx", "currency_sign", "pt_BR"),
    ("add_dxf", "xlsx", "currency_sign", "pt_BR"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "fr_FR"),
    ("pivot_update_field", "xlsx", "currency_sign", "es_MX"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "it_IT"),
    ("pivot_update_field", "xlsx", "currency_sign", "es_ES"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "zh_TW"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "pt_BR"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "de_DE"),
    ("set_dxf", "xlsx", "currency_sign", "ru_RU"),
    ("set_dxf", "xlsx", "currency_sign", "th_TH"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "es_ES"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "it_IT"),
    ("pivot_update_field", "xlsx", "currency_sign", "th_TH"),
    ("update_cell_format", "xlsx", "currency_sign", "it_IT"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "ru_RU"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "es_MX"),
    ("pivot_update_field", "xlsx", "currency_sign", "fr_FR"),
    ("update_cell_format", "xlsx", "currency_sign", "ko_KR"),
    ("update_cell_format", "xlsx", "currency_sign", "ru_RU"),
    ("add_dxf", "xlsx", "currency_sign", "de_DE"),
    ("pivot_update_field", "xlsx", "currency_sign", "nl_NL"),
    ("add_number_format", "xlsx", "currency_sign", "zh_CN"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "zh_CN"),
    ("add_number_format", "xlsx", "currency_sign", "es_MX"),
    ("add_number_format", "xlsx", "currency_sign", "nl_NL"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "es_MX"),
    ("pivot_add_data_field", "xlsx", "currency_sign", "nl_NL"),
    ("pivot_set_data_field", "xlsx", "currency_sign", "de_DE"),
    ("add_number_format", "xlsx", "currency_sign", "th_TH"),
    ("add_number_format", "xlsx", "currency_sign", "de_DE"),
    ("add_number_format", "xlsx", "currency_sign", "fr_FR"),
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


def _book_of(locale: str) -> Workbook:
    """A book of the locale without a pivot."""
    wb = Workbook.create_default()
    wb.set_profile_id(f"mac-365-{locale}")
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
            entered, saved = CODES[kind]
            stored = saved if saved is not None else f'"{CURRENCY[locale]}"0'
            if name not in DXF_SETTERS:
                stored = SPELLED.get(kind, stored)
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

    def test_a_quoted_full_width_dollar_takes_the_currency_record_which_a_save_leaves_as_entered(self) -> None:
        with _book_of("ja_JP") as wb:
            num_fmt_id = wb.ooxml.add_number_format("$0")
            self.assertEqual(wb.ooxml.add_number_format('"\uff04"0'), num_fmt_id)
            wb.save(format=WorkbookFormat.XLSX)
            self.assertEqual(wb.ooxml.get_number_format(num_fmt_id), "$0")

    def test_a_dollar_sign_in_other_tokens_is_kept_as_typed(self) -> None:
        with _book_of("ja_JP") as wb:
            currency = wb.ooxml.add_number_format("$0")
            for typed in ('"US$"0', '"$ "0', '"$$"0', "_$0", "*$0", "\\$0", "[$$-409]0"):
                with self.subTest(code=typed):
                    num_fmt_id = wb.ooxml.add_number_format(typed)
                    self.assertNotEqual(num_fmt_id, currency)
                    self.assertEqual(wb.ooxml.get_number_format(num_fmt_id), typed)

    def test_the_currency_code_and_the_quoted_yen_literal_are_two_records_in_either_order(self) -> None:
        for literal_first in (True, False):
            with self.subTest(literal_first=literal_first), _book_of("ja_JP") as wb:
                ooxml = wb.ooxml
                literal = ooxml.add_number_format('"\u00a5"0') if literal_first else None
                currency = ooxml.add_number_format("$0")
                yen = literal if literal is not None else ooxml.add_number_format('"\u00a5"0')
                self.assertNotEqual(yen, currency)
                self.assertEqual(ooxml.get_number_format(yen), '"\u00a5"0')
                self.assertEqual(ooxml.get_number_format(currency), "$0")

    def test_a_currency_code_takes_the_built_in_id_whose_code_it_is(self) -> None:
        with _book_of("ja_JP") as wb:
            self.assertEqual(wb.ooxml.add_number_format("$#,##0_);($#,##0)"), 5)
            # The profile renders id 5 this way, but Excel reads id 5 as the code above.
            num_fmt_id = wb.ooxml.add_number_format("$#,##0;$\\-#,##0")
            self.assertGreaterEqual(num_fmt_id, 164)
            # The record reads in Excel's spelling, without the backslash before `-`.
            self.assertEqual(wb.ooxml.get_number_format(num_fmt_id), "$#,##0;$-#,##0")

    def test_an_unclosed_quote_holding_the_sign_is_refused(self) -> None:
        for held in (False, True):
            with self.subTest(held=held), _book_of("ja_JP") as wb:
                ooxml = wb.ooxml
                if held:
                    ooxml.add_number_format('0"\u00a5"')
                count = len(ooxml.list_number_formats())
                with self.assertRaises(formulon.InvalidArgumentError):
                    ooxml.add_number_format('0"$x')
                self.assertEqual(len(ooxml.list_number_formats()), count)

    def test_ja_entry_reads_a_full_width_yen_as_a_backslash_that_escapes_what_follows(self) -> None:
        with _book_of("ja_JP") as wb:
            num_fmt_id = wb.ooxml.add_number_format("\uffe5$0")
            self.assertEqual(wb.ooxml.get_number_format(num_fmt_id), "\\$0")
            self.assertEqual(wb.ooxml.add_number_format("\\$0"), num_fmt_id)

    def test_id_37_reads_as_a_code_whose_add_selects_id_37(self) -> None:
        for locale in ("fr_FR", "zh_CN", "ko_KR", "th_TH", "zh_TW", "nl_NL"):
            with self.subTest(locale=locale), _book_of(locale) as wb:
                code = wb.ooxml.get_number_format(37)
                assert code is not None
                self.assertEqual(code, "#,##0_);(#,##0)")
                self.assertEqual(wb.ooxml.add_number_format(code), 37)


if __name__ == "__main__":
    unittest.main()
