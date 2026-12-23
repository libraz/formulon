"""A new number format code Excel refuses when it is typed into a cell, through every setter that registers a code."""

from __future__ import annotations

import io
import re
import unittest
import zipfile
from typing import Callable, Optional, Tuple

import formulon
from formulon import DxfInput, PivotAggregation, PivotAxis, PivotDataFieldInput, Workbook, WorkbookFormat

# Each kind's code and the locales whose entry takes it, as Mac Excel 365 reads a code set through
# Range.NumberFormat. Every kind is used under ja-JP and en-US except r_letterform; lower_exponent and the
# full_width_letter, accented_letter and letterlike_letter glyphs also under zh-TW and zh-CN, r_letterform under
# ja-JP, zh-TW and zh-CN. The quote-glyph kinds from curly_quote_pair to quote_then_full_width are used under every
# locale here except curly_quote_pair under zh-TW and low_quote_pair under zh-TW, zh-CN and ko-KR; ko-KR and de-DE
# carry only those. Kinds whose entry reads their quotes as `"` are used on a fresh book only.
CODES = {
    "mixed_date": "0d",
    "lower_exponent": "0e+0",
    "upper_r": "0R",
    "literal": '0"x"',
    "full_width_letter": "0\uff24",
    "accented_letter": "0\u00e8",
    "letterlike_letter": "0\u210b",
    "lone_curly_quote": "0\u201c",
    "thai_date_letter": "0\u0e1b",
    "yen_sign": "0\uffe5",
    "quote_pair": "0\u201ca\u201d",
    "r_letterform": "0\u0154",
    "corner_quote_pair": "0\u301da\u301d",
    "curly_quote_pair": "0\u201da\u201d",
    "low_quote_pair": "0\u201ea\u201e",
    "full_width_quote_pair": "0\uff02a\uff02",
    "quote_then_curly": '0"a\u201d',
    "curly_then_quote": '0\u201da"',
    "full_width_then_quote": '0\uff02a"',
    "quote_then_full_width": '0"a\uff02',
    "mixed_low_quotes": "0\u201ea\u201f",
    "unclosed_curly_quote": "0\u201ca",
}
# The code a taken kind reads back as, where entry rewrites it.
READ_BACK = dict.fromkeys(
    (
        "corner_quote_pair",
        "curly_quote_pair",
        "low_quote_pair",
        "full_width_quote_pair",
        "quote_then_curly",
        "curly_then_quote",
        "full_width_then_quote",
        "quote_then_full_width",
    ),
    '0"a"',
)
TAKEN = {
    "mixed_date": (),
    "lower_exponent": ("ja_JP", "zh_TW"),
    "upper_r": ("en_US",),
    "literal": ("ja_JP", "en_US"),
    "full_width_letter": (),
    "accented_letter": (),
    "letterlike_letter": (),
    "lone_curly_quote": (),
    "thai_date_letter": (),
    "yen_sign": ("en_US",),
    "quote_pair": (),
    "r_letterform": ("zh_CN",),
    "corner_quote_pair": ("ja_JP", "en_US"),
    "curly_quote_pair": ("ja_JP", "en_US", "zh_CN", "ko_KR", "de_DE"),
    "low_quote_pair": ("ja_JP", "en_US", "de_DE"),
    "full_width_quote_pair": ("en_US", "zh_CN", "ko_KR", "de_DE"),
    "quote_then_curly": ("ja_JP", "zh_TW"),
    "curly_then_quote": ("ja_JP", "zh_TW"),
    "full_width_then_quote": ("ja_JP", "zh_TW", "zh_CN", "ko_KR"),
    "quote_then_full_width": ("zh_CN", "ko_KR"),
    "mixed_low_quotes": (),
    "unclosed_curly_quote": (),
}
# The locales whose entry refuses a kind even over a held code, which entry reads as `0\` under ja-JP.
REFUSED_WHEN_HELD = {"yen_sign": ("ja_JP",)}
# Pairwise over setter x locale x code x book state, three-wise over locale x code x state, with every pivot setter
# and set_dxf given a refused code on a fresh and on a loaded book.
ROWS = (
    ("set_dxf", "ja_JP", "mixed_date", "fresh"),
    ("pivot_add_data_field", "en_US", "mixed_date", "fresh"),
    ("pivot_set_data_field", "ja_JP", "mixed_date", "fresh"),
    ("pivot_update_field", "en_US", "mixed_date", "fresh"),
    ("pivot_add_data_field", "ja_JP", "mixed_date", "loaded"),
    ("pivot_set_data_field", "en_US", "mixed_date", "loaded"),
    ("pivot_update_field", "ja_JP", "mixed_date", "loaded"),
    ("set_dxf", "en_US", "mixed_date", "loaded"),
    ("update_cell_format", "ja_JP", "upper_r", "loaded"),
    ("update_cell_format", "en_US", "mixed_date", "fresh"),
    ("pivot_set_data_field", "en_US", "upper_r", "fresh"),
    ("add_number_format", "ja_JP", "lower_exponent", "loaded"),
    ("pivot_update_field", "en_US", "upper_r", "loaded"),
    ("pivot_set_data_field", "zh_TW", "lower_exponent", "loaded"),
    ("add_dxf", "zh_CN", "lower_exponent", "fresh"),
    ("pivot_update_field", "zh_CN", "lower_exponent", "loaded"),
    ("pivot_update_field", "zh_TW", "lower_exponent", "fresh"),
    ("add_dxf", "ja_JP", "literal", "loaded"),
    ("set_dxf", "en_US", "lower_exponent", "loaded"),
    ("add_number_format", "zh_TW", "lower_exponent", "fresh"),
    ("pivot_add_data_field", "zh_CN", "lower_exponent", "fresh"),
    ("pivot_add_data_field", "en_US", "literal", "fresh"),
    ("set_dxf", "zh_CN", "lower_exponent", "loaded"),
    ("update_cell_format", "zh_CN", "lower_exponent", "loaded"),
    ("set_dxf", "zh_TW", "lower_exponent", "fresh"),
    ("pivot_add_data_field", "zh_TW", "lower_exponent", "loaded"),
    ("pivot_set_data_field", "en_US", "literal", "loaded"),
    ("add_dxf", "ja_JP", "mixed_date", "loaded"),
    ("add_number_format", "en_US", "mixed_date", "fresh"),
    ("update_cell_format", "zh_TW", "lower_exponent", "fresh"),
    ("add_number_format", "ja_JP", "literal", "loaded"),
    ("update_cell_format", "en_US", "literal", "loaded"),
    ("add_dxf", "zh_TW", "lower_exponent", "loaded"),
    ("add_dxf", "en_US", "mixed_date", "fresh"),
    ("set_dxf", "en_US", "literal", "loaded"),
    ("pivot_update_field", "en_US", "literal", "loaded"),
    ("pivot_add_data_field", "ja_JP", "literal", "fresh"),
    ("pivot_add_data_field", "ja_JP", "upper_r", "fresh"),
    ("set_dxf", "en_US", "upper_r", "loaded"),
    ("pivot_set_data_field", "ja_JP", "lower_exponent", "fresh"),
    ("add_number_format", "en_US", "upper_r", "fresh"),
    ("add_number_format", "zh_CN", "lower_exponent", "fresh"),
    ("add_dxf", "en_US", "lower_exponent", "fresh"),
    ("add_dxf", "en_US", "upper_r", "fresh"),
    ("pivot_set_data_field", "zh_CN", "lower_exponent", "fresh"),
    ("pivot_update_field", "ja_JP", "lone_curly_quote", "fresh"),
    ("set_dxf", "zh_TW", "accented_letter", "fresh"),
    ("pivot_add_data_field", "en_US", "full_width_letter", "fresh"),
    ("pivot_update_field", "en_US", "thai_date_letter", "fresh"),
    ("add_dxf", "ja_JP", "yen_sign", "fresh"),
    ("pivot_add_data_field", "en_US", "accented_letter", "loaded"),
    ("pivot_add_data_field", "zh_TW", "r_letterform", "loaded"),
    ("pivot_set_data_field", "zh_TW", "full_width_letter", "loaded"),
    ("pivot_add_data_field", "en_US", "lone_curly_quote", "loaded"),
    ("update_cell_format", "zh_TW", "letterlike_letter", "loaded"),
    ("pivot_set_data_field", "ja_JP", "thai_date_letter", "loaded"),
    ("pivot_set_data_field", "zh_TW", "r_letterform", "fresh"),
    ("pivot_update_field", "en_US", "yen_sign", "loaded"),
    ("add_dxf", "ja_JP", "full_width_letter", "fresh"),
    ("pivot_add_data_field", "en_US", "letterlike_letter", "fresh"),
    ("add_number_format", "zh_CN", "full_width_letter", "loaded"),
    ("pivot_add_data_field", "ja_JP", "quote_pair", "loaded"),
    ("update_cell_format", "zh_CN", "r_letterform", "fresh"),
    ("pivot_update_field", "zh_CN", "accented_letter", "loaded"),
    ("update_cell_format", "en_US", "full_width_letter", "loaded"),
    ("pivot_add_data_field", "ja_JP", "thai_date_letter", "fresh"),
    ("pivot_update_field", "en_US", "quote_pair", "loaded"),
    ("pivot_set_data_field", "ja_JP", "lone_curly_quote", "loaded"),
    ("add_number_format", "ja_JP", "r_letterform", "loaded"),
    ("update_cell_format", "en_US", "quote_pair", "fresh"),
    ("pivot_update_field", "zh_TW", "full_width_letter", "fresh"),
    ("pivot_set_data_field", "zh_TW", "letterlike_letter", "fresh"),
    ("pivot_set_data_field", "ja_JP", "accented_letter", "fresh"),
    ("add_dxf", "ja_JP", "quote_pair", "loaded"),
    ("set_dxf", "zh_CN", "letterlike_letter", "fresh"),
    ("add_dxf", "en_US", "accented_letter", "fresh"),
    ("update_cell_format", "zh_CN", "r_letterform", "loaded"),
    ("add_dxf", "ja_JP", "lone_curly_quote", "loaded"),
    ("pivot_add_data_field", "zh_TW", "accented_letter", "loaded"),
    ("add_number_format", "en_US", "thai_date_letter", "loaded"),
    ("update_cell_format", "ja_JP", "accented_letter", "loaded"),
    ("update_cell_format", "zh_CN", "letterlike_letter", "loaded"),
    ("update_cell_format", "en_US", "lone_curly_quote", "fresh"),
    ("update_cell_format", "en_US", "yen_sign", "fresh"),
    ("set_dxf", "en_US", "quote_pair", "loaded"),
    ("set_dxf", "zh_CN", "full_width_letter", "loaded"),
    ("add_number_format", "zh_TW", "accented_letter", "loaded"),
    ("set_dxf", "ja_JP", "thai_date_letter", "loaded"),
    ("pivot_update_field", "ja_JP", "letterlike_letter", "fresh"),
    ("set_dxf", "zh_CN", "r_letterform", "loaded"),
    ("add_number_format", "en_US", "letterlike_letter", "loaded"),
    ("add_number_format", "ja_JP", "quote_pair", "fresh"),
    ("pivot_update_field", "ja_JP", "r_letterform", "fresh"),
    ("pivot_add_data_field", "ja_JP", "full_width_letter", "loaded"),
    ("set_dxf", "ja_JP", "lone_curly_quote", "fresh"),
    ("pivot_add_data_field", "ja_JP", "yen_sign", "loaded"),
    ("update_cell_format", "en_US", "thai_date_letter", "fresh"),
    ("add_number_format", "en_US", "yen_sign", "fresh"),
    ("pivot_set_data_field", "ja_JP", "quote_pair", "loaded"),
    ("add_dxf", "zh_TW", "letterlike_letter", "loaded"),
    ("add_dxf", "zh_CN", "full_width_letter", "fresh"),
    ("pivot_set_data_field", "ja_JP", "yen_sign", "fresh"),
    ("set_dxf", "zh_CN", "accented_letter", "fresh"),
    ("add_number_format", "ja_JP", "lone_curly_quote", "loaded"),
    ("set_dxf", "en_US", "yen_sign", "fresh"),
    ("pivot_update_field", "ja_JP", "letterlike_letter", "loaded"),
    ("add_dxf", "ja_JP", "r_letterform", "fresh"),
    ("add_dxf", "en_US", "thai_date_letter", "fresh"),
    ("pivot_update_field", "en_US", "corner_quote_pair", "fresh"),
    ("add_dxf", "en_US", "corner_quote_pair", "fresh"),
    ("add_number_format", "ja_JP", "corner_quote_pair", "fresh"),
    ("update_cell_format", "en_US", "corner_quote_pair", "fresh"),
    ("pivot_set_data_field", "ja_JP", "corner_quote_pair", "fresh"),
    ("set_dxf", "en_US", "corner_quote_pair", "fresh"),
    ("pivot_add_data_field", "en_US", "corner_quote_pair", "fresh"),
    ("add_number_format", "en_US", "mixed_low_quotes", "loaded"),
    ("add_number_format", "de_DE", "quote_then_full_width", "fresh"),
    ("pivot_set_data_field", "ja_JP", "quote_then_full_width", "fresh"),
    ("set_dxf", "ko_KR", "quote_then_curly", "fresh"),
    ("add_dxf", "de_DE", "curly_quote_pair", "fresh"),
    ("pivot_add_data_field", "zh_CN", "full_width_quote_pair", "fresh"),
    ("pivot_add_data_field", "de_DE", "full_width_then_quote", "fresh"),
    ("update_cell_format", "ko_KR", "curly_quote_pair", "fresh"),
    ("add_dxf", "ko_KR", "quote_then_full_width", "fresh"),
    ("add_dxf", "en_US", "unclosed_curly_quote", "loaded"),
    ("pivot_set_data_field", "ja_JP", "mixed_low_quotes", "loaded"),
    ("pivot_update_field", "zh_TW", "curly_then_quote", "fresh"),
    ("pivot_add_data_field", "ko_KR", "curly_then_quote", "fresh"),
    ("add_number_format", "ja_JP", "quote_then_curly", "fresh"),
    ("add_dxf", "zh_TW", "quote_then_curly", "fresh"),
    ("add_dxf", "en_US", "mixed_low_quotes", "loaded"),
    ("add_dxf", "zh_CN", "curly_then_quote", "fresh"),
    ("update_cell_format", "zh_TW", "full_width_then_quote", "fresh"),
    ("update_cell_format", "de_DE", "low_quote_pair", "fresh"),
    ("set_dxf", "zh_TW", "full_width_quote_pair", "fresh"),
    ("pivot_update_field", "zh_TW", "quote_then_full_width", "fresh"),
    ("pivot_set_data_field", "ko_KR", "full_width_quote_pair", "fresh"),
    ("update_cell_format", "zh_CN", "quote_then_curly", "fresh"),
    ("update_cell_format", "en_US", "mixed_low_quotes", "loaded"),
    ("add_number_format", "ko_KR", "full_width_then_quote", "fresh"),
    ("add_number_format", "zh_CN", "curly_quote_pair", "fresh"),
    ("pivot_update_field", "de_DE", "quote_then_curly", "fresh"),
    ("update_cell_format", "de_DE", "full_width_quote_pair", "fresh"),
    ("update_cell_format", "ja_JP", "unclosed_curly_quote", "fresh"),
    ("pivot_add_data_field", "ja_JP", "mixed_low_quotes", "fresh"),
    ("add_dxf", "ja_JP", "full_width_quote_pair", "fresh"),
    ("pivot_update_field", "ko_KR", "full_width_quote_pair", "fresh"),
    ("add_number_format", "en_US", "full_width_quote_pair", "fresh"),
    ("update_cell_format", "zh_CN", "quote_then_full_width", "fresh"),
    ("pivot_set_data_field", "ja_JP", "unclosed_curly_quote", "loaded"),
    ("pivot_add_data_field", "en_US", "low_quote_pair", "fresh"),
    ("update_cell_format", "en_US", "curly_then_quote", "fresh"),
    ("pivot_update_field", "ja_JP", "low_quote_pair", "fresh"),
    ("pivot_set_data_field", "en_US", "curly_quote_pair", "fresh"),
    ("pivot_update_field", "ja_JP", "curly_quote_pair", "fresh"),
    ("pivot_update_field", "de_DE", "curly_then_quote", "fresh"),
    ("add_dxf", "de_DE", "low_quote_pair", "fresh"),
    ("set_dxf", "ja_JP", "curly_then_quote", "fresh"),
    ("pivot_set_data_field", "de_DE", "low_quote_pair", "fresh"),
    ("pivot_add_data_field", "ko_KR", "quote_then_full_width", "fresh"),
    ("add_number_format", "ja_JP", "unclosed_curly_quote", "loaded"),
    ("pivot_update_field", "zh_CN", "full_width_then_quote", "fresh"),
    ("set_dxf", "de_DE", "full_width_then_quote", "fresh"),
    ("add_number_format", "de_DE", "low_quote_pair", "fresh"),
    ("add_dxf", "ja_JP", "full_width_then_quote", "fresh"),
    ("pivot_add_data_field", "ko_KR", "quote_then_curly", "fresh"),
    ("pivot_set_data_field", "en_US", "full_width_then_quote", "fresh"),
    ("add_number_format", "zh_CN", "curly_then_quote", "fresh"),
    ("set_dxf", "ja_JP", "curly_quote_pair", "fresh"),
    ("pivot_set_data_field", "zh_TW", "curly_then_quote", "fresh"),
    ("pivot_add_data_field", "en_US", "unclosed_curly_quote", "loaded"),
    ("add_dxf", "en_US", "quote_then_full_width", "fresh"),
    ("pivot_add_data_field", "de_DE", "curly_quote_pair", "fresh"),
    ("add_dxf", "en_US", "quote_then_curly", "fresh"),
    ("pivot_set_data_field", "en_US", "mixed_low_quotes", "fresh"),
    ("pivot_set_data_field", "en_US", "quote_then_curly", "fresh"),
    ("set_dxf", "de_DE", "quote_then_full_width", "fresh"),
    ("pivot_update_field", "en_US", "mixed_low_quotes", "loaded"),
    ("set_dxf", "ja_JP", "mixed_low_quotes", "loaded"),
    ("set_dxf", "en_US", "unclosed_curly_quote", "loaded"),
    ("pivot_update_field", "en_US", "unclosed_curly_quote", "fresh"),
    ("set_dxf", "de_DE", "low_quote_pair", "fresh"),
)


def _custom_count(wb: Workbook) -> int:
    return sum(1 for n in wb.ooxml.list_number_formats() if n.num_fmt_id >= 164)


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


def _with_styles(saved: bytes, edit: Callable[[str], str]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(saved)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/styles.xml":
                data = edit(data.decode("utf-8")).encode("utf-8")
            dst.writestr(info, data)
    return out.getvalue()


def _book_in_state(locale: str, state: str, code: str) -> Workbook:
    """A fresh book, or one loaded from a file whose styles already hold `code` as custom format 164."""
    wb = _book_with_pivot(locale)
    if state == "fresh":
        return wb
    num_fmt = f'<numFmt numFmtId="164" formatCode="{code.replace(chr(34), "&quot;")}"/>'

    def edit(xml: str) -> str:
        xml = re.sub(r"<numFmts[^>]*/>|<numFmts[^>]*>.*?</numFmts>", "", xml, count=1, flags=re.S)
        return xml.replace("<fonts", f'<numFmts count="1">{num_fmt}</numFmts><fonts', 1)

    saved = wb.save(format=WorkbookFormat.XLSX)
    wb.close()
    loaded = Workbook.load(_with_styles(saved, edit))
    loaded.set_profile_id(f"mac-365-{locale}")
    assert _custom_count(loaded) == 1
    return loaded


def _setter(wb: Workbook, name: str) -> Tuple[Callable[[str], object], Callable[[], object]]:
    """The setter as (apply the code and read what it now holds, a snapshot a refusal leaves unchanged)."""
    ooxml = wb.ooxml
    ws = wb.sheet(0)
    pivot = ws.pivot(0)

    if name == "add_number_format":
        return lambda c: ooxml.get_number_format(ooxml.add_number_format(c)), lambda: _custom_count(wb)
    if name == "add_dxf":
        return (
            lambda c: ooxml.get_dxf(ooxml.add_dxf(DxfInput(number_format=c))).number_format,
            lambda: len(ooxml.list_dxfs()),
        )
    if name == "set_dxf":
        index = ooxml.add_dxf(DxfInput(number_format="0.00"))

        def overwrite(c: str) -> object:
            ooxml.set_dxf(index, DxfInput(number_format=c))
            return ooxml.get_dxf(index).number_format

        return overwrite, lambda: ooxml.get_dxf(index).number_format
    if name == "update_cell_format":

        def cell(c: str) -> object:
            ws.update_cell_format("A10", number_format=c)
            return ws.get_cell_format("A10").number_format

        return cell, lambda: ws.get_cell_format("A10").number_format
    if name == "pivot_update_field":

        def field(c: str) -> object:
            pivot.update_field(1, number_format=c)
            return pivot.list_fields()[1].number_format

        return field, lambda: pivot.list_fields()[1].number_format
    if name == "pivot_add_data_field":

        def add(c: str) -> object:
            pivot.add_data_field(_data_field("Formatted", c))
            return pivot.list_data_fields()[-1].number_format

        return add, lambda: len(pivot.list_data_fields())
    assert name == "pivot_set_data_field"

    def replace(c: str) -> object:
        pivot.set_data_field(0, _data_field("Sum of Amount", c))
        return pivot.list_data_fields()[0].number_format

    return replace, lambda: pivot.list_data_fields()[0].number_format


class NumberFormatEntryRefusalTests(unittest.TestCase):
    def test_a_new_code_excel_refuses_is_refused_by_every_setter(self) -> None:
        for name, locale, kind, state in ROWS:
            refused = locale not in TAKEN[kind] and (state == "fresh" or locale in REFUSED_WHEN_HELD.get(kind, ()))
            code = CODES[kind]
            with (
                self.subTest(setter=name, locale=locale, code=kind, state=state),
                _book_in_state(locale, state, code) as wb,
            ):
                apply, snapshot = _setter(wb, name)
                count = _custom_count(wb)
                if refused:
                    before = snapshot()
                    with self.assertRaises(formulon.InvalidArgumentError):
                        apply(code)
                    self.assertEqual(snapshot(), before)
                    self.assertEqual(_custom_count(wb), count)
                else:
                    # A held code resolves to its record; a new one Excel takes is appended.
                    self.assertEqual(apply(code), READ_BACK.get(kind, code))
                    self.assertEqual(_custom_count(wb), count + 1 if state == "fresh" else count)


if __name__ == "__main__":
    unittest.main()
