"""The 206 custom number formats a workbook takes, through every setter that registers a code."""

from __future__ import annotations

import io
import re
import unittest
import zipfile
from typing import Callable, Optional, Tuple

import formulon
from formulon import DxfInput, PivotAggregation, PivotAxis, PivotDataFieldInput, Workbook, WorkbookFormat

CAP = 206
LOADED = CAP + 4
# The code each kind passes, and the code it reads back as when accepted.
CODES = {
    "new": ('0"new"', '0"new"'),
    "registered": ('0"c1"', '0"c1"'),
    "builtin": ("0.00", "0.00"),
    "locale_spelling": ("0\u3001", "0,"),
}
# Pairwise over setter x code x book state, with every pivot setter and update_cell_format given a new code at the cap.
ROWS = (
    ("update_cell_format", "new", "at_cap"),
    ("pivot_update_field", "new", "at_cap"),
    ("pivot_add_data_field", "new", "at_cap"),
    ("pivot_set_data_field", "new", "at_cap"),
    ("add_number_format", "new", "below_cap"),
    ("pivot_set_data_field", "builtin", "below_cap"),
    ("update_cell_format", "builtin", "loaded_over_cap"),
    ("pivot_update_field", "locale_spelling", "below_cap"),
    ("pivot_set_data_field", "registered", "loaded_over_cap"),
    ("add_dxf", "new", "loaded_over_cap"),
    ("add_dxf", "builtin", "at_cap"),
    ("pivot_update_field", "builtin", "loaded_over_cap"),
    ("update_cell_format", "locale_spelling", "at_cap"),
    ("add_number_format", "registered", "at_cap"),
    ("add_number_format", "locale_spelling", "at_cap"),
    ("pivot_set_data_field", "locale_spelling", "loaded_over_cap"),
    ("add_number_format", "builtin", "loaded_over_cap"),
    ("pivot_add_data_field", "new", "loaded_over_cap"),
    ("add_dxf", "registered", "below_cap"),
    ("update_cell_format", "registered", "loaded_over_cap"),
    ("pivot_add_data_field", "builtin", "below_cap"),
    ("pivot_update_field", "registered", "at_cap"),
    ("pivot_add_data_field", "registered", "at_cap"),
    ("pivot_add_data_field", "locale_spelling", "below_cap"),
    ("add_dxf", "locale_spelling", "below_cap"),
    ("update_cell_format", "new", "below_cap"),
)


def _custom_code(i: int) -> str:
    """The custom codes a book holds: 0, first, then 0"c<n>"."""
    return "0," if i == 0 else f'0"c{i}"'


def _custom_count(wb: Workbook) -> int:
    return sum(1 for n in wb.ooxml.list_number_formats() if n.num_fmt_id >= 164)


def _book_with_pivot() -> Workbook:
    """A ja-JP book with a pivot over A1:B2 whose data field is Sum of Amount."""
    wb = Workbook.create_default()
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
    pivot = ws.add_pivot(formulon.PivotInput(name="P1", cache_id=cache.cache_id, anchor=formulon.CellAddress(0, 4)))
    pivot.set_field_axis("Region", PivotAxis.ROW)
    pivot.set_field_axis("Amount", PivotAxis.VALUE)
    pivot.add_data_field(_data_field("Sum of Amount", None))
    return wb


def _data_field(name: str, code: Optional[str]) -> PivotDataFieldInput:
    return PivotDataFieldInput(name=name, field_index=1, aggregation=PivotAggregation.SUM, number_format=code)


def _with_styles(saved: bytes, edit: Callable[[str], str]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(saved)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/styles.xml":
                data = edit(data.decode("utf-8")).encode("utf-8")
            dst.writestr(info, data)
    return out.getvalue()


def _book_in_state(state: str) -> Workbook:
    wb = _book_with_pivot()
    if state != "loaded_over_cap":
        target = CAP if state == "at_cap" else CAP - 1
        i = 0
        while _custom_count(wb) < target:
            wb.ooxml.add_number_format(_custom_code(i))
            i += 1
        return wb
    # A file holding more custom codes than the cap, which a setter cannot build.
    num_fmts = "".join(
        f'<numFmt numFmtId="{164 + i}" formatCode="{_custom_code(i).replace(chr(34), "&quot;")}"/>'
        for i in range(LOADED)
    )

    def edit(xml: str) -> str:
        xml = re.sub(r"<numFmts[^>]*/>|<numFmts[^>]*>.*?</numFmts>", "", xml, count=1, flags=re.S)
        return xml.replace("<fonts", f'<numFmts count="{LOADED}">{num_fmts}</numFmts><fonts', 1)

    saved = wb.save(format=WorkbookFormat.XLSX)
    wb.close()
    loaded = Workbook.load(_with_styles(saved, edit))
    loaded.set_profile_id("mac-365-ja_JP")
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
            pivot.add_data_field(_data_field("Capped", c))
            return pivot.list_data_fields()[-1].number_format

        return add, lambda: len(pivot.list_data_fields())
    assert name == "pivot_set_data_field"

    def replace(c: str) -> object:
        pivot.set_data_field(0, _data_field("Sum of Amount", c))
        return pivot.list_data_fields()[0].number_format

    return replace, lambda: pivot.list_data_fields()[0].number_format


class NumberFormatCapTests(unittest.TestCase):
    def test_loaded_book_over_the_cap_keeps_every_code(self) -> None:
        with _book_in_state("loaded_over_cap") as wb:
            self.assertEqual(_custom_count(wb), LOADED)
            # A loaded code resolves to its own record rather than appending one.
            self.assertEqual(wb.ooxml.add_number_format('0"c1"'), 165)
            self.assertEqual(wb.ooxml.add_number_format("0\u3001"), 164)
            self.assertEqual(_custom_count(wb), LOADED)

    def test_a_new_code_past_the_cap_is_refused_by_every_setter(self) -> None:
        for name, kind, state in ROWS:
            refused = kind == "new" and state != "below_cap"
            with self.subTest(setter=name, code=kind, state=state), _book_in_state(state) as wb:
                apply, snapshot = _setter(wb, name)
                code, read_back = CODES[kind]
                count = _custom_count(wb)
                if refused:
                    before = snapshot()
                    with self.assertRaises(formulon.FormulonError) as err:
                        apply(code)
                    self.assertEqual(err.exception.code, formulon.StatusCode.PRECONDITION_FAILED)
                    self.assertEqual(snapshot(), before)
                    self.assertEqual(_custom_count(wb), count)
                else:
                    self.assertEqual(apply(code), read_back)
                    self.assertEqual(_custom_count(wb), count + 1 if kind == "new" else count)


if __name__ == "__main__":
    unittest.main()
