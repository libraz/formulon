"""A cell's phonetic properties read from a file, through the public API."""

from __future__ import annotations

import io
import unittest
import zipfile

import formulon
from formulon import Workbook

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SST = (
    f'<sst xmlns="{NS}" count="1" uniqueCount="1"><si><t>東京</t>'
    '<rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si></sst>'
)
SHEET = f'<worksheet xmlns="{NS}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>'


def bare_phonetic_pr_book(sst: str = SST) -> bytes:
    """A1 holds a shared string whose guide has a bare ``<phoneticPr fontId="1"/>``, or the string ``sst`` holds."""
    with Workbook.create_default() as wb:
        wb.sheet(0).set_value("A1", "x")
        data = wb.save()
    replaced = {"xl/sharedStrings.xml": sst, "xl/worksheets/sheet1.xml": SHEET}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            dst.writestr(name, replaced[name].encode("utf-8") if name in replaced else src.read(name))
    return out.getvalue()


class BarePhoneticPrTests(unittest.TestCase):
    def test_bare_element_reads_the_schema_defaults(self) -> None:
        with Workbook.load(bare_phonetic_pr_book()) as wb:
            props = wb.sheet(0).get_cell_phonetic_properties("A1")
        self.assertEqual(props.font_index, 1)
        self.assertEqual(props.type, formulon.PhoneticType.FULLWIDTH_KATAKANA)
        self.assertEqual(props.alignment, formulon.PhoneticAlignment.LEFT)
        self.assertTrue(props.stated)


class NoRunPhoneticPrTests(unittest.TestCase):
    def test_string_without_runs_keeps_its_stated_properties(self) -> None:
        sst = SST.replace(
            '<rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/>',
            '<phoneticPr fontId="1" type="noConversion"/>',
        )
        self.assertNotEqual(sst, SST)
        with Workbook.load(bare_phonetic_pr_book(sst)) as wb:
            props = wb.sheet(0).get_cell_phonetic_properties("A1")
            self.assertEqual(wb.sheet(0).get_cell_phonetic_runs("A1"), [])
        self.assertEqual(props.font_index, 1)
        self.assertEqual(props.type, formulon.PhoneticType.NO_CONVERSION)
        self.assertEqual(props.alignment, formulon.PhoneticAlignment.LEFT)
        self.assertTrue(props.stated)


if __name__ == "__main__":
    unittest.main()
