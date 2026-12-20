"""A text rotation a file stores past the settable range goes back through its own setters."""

from __future__ import annotations

import unittest
from pathlib import Path

from formulon import AlignmentPatch, InvalidArgumentError, Workbook

# Excel-saved: B6 holds rotation 200, D10 holds 254, and row 10 carries a 181 row style.
_FIXTURE = Path(__file__).resolve().parents[3] / "tests/fixtures/excel/text_rotation_stored.xlsx"


def _rotation(wb: Workbook, a1: str) -> int:
    index = wb.sheet(0).ooxml.get_cell_xf_index(a1)
    assert index is not None
    return wb.ooxml.get_cell_xf(index).alignment.text_rotation


class StoredTextRotationTest(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.load(_FIXTURE.read_bytes())

    def tearDown(self) -> None:
        self.wb.close()

    def test_the_cell_xf_read_goes_back_through_set_cell_xf(self) -> None:
        index = self.wb.sheet(0).ooxml.get_cell_xf_index("B6")
        assert index is not None
        read = self.wb.ooxml.get_cell_xf(index)
        self.assertEqual(read.alignment.text_rotation, 200)
        self.wb.ooxml.set_cell_xf(index, read)
        self.assertEqual(_rotation(self.wb, "B6"), 200)

    def test_a_patch_restating_the_rotation_every_cell_holds_changes_nothing(self) -> None:
        ws = self.wb.sheet(0)
        before = ws.ooxml.get_cell_xf_index("B6")
        ws.update_cell_format("B6", alignment=AlignmentPatch(text_rotation=200))
        self.assertEqual(ws.ooxml.get_cell_xf_index("B6"), before)
        self.assertEqual(_rotation(self.wb, "B6"), 200)

    def test_a_patch_over_a_cell_holding_another_rotation_is_refused(self) -> None:
        ws = self.wb.sheet(0)
        with self.assertRaises(InvalidArgumentError):
            ws.update_cell_format("B6:B7", alignment=AlignmentPatch(text_rotation=200))
        self.assertEqual(_rotation(self.wb, "B6"), 200)


if __name__ == "__main__":
    unittest.main()
