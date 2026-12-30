"""A loaded sheet can repeat a protected range name: a position addresses that range, a name the first one."""

from __future__ import annotations

import contextlib
import io
import unittest
import zipfile
from typing import Iterator

from formulon import (
    CellRect,
    IndexOutOfRangeError,
    ProtectedRangeInput,
    Sheet,
    Workbook,
)

_PART = "xl/worksheets/sheet1.xml"
_A1 = CellRect(0, 0, 0, 0)
_C3 = CellRect(2, 2, 2, 2)
_E5 = CellRect(4, 4, 4, 4)


def _duplicate_name(data: bytes) -> tuple[bytes, int]:
    """A copy of the package whose first sheet part names the range ``B`` as ``A``."""
    out = io.BytesIO()
    count = 0
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            body = src.read(info.filename)
            if info.filename == _PART:
                count = body.count(b'name="B"')
                body = body.replace(b'name="B"', b'name="A"')
            dst.writestr(info.filename, body)
    return out.getvalue(), count


class ProtectedRangePositionTests(unittest.TestCase):
    @contextlib.contextmanager
    def _duplicated(self) -> Iterator[Sheet]:
        """The first sheet of a loaded book holding two ranges named ``A``, over A1 and C3."""
        with Workbook.create_default() as wb:
            wb.sheet(0).add_protected_range(ProtectedRangeInput(name="A", ranges="A1"))
            wb.sheet(0).add_protected_range(ProtectedRangeInput(name="B", ranges="C3"))
            data, renamed = _duplicate_name(wb.save())
        self.assertEqual(renamed, 1)
        with Workbook.load(data) as loaded:
            ws = loaded.sheet(0)
            self.assertEqual(len(ws.list_protected_ranges()), 2)
            yield ws

    def _ranges(self, ws: Sheet) -> list:
        return [list(r.ranges) for r in ws.list_protected_ranges()]

    def test_a_position_reads_its_own_range_and_a_name_the_first_one(self) -> None:
        with self._duplicated() as ws:
            self.assertEqual(list(ws.get_protected_range(1).ranges), [_C3])
            self.assertEqual(list(ws.get_protected_range("A").ranges), [_A1])

    def test_an_update_by_position_changes_that_range_and_accepts_its_own_name(self) -> None:
        with self._duplicated() as ws:
            ws.update_protected_range(1, ranges="E5")
            self.assertEqual(self._ranges(ws), [[_A1], [_E5]])
            ws.update_protected_range(1, name="A")
            ws.update_protected_range(1, name="Z")
            self.assertEqual(list(ws.get_protected_range("Z").ranges), [_E5])

    def test_a_removal_by_position_removes_that_range(self) -> None:
        with self._duplicated() as ws:
            ws.remove_protected_range(1)
            self.assertEqual(self._ranges(ws), [[_A1]])

    def test_a_position_past_the_last_range_is_refused(self) -> None:
        with self._duplicated() as ws:
            with self.assertRaises(IndexOutOfRangeError):
                ws.update_protected_range(2, name="Z")
            with self.assertRaises(IndexOutOfRangeError):
                ws.remove_protected_range(2)
            self.assertEqual(len(ws.list_protected_ranges()), 2)


if __name__ == "__main__":
    unittest.main()
