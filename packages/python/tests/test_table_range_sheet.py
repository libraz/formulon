"""A table range naming a sheet the workbook does not have is NotFound; a SheetRect sheet is checked as an index."""

from __future__ import annotations

import unittest

from formulon import (
    CellRect,
    FormulonError,
    NotFoundError,
    SheetRect,
    StatusCode,
    TableInput,
    Workbook,
)


class TableRangeTests(unittest.TestCase):
    def test_table_range_on_an_unknown_sheet_is_not_found(self) -> None:
        with Workbook.create_default() as wb:
            table = wb.sheet(0).add_table(TableInput(range="A1:B3", name="Sales"))
            with self.assertRaises(NotFoundError):
                table.update(range="Nope!A1:B4")

    def test_a_bool_sheet_rect_sheet_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            table = wb.sheet(0).add_table(TableInput(range="A1:B3", name="Sales"))
            with self.assertRaises(TypeError) as caught:
                table.update(range=SheetRect(sheet=False, rect=CellRect(0, 0, 3, 1)))
            self.assertIn("range.sheet must be an integer", str(caught.exception))
            self.assertEqual(table.get_properties().range.rect, CellRect(0, 0, 2, 1))

    def test_a_negative_sheet_rect_sheet_is_a_sheet_index_failure(self) -> None:
        with Workbook.create_default() as wb:
            table = wb.sheet(0).add_table(TableInput(range="A1:B3", name="Sales"))
            with self.assertRaises(FormulonError) as caught:
                table.update(range=SheetRect(sheet=-1, rect=CellRect(0, 0, 3, 1)))
            self.assertEqual(caught.exception.code, StatusCode.SHEET_INDEX_OUT_OF_RANGE)
            self.assertIn("range.sheet -1 is out of range", str(caught.exception))
            self.assertEqual(caught.exception.context, "range.sheet=-1")


if __name__ == "__main__":
    unittest.main()
