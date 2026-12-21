"""``Sheet.set_values`` writes its grid as one atomic block."""

from __future__ import annotations

import datetime
import unittest

from formulon import (
    CellAddress,
    CellRect,
    DataTableInput,
    ErrorCode,
    ExcelError,
    FormulaSyntaxError,
    FormulonError,
    StatusCode,
    TableInput,
    Workbook,
)


class SetValuesBlockTests(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.ws = self.wb.sheet(0)

    def tearDown(self) -> None:
        self.wb.close()

    def test_a_refused_last_cell_leaves_the_earlier_cells_unwritten(self) -> None:
        self.ws.set_text("C3", "keep")
        with self.assertRaises(FormulaSyntaxError):
            self.ws.set_values("C3", [[1, 2], [3, "=("]])
        self.assertEqual(self.ws.get_value("C3"), "keep")
        self.assertIsNone(self.ws.get_value("D3"))
        self.assertIsNone(self.ws.get_value("C4"))

    def test_the_error_context_names_the_absolute_row_and_column(self) -> None:
        with self.assertRaises(FormulaSyntaxError) as caught:
            self.ws.set_values("C3", [[1, 2], [3, "=("]])
        fields = caught.exception.context.split()
        self.assertEqual(fields.count("row=3"), 1)
        self.assertEqual(fields.count("col=3"), 1)

    def test_a_date_outside_the_date_system_names_its_cell_and_writes_nothing(self) -> None:
        with self.assertRaises(FormulonError) as caught:
            self.ws.set_values("B2", [[1, datetime.date(1800, 1, 1)]])
        fields = caught.exception.context.split()
        self.assertEqual(fields.count("row=1"), 1)
        self.assertEqual(fields.count("col=2"), 1)
        self.assertIsNone(self.ws.get_value("B2"))

    def test_a_refusal_inside_a_data_table_writes_nothing(self) -> None:
        self.ws.set_number(0, 0, 1.0)
        self.ws.set_formula(1, 1, "=A1*2")
        self.ws.set_number(2, 0, 3.0)
        self.ws.set_number(3, 0, 4.0)
        self.ws.add_data_table(DataTableInput(CellRect(2, 1, 3, 1), column_input=CellAddress(0, 0)))
        with self.assertRaises(FormulonError):
            self.ws.set_values("A3", [[7, 8]])
        self.assertEqual(self.ws.get_value("A3"), 3.0)

    def test_formulas_dates_and_plain_values_are_written(self) -> None:
        self.ws.set_values(
            "A1",
            [
                [1, "x", True, None],
                ["=A1+1", datetime.date(2024, 3, 15), datetime.time(12), ExcelError(ErrorCode.NA)],
                [datetime.datetime(2024, 3, 15, 12), "=A1", "=1+1", 2.5],
            ],
        )
        self.assertEqual(self.ws.get_formula("A2"), "=A1+1")
        self.assertEqual(self.ws.get_value("A2"), 2.0)
        self.assertEqual(self.ws.get_values("B1:C1"), [["x", True]])
        self.assertIsNone(self.ws.get_value("D1"))
        self.assertEqual(self.ws.get_value("B2"), 45366.0)
        self.assertEqual(self.ws.get_value("C2"), 0.5)
        self.assertEqual(self.ws.get_value("A3"), 45366.5)
        self.assertEqual(self.ws.get_value("C3"), 2.0)
        self.assertEqual(self.ws.get_value("D3"), 2.5)
        ooxml = self.wb.ooxml
        formats = [ooxml.get_cell_xf(self.ws.ooxml.get_cell_xf_index(a1)).num_fmt_id for a1 in ("B2", "C2", "A3")]
        self.assertEqual(formats, [14, 21, 22])

    def test_a_table_block_decides_the_calculated_column(self) -> None:
        self.ws.set_values("A1", [["a", "b", "c"], [1, 2, None], [3, 4, None], [5, 6, None], [7, 8, None]])
        table = self.ws.add_table(TableInput(range="A1:C5", name="Tbl"))
        self.ws.set_values(1, 2, [["=A2*10"], ["=A3*10"], ["=A4*10"], ["=A5*10"]])
        for row in range(1, 5):
            self.assertEqual(self.ws.get_formula(row, 2), f"=A{row + 1}*10")
        self.assertEqual(self.ws.get_value("C5"), 70.0)
        self.assertIsNotNone(table.get_properties().columns[2].calculated_formula)

    def test_a_formula_naming_an_absent_table_column_is_refused_and_writes_nothing(self) -> None:
        self.ws.set_values("A1", [["a", "b", "c"], [1, 2, None]])
        self.ws.add_table(TableInput(range="A1:C2", name="Tbl"))
        with self.assertRaises(FormulonError) as caught:
            self.ws.set_values(1, 0, [[9, 9, "=[@zzz]*2"]])
        self.assertEqual(caught.exception.code, StatusCode.PARSER_INVALID_STRUCT_REF)
        self.assertIn("row=1", caught.exception.context.split())
        self.assertIn("col=2", caught.exception.context.split())
        self.assertEqual(self.ws.get_value("A2"), 1.0)
        self.assertIsNone(self.ws.get_value("C2"))


if __name__ == "__main__":
    unittest.main()
