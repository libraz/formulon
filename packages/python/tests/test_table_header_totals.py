"""Header row and totals row toggles, structural deletes and header-only creation through the public API."""

from __future__ import annotations

import io
import unittest
import zipfile
from typing import Callable, Tuple

from formulon import (
    AutoFilter,
    AutoFilterColumn,
    AutoFilterCondition,
    CellRect,
    ComparisonOperator,
    ErrorCode,
    FilterKind,
    FormulonError,
    InvalidArgumentError,
    StatusCode,
    Table,
    TableColumnPatch,
    TableInput,
    TableTotalsRowFunction,
    Workbook,
)


def sales_sheet(wb: Workbook) -> Table:
    """A1:B3 holding Product / Amount over x/10 and y/20, as the table ``Sales``."""
    ws = wb.sheet(0)
    ws.set_text("A1", "Product")
    ws.set_text("B1", "Amount")
    ws.set_text("A2", "x")
    ws.set_number("B2", 10)
    ws.set_text("A3", "y")
    ws.set_number("B3", 20)
    return ws.add_table(TableInput(range="A1:B3", name="Sales"))


def rect_of(table: Table) -> Tuple[int, int, int, int]:
    rect = table.get_properties().range.rect
    return (rect.first_row, rect.first_col, rect.last_row, rect.last_col)


def with_merge(package: bytes, ref: str) -> bytes:
    """``package`` with ``ref`` merged on the first sheet, which the API refuses to do inside a table."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(package)) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                text = data.decode("utf-8")
                assert text.count("</sheetData>") == 1, text
                merge = f'<mergeCells count="1"><mergeCell ref="{ref}"/></mergeCells>'
                data = text.replace("</sheetData>", "</sheetData>" + merge).encode("utf-8")
            target.writestr(item, data)
    return out.getvalue()


def tail_table(wb: Workbook) -> Table:
    """A1048570:B1048575 as the table ``Tail``: a header, four data rows and a totals row one above the last row."""
    ws = wb.sheet(0)
    ws.set_values("A1048570", [["Item", "Qty"], ["a", 1], ["b", 2], ["c", 3], ["d", 4]])
    table = ws.add_table(TableInput(range="A1048570:B1048574", name="Tail"))
    table.update(totals_row=True)
    return table


class HeaderRowToggleTests(unittest.TestCase):
    def test_off_deletes_the_header_cells_and_keeps_names_on_writes_them_back(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_formula("D1", "=Sales[[#Headers],[Amount]]")
            wb.recalc()
            self.assertEqual(ws.get_value("D1"), "Amount")

            table.update(header_row=False)
            wb.recalc()
            props = table.get_properties()
            self.assertFalse(props.header_row)
            self.assertEqual(rect_of(table), (1, 0, 2, 1))
            self.assertEqual([c.name for c in props.columns], ["Product", "Amount"])
            self.assertIsNone(ws.get_value("A1"))
            self.assertIsNone(ws.get_value("B1"))
            self.assertEqual(ws.get_value("A2"), "x")
            self.assertEqual(ws.get_value("D1").code, ErrorCode.REF)

            table.update(header_row=True)
            wb.recalc()
            self.assertTrue(table.get_properties().header_row)
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            self.assertEqual(ws.get_value("A1"), "Product")
            self.assertEqual(ws.get_value("B1"), "Amount")
            self.assertEqual(ws.get_value("B3"), 20)
            self.assertEqual(ws.get_value("D1"), "Amount")

    def test_on_shifts_the_data_down_when_the_row_above_is_occupied(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            table.update(header_row=False)
            ws.set_text("A1", "note")
            table.update(header_row=True)
            self.assertEqual(rect_of(table), (1, 0, 3, 1))
            self.assertEqual(ws.get_value("A1"), "note")
            self.assertEqual(ws.get_value("A2"), "Product")
            self.assertEqual(ws.get_value("B2"), "Amount")
            self.assertEqual(ws.get_value("A3"), "x")
            self.assertEqual(ws.get_value("B4"), 20)

    def test_a_range_with_a_toggle_applies_the_toggle_first_and_refuses_a_disagreeing_first_row(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            with self.assertRaises(InvalidArgumentError):
                table.update(header_row=False, range="A1:B3")
            self.assertTrue(table.get_properties().header_row)
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            self.assertEqual(ws.get_value("A1"), "Product")

            table.update(header_row=False, range="A2:B3")
            self.assertFalse(table.get_properties().header_row)
            self.assertEqual(rect_of(table), (1, 0, 2, 1))
            self.assertIsNone(ws.get_value("A1"))

            table.update(header_row=True, totals_row=True, range="A1:B4")
            props = table.get_properties()
            self.assertTrue(props.header_row)
            self.assertTrue(props.totals_row)
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            self.assertEqual(ws.get_value("A1"), "Product")


class TotalsRowToggleTests(unittest.TestCase):
    def test_on_writes_defaults_once_and_restores_saved_settings_afterwards(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            table.update(totals_row=True)
            wb.recalc()
            columns = table.get_properties().columns
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            self.assertEqual(columns[0].totals_row_label, "Total")
            self.assertEqual(columns[0].totals_row_function, TableTotalsRowFunction.NONE)
            self.assertEqual(columns[1].totals_row_function, TableTotalsRowFunction.SUM)
            self.assertEqual(ws.get_value("A4"), "Total")
            self.assertEqual(ws.get_value("B4"), 30)

            table.update(columns=[TableColumnPatch(), TableColumnPatch(totals_row_function=TableTotalsRowFunction.MAX)])
            table.update(totals_row=False)
            table.update(totals_row=True)
            wb.recalc()
            self.assertEqual(table.get_properties().columns[1].totals_row_function, TableTotalsRowFunction.MAX)
            self.assertEqual(ws.get_value("B4"), 20)

    def test_defaults_count_a_text_last_column_and_give_a_one_column_table_the_function_only(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Note", "Qty"], ["a", "p", "q"], ["b", "r", "s"]])
            ws.set_values("E1", [["Solo"], [1], [2]])
            wide = ws.add_table(TableInput(range="A1:C3", name="Wide"))
            solo = ws.add_table(TableInput(range="E1:E3", name="Solo"))
            wide.update(totals_row=True)
            solo.update(totals_row=True)
            self.assertEqual(wide.get_properties().columns[2].totals_row_function, TableTotalsRowFunction.COUNT)
            only = solo.get_properties().columns[0]
            self.assertEqual(only.totals_row_function, TableTotalsRowFunction.SUM)
            self.assertIsNone(only.totals_row_label)

    def test_deleting_the_totals_row_clears_the_settings_and_on_again_writes_defaults(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            table.update(totals_row=True)
            table.update(columns=[TableColumnPatch(), TableColumnPatch(totals_row_function=TableTotalsRowFunction.MAX)])
            ws.delete_rows("4")
            props = table.get_properties()
            self.assertFalse(props.totals_row)
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            for column in props.columns:
                self.assertEqual(column.totals_row_function, TableTotalsRowFunction.NONE)
                self.assertIsNone(column.totals_row_label)
                self.assertIsNone(column.totals_row_formula)
            table.update(totals_row=True)
            columns = table.get_properties().columns
            self.assertEqual(columns[1].totals_row_function, TableTotalsRowFunction.SUM)
            self.assertEqual(columns[0].totals_row_label, "Total")


class StructuralDeleteTests(unittest.TestCase):
    def test_a_delete_over_the_header_row_is_refused_and_all_data_rows_keep_the_first_empty(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            for span in ("1", "1:2"):
                with self.assertRaises(FormulonError) as caught:
                    ws.delete_rows(span)
                self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            self.assertEqual(ws.get_value("A1"), "Product")
            self.assertEqual(ws.get_value("A2"), "x")

            ws.delete_rows("2:3")
            self.assertEqual(len(ws.list_tables()), 1)
            self.assertEqual(rect_of(table), (0, 0, 1, 1))
            self.assertIsNone(ws.get_value("A2"))
            self.assertIsNone(ws.get_value("B2"))


class HeaderOnlyCreationTests(unittest.TestCase):
    def test_a_header_only_range_creates_the_header_and_one_empty_data_row(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Qty"]])
            table = ws.add_table(TableInput(range="A1:B1", name="Solo"))
            self.assertTrue(table.get_properties().header_row)
            self.assertEqual(rect_of(table), (0, 0, 1, 1))
            self.assertIsNone(ws.get_value("A2"))

            ws.set_values("D1", [["Item", "Qty"], ["kept", 7]])
            shifted = ws.add_table(TableInput(range="D1:E1", name="Shifted"))
            self.assertEqual(rect_of(shifted), (0, 3, 1, 4))
            self.assertIsNone(ws.get_value("D2"))
            self.assertEqual(ws.get_value("D3"), "kept")
            self.assertEqual(ws.get_value("E3"), 7)

    def test_the_last_grid_row_and_header_with_totals_on_one_row_are_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Qty"]])
            ws.set_values("A1048576", [["Item", "Qty"]])
            with self.assertRaises(FormulonError) as caught:
                ws.add_table(TableInput(range="A1048576:B1048576", name="Last"))
            self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
            with self.assertRaises(InvalidArgumentError):
                ws.add_table(TableInput(range="A1:B1", name="Both", header_row=True, totals_row=True))
            self.assertEqual(len(ws.list_tables()), 0)

    def test_a_header_and_totals_range_of_two_rows_takes_a_blank_data_row_and_moves_the_content_below_down(
        self,
    ) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Qty"]])
            table = ws.add_table(TableInput(range="A1:B2", name="Pair", totals_row=True))
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            self.assertTrue(table.get_properties().totals_row)
            self.assertIsNone(ws.get_value("A2"))

            ws.set_values("D1", [["Item", "Qty"]])
            ws.set_value("D2", "moved")
            ws.set_values("D3", [["kept", 7]])
            moved = ws.add_table(TableInput(range="D1:E2", name="Moved", totals_row=True))
            self.assertEqual(rect_of(moved), (0, 3, 2, 4))
            self.assertIsNone(ws.get_value("D2"))
            self.assertEqual(ws.get_value("D3"), "moved")
            self.assertEqual(ws.get_value("D4"), "kept")
            self.assertEqual(ws.get_value("E4"), 7)

            ws.set_values("G1", [["Item", "Qty"]])
            ws.set_value("G5", "stays")
            clear = ws.add_table(TableInput(range="G1:H2", name="Clear", totals_row=True))
            self.assertEqual(rect_of(clear), (0, 6, 2, 7))
            self.assertEqual(ws.get_value("G5"), "stays")

            ws.set_values("A1048575", [["Item", "Qty"]])
            with self.assertRaises(FormulonError) as caught:
                ws.add_table(TableInput(range="A1048575:B1048576", name="Last", totals_row=True))
            self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
            self.assertIn("table range has no room for a data row on the last row of the grid", str(caught.exception))
            self.assertEqual(len(ws.list_tables()), 3)


class RangeWidthTests(unittest.TestCase):
    def test_a_range_of_another_width_adds_columns_from_the_header_row_and_drops_columns_past_it(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_text("C1", "Price")
            ws.set_formula("E1", "=SUM(Sales[Amount])")
            table.update(range="A1:C3", columns=[TableColumnPatch(), TableColumnPatch(), TableColumnPatch()])
            self.assertEqual([c.name for c in table.get_properties().columns], ["Product", "Amount", "Price"])
            table.update(range="A1:A3")
            self.assertEqual([c.name for c in table.get_properties().columns], ["Product"])
            self.assertEqual(ws.get_value("B1"), "Amount")
            self.assertEqual(ws.get_formula("E1"), "=SUM(#REF!)")

    def assert_refused(self, code: StatusCode, call: Callable[[], object]) -> None:
        with self.assertRaises(FormulonError) as caught:
            call()
        self.assertEqual(caught.exception.code, code)

    def test_a_range_adding_columns_on_the_left_or_over_spill_output_or_miscounting_columns_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            three = [TableColumnPatch(), TableColumnPatch(), TableColumnPatch()]
            self.assert_refused(StatusCode.INDEX_OUT_OF_RANGE, lambda: table.update(columns=three))
            added_formula = [TableColumnPatch(), TableColumnPatch(), TableColumnPatch(calculated_formula="=[@Amount]")]
            self.assert_refused(StatusCode.INVALID_ARGUMENT, lambda: table.update(range="A1:C3", columns=added_formula))
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            ws.set_formula("D2", "=SEQUENCE(2)")
            wb.recalc()
            self.assert_refused(StatusCode.PRECONDITION_FAILED, lambda: table.update(range="A1:D3"))
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            table.update(range="B1:B3")
            self.assert_refused(StatusCode.INVALID_ARGUMENT, lambda: table.update(range="A1:B3"))
            self.assertEqual(rect_of(table), (0, 1, 2, 1))

    def test_a_range_leaving_no_data_row_beside_the_totals_row_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            table = sales_sheet(wb)
            table.update(totals_row=True)
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            self.assert_refused(StatusCode.INVALID_ARGUMENT, lambda: table.update(range="A1:B2"))
            self.assertEqual(rect_of(table), (0, 0, 3, 1))

    def test_a_range_dropping_data_rows_while_the_auto_filter_hides_rows_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            table = sales_sheet(wb)
            table.set_auto_filter(
                AutoFilter(
                    range=CellRect(0, 0, 2, 1),
                    columns=[
                        AutoFilterColumn(
                            column_offset=1,
                            kind=FilterKind.CUSTOM,
                            conditions=[AutoFilterCondition(ComparisonOperator.GREATER_THAN, "15")],
                        )
                    ],
                )
            )
            table.apply_auto_filter()
            for new_range in ("A1:B2", "A1:A2"):
                with self.subTest(new_range):
                    self.assert_refused(StatusCode.PRECONDITION_FAILED, lambda r=new_range: table.update(range=r))
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            table.update(range="A1:B3")
            table.update(range="A1:B4")
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            table.update(range="A1:C4")
            self.assertEqual(rect_of(table), (0, 0, 3, 2))
            table.update(header_row=False, range="A2:C3")
            self.assertEqual(rect_of(table), (1, 0, 2, 2))

    def test_a_range_moving_the_totals_row_up_over_a_merged_range_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_text("A4", "z")
            ws.set_number("B4", 30)
            table.update(totals_row=True)
            self.assertEqual(rect_of(table), (0, 0, 4, 1))
            package = wb.save()
            table.update(range="A1:B4")
            self.assertTrue(table.get_properties().totals_row)
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            self.assertEqual((ws.get_value("A5"), ws.get_value("B5")), ("z", 30))
            table.update(range="A1:B5")
            self.assertEqual(rect_of(table), (0, 0, 4, 1))
            self.assertEqual((ws.get_value("A4"), ws.get_value("B4")), ("z", 30))
        with Workbook.load(with_merge(package, "A4:B4")) as wb:
            self.assertEqual(wb.sheet(0).list_merges(), [CellRect(3, 0, 3, 1)])
            table = wb.table("Sales")
            with self.assertRaises(FormulonError) as caught:
                table.update(range="A1:B4")
            self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
            self.assertIn(
                "table range cannot change while the cells it moves hold merged cells, a PivotTable, "
                "or part of a multi-cell array formula or data table",
                str(caught.exception),
            )
            self.assertEqual(rect_of(table), (0, 0, 4, 1))

    def test_a_range_dropping_more_rows_than_fit_below_the_totals_row_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            table = tail_table(wb)
            self.assertEqual(rect_of(table), (1048569, 0, 1048574, 1))
            table.update(range="A1048570:B1048574")
            self.assertEqual(rect_of(table), (1048569, 0, 1048573, 1))
        with Workbook.create_default() as wb:
            table = tail_table(wb)
            with self.assertRaises(FormulonError) as caught:
                table.update(range="A1048570:B1048573")
            self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
            self.assertIn("table range cannot drop more rows than fit below its totals row", str(caught.exception))
            self.assertEqual(rect_of(table), (1048569, 0, 1048574, 1))

    def test_a_grow_past_the_totals_row_dropping_the_left_column_over_a_merged_range_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_text("A4", "z")
            ws.set_number("B4", 30)
            table.update(totals_row=True)
            self.assertEqual(rect_of(table), (0, 0, 4, 1))
            package = wb.save()
            table.update(range="B1:B7")
            self.assertTrue(table.get_properties().totals_row)
            self.assertEqual(rect_of(table), (0, 1, 6, 1))
        with Workbook.load(with_merge(package, "A6:A7")) as wb:
            self.assertEqual(wb.sheet(0).list_merges(), [CellRect(5, 0, 6, 0)])
            table = wb.table("Sales")
            with self.assertRaises(FormulonError) as caught:
                table.update(range="B1:B7")
            self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
            self.assertIn(
                "table range cannot change while the cells it moves hold merged cells, a PivotTable, "
                "or part of a multi-cell array formula or data table",
                str(caught.exception),
            )
            self.assertEqual(rect_of(table), (0, 0, 4, 1))


class AutoExpandTests(unittest.TestCase):
    def test_every_typed_setter_grows_a_table_beside_it(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_number("C2", 1)
            self.assertEqual(rect_of(table), (0, 0, 2, 2))
            ws.set_text("A4", "z")
            self.assertEqual(rect_of(table), (0, 0, 3, 2))
            ws.set_bool("D2", True)
            self.assertEqual(rect_of(table), (0, 0, 3, 3))
            ws.set_error("A5", ErrorCode.DIV0)
            self.assertEqual(rect_of(table), (0, 0, 4, 3))

    def test_a_formula_naming_a_column_the_table_lacks_is_refused_and_writes_nothing(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            with self.assertRaises(FormulonError) as caught:
                ws.set_formula("D2", "=Sales[@zzz]*2")
            self.assertEqual(caught.exception.code, StatusCode.PARSER_INVALID_STRUCT_REF)
            self.assertIsNone(ws.get_formula("D2"))
            self.assertEqual(rect_of(table), (0, 0, 2, 1))

    def test_an_entry_next_to_the_table_grows_it_by_that_row_or_column(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_value("A4", "z")
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            ws.set_values("C2", [[1], [2]])
            self.assertEqual(rect_of(table), (0, 0, 3, 2))
            self.assertEqual([c.name for c in table.get_properties().columns], ["Product", "Amount", "Column1"])
            table.update(range="A1:B3")
            self.assertEqual(rect_of(table), (0, 0, 2, 1))

    def test_a_formula_entered_next_to_the_table_grows_it_and_a_grown_row_takes_the_calculated_column(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_formula("C2", "=B2*2")
            self.assertEqual(rect_of(table), (0, 0, 2, 2))
            self.assertEqual(ws.get_formula("C3"), "=B3*2")
            ws.set_value("A4", "z")
            self.assertEqual(rect_of(table), (0, 0, 3, 2))
            self.assertEqual(ws.get_formula("C4"), "=B4*2")

    def test_a_block_over_one_added_band_and_the_corner_cell_alone_leaves_the_table_as_it_is(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            ws.set_values("A4", [["z", 30, 1]])
            self.assertEqual(rect_of(table), (0, 0, 2, 1))
            ws.set_values("C3", [[1], [2]])
            self.assertEqual(rect_of(table), (0, 0, 2, 1))

    def test_a_table_with_a_totals_row_grows_only_by_columns_and_a_range_missing_the_table_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            table = sales_sheet(wb)
            table.update(totals_row=True)
            ws.set_value("A5", "z")
            self.assertEqual(rect_of(table), (0, 0, 3, 1))
            ws.set_value("C2", 1)
            self.assertEqual(rect_of(table), (0, 0, 3, 2))
            with self.assertRaises(InvalidArgumentError):
                table.update(range="D1:E3")
            self.assertEqual(rect_of(table), (0, 0, 3, 2))


if __name__ == "__main__":
    unittest.main()
