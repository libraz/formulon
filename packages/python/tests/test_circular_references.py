"""Sheet.list_circular_references: the unresolved cycle members on a sheet, row-major."""

from __future__ import annotations

import contextlib
import datetime
import unittest
from collections.abc import Callable, Iterator
from pathlib import Path
from unittest.mock import patch

from formulon import (
    ArrayFormula,
    CalcMode,
    CellAddress,
    FormulonError,
    HostFunctionInput,
    PivotAggregation,
    PivotAxis,
    PivotCellKind,
    PivotDataFieldInput,
    PivotInput,
    PivotWorksheetSourceInput,
    StatusCode,
    TableInput,
    Workbook,
)
from formulon._c import LIB

_CHARTSHEET_FIXTURE = (
    Path(__file__).resolve().parents[3] / "tests/fixtures/excel/chartsheet_twins/tab_color_rgb_red.xlsx"
)


class ListCircularReferencesTests(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.addCleanup(self.wb.close)
        self.ws = self.wb.sheet(0)

    def test_empty_without_a_cycle(self) -> None:
        self.assertEqual(self.ws.list_circular_references(), [])

    def test_names_cycle_members_and_empties_once_broken(self) -> None:
        self.ws.set_formula("A1", "=B1")
        self.ws.set_formula("B1", "=A1")
        self.wb.recalc()
        self.assertEqual(self.ws.list_circular_references(), [CellAddress(row=0, col=0), CellAddress(row=0, col=1)])
        self.ws.set_value("B1", 1)
        self.wb.recalc()
        self.assertEqual(self.ws.list_circular_references(), [])

    def test_orders_members_row_major_and_recalculates_first(self) -> None:
        self.ws.set_formula("C2", "=A1")
        self.ws.set_formula("A1", "=B3")
        self.ws.set_formula("B3", "=C2")
        self.ws.set_formula("D1", "=A1+1")
        self.assertEqual(
            self.ws.list_circular_references(),
            [CellAddress(row=0, col=0), CellAddress(row=1, col=2), CellAddress(row=2, col=1)],
        )

    def test_lists_nothing_under_iterative_calculation(self) -> None:
        self.ws.set_formula("A1", "=B1+1")
        self.ws.set_formula("B1", "=A1/2")
        self.wb.recalc()
        self.assertEqual(len(self.ws.list_circular_references()), 2)
        self.wb.update_iterative(enabled=True)
        self.wb.recalc()
        self.assertEqual(self.ws.list_circular_references(), [])


class CountedEditBatchTests(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.addCleanup(self.wb.close)
        self.ws = self.wb.sheet(0)

    def _setup_iterative_cycle(self, mode: CalcMode = CalcMode.AUTO) -> float:
        self.wb.set_calc_mode(CalcMode.MANUAL)
        self.wb.update_iterative(enabled=True, max_iterations=1, max_change=0.0)
        self.ws.set_formula("A1", "=A1+1")
        self.wb.set_calc_mode(mode)
        self.wb.recalc()
        value = self.ws.get_typed_value("A1").number
        if value is None:
            self.fail("the iterative formula did not produce a number")
        return value

    def _expect_error(
        self,
        operation: Callable[[], object],
        code: StatusCode,
        context_fields: tuple[str, ...] = (),
    ) -> FormulonError:
        with self.assertRaises(FormulonError) as caught:
            operation()
        self.assertEqual(caught.exception.code, code)
        fields = caught.exception.context.split()
        for field in context_fields:
            self.assertIn(field, fields)
        return caught.exception

    def _assert_applied_error(self, error: FormulonError, public_call: str) -> None:
        self.assertEqual(error.code, StatusCode.GRAPH_SCHEDULE_FAILED)
        self.assertEqual(error.message, f"{public_call} injected calculation failure")
        self.assertEqual(error.context, "edit=applied")

    def _inject_failure_after_raw_success(self, export: str, matches: Callable[[tuple[object, ...]], bool]):
        original = getattr(LIB, export)
        handle = self.wb._require()

        def fail_after_apply(*args: object) -> int:
            status = int(original(*args))
            if args[0] == handle and status == 0 and matches(args):
                LIB._last_diagnostic.value = (
                    int(StatusCode.GRAPH_SCHEDULE_FAILED),
                    "injected calculation failure",
                    "edit=applied",
                )
                return int(StatusCode.GRAPH_SCHEDULE_FAILED)
            return status

        return patch.object(LIB, export, fail_after_apply)

    @contextlib.contextmanager
    def _record_edit_batch(
        self, begin_status: StatusCode | None = None, end_status: StatusCode | None = None
    ) -> Iterator[list[str]]:
        """Records the edit-batch calls; a given status replaces the call's own after the call runs."""
        calls: list[str] = []

        def recorder(name: str, export: str, injected: StatusCode | None) -> Callable[..., int]:
            original = getattr(LIB, export)

            def record(*args: object) -> int:
                calls.append(name)
                if injected is not None and name == "begin":
                    LIB._last_diagnostic.value = (int(injected), "injected failure", "")
                    return int(injected)
                status = int(original(*args))
                if injected is not None and status == 0:
                    LIB._last_diagnostic.value = (int(injected), "injected failure", "")
                    return int(injected)
                return status

            return record

        with (
            patch.object(
                LIB, "fm_workbook_begin_edit_batch", recorder("begin", "fm_workbook_begin_edit_batch", begin_status)
            ),
            patch.object(LIB, "fm_workbook_end_edit_batch", recorder("end", "fm_workbook_end_edit_batch", end_status)),
        ):
            yield calls

    def test_edit_calc_writes_a_3x3_grid_with_one_iterative_pass(self) -> None:
        before = self._setup_iterative_cycle()
        grid = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
        self.ws.set_values("D1", grid)
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        actual = [[self.ws.get_typed_value(row, col + 3).number for col in range(3)] for row in range(3)]
        self.assertEqual(actual, grid)
        self.assertEqual(self.ws.get_typed_value("A1").number, before + 1)

    def test_edit_calc_preserves_each_mode_and_calculates_only_in_automatic_modes(self) -> None:
        for mode, passes in (
            (CalcMode.AUTO, 1),
            (CalcMode.AUTO_NO_TABLE, 1),
            (CalcMode.MANUAL, 0),
        ):
            with self.subTest(mode=mode):
                before = self._setup_iterative_cycle(mode)
                self.ws.set_values("D1", [[7]])
                self.assertIs(self.wb.get_calc_mode(), mode)
                self.assertEqual(self.ws.get_typed_value("A1").number, before + passes)
                self.wb.set_calc_mode(CalcMode.MANUAL)
                self.ws.set_blank("A1")
                self.wb.set_calc_mode(CalcMode.AUTO)

    def test_edit_calc_leaves_an_empty_grid_without_an_edit_or_calculation(self) -> None:
        before = self._setup_iterative_cycle()
        with self._record_edit_batch() as calls:
            self.ws.set_values("D1", [])
            self.ws.set_values("D1", [[]])
        self.assertEqual(calls, [])
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertEqual(self.ws.get_typed_value("A1").number, before)

    def test_edit_calc_rejects_invalid_grid_and_coordinates_before_the_edit(self) -> None:
        before = self._setup_iterative_cycle()
        with self._record_edit_batch() as calls:
            self._expect_error(
                lambda: self.ws.set_values("D1", [[1], [2, 3]]),
                StatusCode.INVALID_ARGUMENT,
                ("values[1]=[]", "count=2"),
            )
            self._expect_error(lambda: self.ws.set_values(-1, 0, [[1]]), StatusCode.INVALID_ARGUMENT)
            self._expect_error(lambda: self.ws.set_values(0, -1, [[1]]), StatusCode.INVALID_ARGUMENT)
        self.assertEqual(calls, [])
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertIsNone(self.ws.get_value("D1"))
        self.assertIsNone(self.ws.get_formula("D1"))
        self.assertEqual(self.ws.get_typed_value("A1").number, before)

    def test_edit_calc_rejects_a_chartsheet_before_the_edit(self) -> None:
        with Workbook.load(_CHARTSHEET_FIXTURE.read_bytes()) as wb:
            mode = wb.get_calc_mode()
            chartsheet = wb.sheet(1)
            with self._record_edit_batch() as calls, self.assertRaises(FormulonError) as caught:
                chartsheet.set_values("A1", [[1]])
            self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)
            self.assertEqual(calls, [])
            self.assertIs(wb.get_calc_mode(), mode)

    def test_edit_calc_ends_the_edit_after_a_later_cell_array_child_refusal_with_cell_coordinates(self) -> None:
        self._setup_iterative_cycle()
        self.ws.set_array_formula(ArrayFormula(range="E2:E3", formula="=SEQUENCE(2)"))
        before = self.ws.get_typed_value("A1").number
        self._expect_error(
            lambda: self.ws.set_values("D3", [[33, 44]]),
            StatusCode.PRECONDITION_FAILED,
            ("row=2", "col=4"),
        )
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertIsNone(self.ws.get_value("D3"))
        self.assertEqual(self.ws.get_typed_value("E3").number, 2.0)
        self.assertEqual(self.ws.get_typed_value("A1").number, before + 1)

    def test_edit_calc_ends_the_edit_and_runs_a_pass_after_first_cell_array_child_refusal(self) -> None:
        self._setup_iterative_cycle()
        self.ws.set_array_formula(ArrayFormula(range="E2:E3", formula="=SEQUENCE(2)"))
        before = self.ws.get_typed_value("A1").number
        self._expect_error(
            lambda: self.ws.set_values("E3", [[44]]),
            StatusCode.PRECONDITION_FAILED,
            ("row=2", "col=4"),
        )
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertEqual(self.ws.get_typed_value("E3").number, 2.0)
        self.assertEqual(self.ws.get_typed_value("A1").number, before + 1)

    def test_edit_calc_writes_three_iteration_off_formulas_together_as_zeroes(self) -> None:
        # Excel measured: a Range write of the row is one edit, 0, 0, 0 with the circular reference reported.
        self.ws.set_values("D5", [["=E5+1", "=F5+1", "=D5+1"]])
        self.assertEqual(
            [self.ws.get_typed_value(cell).number for cell in ("D5", "E5", "F5")],
            [0.0, 0.0, 0.0],
        )
        self.assertGreater(len(self.ws.list_circular_references()), 0)

    def test_manual_set_values_cycle_row_reads_1_1_2(self) -> None:
        # Excel measured: under manual calculation a Range write lands every cell, then evaluates the formulas
        # in write order, 1, 1, 2.
        self.wb.set_calc_mode(CalcMode.MANUAL)
        self.ws.set_values("D5", [["=E5+1", "=F5+1", "=D5+1"]])
        self.assertEqual([self.ws.get_typed_value(cell).number for cell in ("D5", "E5", "F5")], [1.0, 1.0, 2.0])

    def test_manual_set_values_chain_row_reads_1_6_5_then_7_6_5_after_recalc(self) -> None:
        # Excel measured: 1, 6, 5 after the write with RAND() held, 7, 6, 5 after Calculate.
        self.wb.set_calc_mode(CalcMode.MANUAL)
        self.ws.set_formula("H1", "=RAND()")
        volatile = self.ws.get_typed_value("H1").number
        self.ws.set_values("A1", [["=B1+1", "=C1+1", 5]])
        self.assertEqual([self.ws.get_typed_value(cell).number for cell in ("A1", "B1", "C1")], [1.0, 6.0, 5.0])
        self.assertEqual(self.ws.get_typed_value("H1").number, volatile)
        self.wb.recalc()
        self.assertEqual([self.ws.get_typed_value(cell).number for cell in ("A1", "B1", "C1")], [7.0, 6.0, 5.0])

    def test_edit_calc_leaves_an_acyclic_workbook_dirty(self) -> None:
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.ws.set_values("A1", [["=1+1"]])
        self.assertTrue(self.wb.has_dirty_cells())

    def test_edit_calc_reports_a_failure_at_the_end_of_a_successful_write(self) -> None:
        with self._record_edit_batch(end_status=StatusCode.GRAPH_SCHEDULE_FAILED) as calls:
            self._expect_error(lambda: self.ws.set_values("A1", [[8]]), StatusCode.GRAPH_SCHEDULE_FAILED)
        self.assertEqual(calls, ["begin", "end"])
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertEqual(self.ws.get_typed_value("A1").number, 8.0)

    def test_edit_calc_keeps_cell_refusal_when_ending_the_edit_also_fails(self) -> None:
        self._setup_iterative_cycle()
        self.ws.set_array_formula(ArrayFormula(range="E2:E3", formula="=SEQUENCE(2)"))
        with self._record_edit_batch(end_status=StatusCode.GRAPH_SCHEDULE_FAILED) as calls:
            self._expect_error(
                lambda: self.ws.set_values("D3", [[33, 44]]),
                StatusCode.PRECONDITION_FAILED,
                ("row=2", "col=4"),
            )
        self.assertEqual(calls, ["begin", "end"])
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertIsNone(self.ws.get_value("D3"))
        self.ws.set_values("D4", [[1]])

    def test_edit_calc_writes_and_ends_nothing_after_a_refused_start(self) -> None:
        with self._record_edit_batch(begin_status=StatusCode.GRAPH_RECALC_REENTRANT) as calls:
            self._expect_error(
                lambda: self.ws.set_values("A1", [[1]]),
                StatusCode.GRAPH_RECALC_REENTRANT,
            )
        self.assertEqual(calls, ["begin"])
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertIsNone(self.ws.get_value("A1"))
        self.assertIsNone(self.ws.get_formula("A1"))

    def test_edit_calc_keeps_edit_applied_context_without_adding_cell_coordinates(self) -> None:
        with self._inject_failure_after_raw_success("fm_sheet_set_cell_block", lambda args: True):
            error = self._expect_error(
                lambda: self.ws.set_values("A1", [[8]]),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )
        self.assertEqual(error.context, "edit=applied")
        self.assertIs(self.wb.get_calc_mode(), CalcMode.AUTO)
        self.assertEqual(self.ws.get_typed_value("A1").number, 8.0)

    def test_edit_calc_tracks_a_sheet_added_before_an_existing_sheet_after_an_applied_error(self) -> None:
        self._setup_iterative_cycle()
        first = self.wb.sheet(0)
        second = self.wb.add_sheet("Second")
        third = self.wb.add_sheet("Third")

        injected = self._inject_failure_after_raw_success("fm_workbook_add_sheet", lambda args: args[2] == 1)
        with injected:
            error = self._expect_error(
                lambda: self.wb.add_sheet("Inserted", insert_before=second),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(error, "Workbook.add_sheet")
        sheets = [first, self.wb.sheet("Inserted"), second, third]
        self.assertEqual([sheet.name for sheet in self.wb.list_sheets()], ["Sheet1", "Inserted", "Second", "Third"])
        self.assertEqual(self.wb.list_sheets(), sheets)
        for index, sheet in enumerate(sheets):
            with self.subTest(index=index):
                self.assertIs(sheet, self.wb.sheet(index))
                self.assertIs(sheet, self.wb.sheet(sheet.name))
                self.assertEqual(sheet.index, index)

    def test_edit_calc_tracks_a_sheet_moved_after_an_applied_error(self) -> None:
        self._setup_iterative_cycle()
        first = self.wb.sheet(0)
        second = self.wb.add_sheet("Second")
        third = self.wb.add_sheet("Third")
        injected = self._inject_failure_after_raw_success(
            "fm_workbook_move_sheet", lambda args: args[1] == 2 and args[2] == 0
        )
        with injected:
            error = self._expect_error(
                lambda: third.move(first),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(error, "Sheet.move")
        sheets = [third, first, second]
        self.assertEqual([sheet.name for sheet in self.wb.list_sheets()], ["Third", "Sheet1", "Second"])
        self.assertEqual(self.wb.list_sheets(), sheets)
        for index, sheet in enumerate(sheets):
            with self.subTest(index=index):
                self.assertIs(sheet, self.wb.sheet(index))
                self.assertIs(sheet, self.wb.sheet(sheet.name))
                self.assertEqual(sheet.index, index)

    def test_edit_calc_formats_a_date_whose_serial_was_applied(self) -> None:
        with self._inject_failure_after_raw_success("fm_sheet_set_number", lambda args: True):
            error = self._expect_error(
                lambda: self.ws.set_value("B2", datetime.date(2024, 1, 31)), StatusCode.GRAPH_SCHEDULE_FAILED
            )

        self._assert_applied_error(error, "Sheet.set_value")
        self.assertEqual(self.ws.get_value("B2"), 45322)
        xf = self.wb.ooxml.get_cell_xf(self.ws.ooxml.get_cell_xf_index("B2"))
        self.assertEqual(xf.num_fmt_id, 14)

    def test_edit_calc_tracks_a_default_named_sheet_after_an_applied_error(self) -> None:
        first = self.wb.sheet(0)
        injected = self._inject_failure_after_raw_success("fm_workbook_add_sheet", lambda args: args[2] == 1)
        with injected:
            error = self._expect_error(lambda: self.wb.add_sheet(), StatusCode.GRAPH_SCHEDULE_FAILED)

        self._assert_applied_error(error, "Workbook.add_sheet")
        added = self.wb.sheet("Sheet2")
        sheets = [first, added]
        self.assertEqual([sheet.name for sheet in self.wb.list_sheets()], ["Sheet1", "Sheet2"])
        self.assertEqual(self.wb.list_sheets(), sheets)
        for index, sheet in enumerate(sheets):
            with self.subTest(index=index):
                self.assertIs(sheet, self.wb.sheet(index))
                self.assertIs(sheet, self.wb.sheet(sheet.name))
                self.assertEqual(sheet.index, index)

    def test_edit_calc_tracks_a_copied_sheet_without_a_new_name_after_an_applied_error(self) -> None:
        first = self.wb.sheet(0)
        second = self.wb.add_sheet("Second")
        injected = self._inject_failure_after_raw_success(
            "fm_workbook_copy_sheet", lambda args: args[1] == 0 and args[2] == 2 and args[3] == 0
        )
        with injected:
            error = self._expect_error(
                lambda: self.wb.copy_sheet(first),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(error, "Workbook.copy_sheet")
        copied = self.wb.sheet("Sheet1 (2)")
        sheets = [first, second, copied]
        self.assertEqual([sheet.name for sheet in self.wb.list_sheets()], ["Sheet1", "Second", "Sheet1 (2)"])
        self.assertEqual(self.wb.list_sheets(), sheets)
        for index, sheet in enumerate(sheets):
            with self.subTest(index=index):
                self.assertIs(sheet, self.wb.sheet(index))
                self.assertIs(sheet, self.wb.sheet(sheet.name))
                self.assertEqual(sheet.index, index)

        named_failure = self._inject_failure_after_raw_success(
            "fm_workbook_copy_sheet", lambda args: args[1] == 0 and args[2] == 1 and args[3] != 0
        )
        with named_failure:
            named_error = self._expect_error(
                lambda: self.wb.copy_sheet(first, insert_before=second, new_name="Named"),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(named_error, "Workbook.copy_sheet")
        named = self.wb.sheet("Named")
        sheets = [first, named, second, copied]
        self.assertEqual([sheet.name for sheet in self.wb.list_sheets()], ["Sheet1", "Named", "Second", "Sheet1 (2)"])
        self.assertEqual(self.wb.list_sheets(), sheets)
        for index, sheet in enumerate(sheets):
            with self.subTest(index=index):
                self.assertIs(sheet, self.wb.sheet(index))
                self.assertIs(sheet, self.wb.sheet(sheet.name))
                self.assertEqual(sheet.index, index)

    def test_edit_calc_tracks_a_removed_sheet_after_an_applied_error(self) -> None:
        first = self.wb.sheet(0)
        removed = self.wb.add_sheet("Removed")
        third = self.wb.add_sheet("Third")
        injected = self._inject_failure_after_raw_success("fm_workbook_remove_sheet", lambda args: args[1] == 1)
        with injected:
            error = self._expect_error(
                lambda: self.wb.remove_sheet(removed),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(error, "Workbook.remove_sheet")
        self.assertEqual([sheet.name for sheet in self.wb.list_sheets()], ["Sheet1", "Third"])
        self.assertEqual(self.wb.list_sheets(), [first, third])
        for index, sheet in enumerate((first, third)):
            with self.subTest(index=index):
                self.assertIs(sheet, self.wb.sheet(index))
                self.assertIs(sheet, self.wb.sheet(sheet.name))
                self.assertEqual(sheet.index, index)
        self._expect_error(lambda: removed.index, StatusCode.NOT_FOUND)

    def test_edit_calc_tracks_a_renamed_sheet_after_an_applied_error(self) -> None:
        sheet = self.wb.sheet(0)
        injected = self._inject_failure_after_raw_success("fm_workbook_rename_sheet", lambda args: args[1] == 0)
        with injected:
            error = self._expect_error(lambda: sheet.rename("Renamed"), StatusCode.GRAPH_SCHEDULE_FAILED)

        self._assert_applied_error(error, "Sheet.rename")
        self.assertEqual(sheet.name, "Renamed")
        self.assertIs(self.wb.sheet("Renamed"), sheet)
        with self.assertRaises(FormulonError) as caught:
            self.wb.sheet("Sheet1")
        self.assertEqual(caught.exception.code, StatusCode.NOT_FOUND)

    def test_edit_calc_tracks_a_table_added_after_an_applied_error_and_rejects_a_marker_like_table_name(self) -> None:
        before = self.ws.list_tables()
        with self.assertRaises(FormulonError) as invalid:
            self.ws.add_table(TableInput(range="G1:H2", name="x edit=applied", columns=["X", "Y"]))
        self.assertEqual(invalid.exception.code, StatusCode.INVALID_ARGUMENT)
        self.assertEqual(
            invalid.exception.message,
            "Sheet.add_table input.name is not a valid table name",
        )
        self.assertEqual(invalid.exception.context, 'input.name="x edit=applied" display_name="x edit=applied"')
        self.assertEqual(self.ws.list_tables(), before)

        injected = self._inject_failure_after_raw_success("fm_sheet_add_table", lambda args: args[1] == 0)
        # Table handles are created on first lookup, so the call itself must look up the added table.
        lookups: list[tuple[object, ...]] = []
        original_lookup = LIB.fm_sheet_get_table_runtime_id

        def record_lookup(*args: object) -> int:
            lookups.append(args[1:3])
            return int(original_lookup(*args))

        with injected, patch.object(LIB, "fm_sheet_get_table_runtime_id", record_lookup):
            error = self._expect_error(
                lambda: self.ws.add_table(TableInput(range="D1:E2", name="Added", columns=["X", "Y"])),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self.assertEqual(lookups, [(0, 0)])
        self._assert_applied_error(error, "Sheet.add_table")
        table = self.ws.table("Added")
        self.assertEqual(table.name, "Added")
        self.assertEqual(table.index, 0)
        self.assertIs(self.ws.list_tables()[0], table)

    def test_edit_calc_updates_the_host_registry_after_an_applied_date_change(self) -> None:
        self.wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 1)
        registry = self.wb._host_registry
        self.assertIsNotNone(registry)
        assert registry is not None
        self.assertFalse(registry.date1904)

        injected = self._inject_failure_after_raw_success("fm_workbook_set_date1904", lambda args: args[1] == 1)
        with injected:
            error = self._expect_error(lambda: self.wb.set_date1904(True), StatusCode.GRAPH_SCHEDULE_FAILED)

        self._assert_applied_error(error, "Workbook.set_date1904")
        self.assertTrue(self.wb.get_date1904())
        self.assertTrue(registry.date1904)

    def _add_pivot_cache_for_edit_test(self):
        self.ws.set_values(
            "A1",
            [["Region", "Amount"], ["East", 10], ["West", 30]],
        )
        cache = self.wb.add_pivot_cache()
        cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:B3", sheet="Sheet1"))
        cache.add_field("Region")
        cache.add_field("Amount")
        cache.add_field_shared_item(0, "East")
        cache.add_field_shared_item(0, "West")
        for region, amount in (("East", 10), ("West", 30)):
            record = cache.add_record()
            cache.set_record_value(record, 0, region)
            cache.set_record_value(record, 1, amount)
        return cache

    def test_edit_calc_keeps_a_host_registration_after_an_applied_add_error(self) -> None:
        self._setup_iterative_cycle()
        self.ws.set_formula("B1", "=HOSTTEST()")
        calls = 0

        def callback(_call):
            nonlocal calls
            calls += 1
            return calls

        injected = self._inject_failure_after_raw_success("fm_workbook_add_host_function", lambda args: True)
        with injected:
            error = self._expect_error(
                lambda: self.wb.add_host_function(HostFunctionInput(name="HOSTTEST", recalc_always=True), callback),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(error, "Workbook.add_host_function")
        self.assertGreater(calls, 0)
        self.assertEqual(self.wb.get_host_function("HOSTTEST").name, "HOSTTEST")
        before_recalc = calls
        self.wb.recalc_full()
        self.assertGreater(calls, before_recalc)
        after_recalc = calls
        self.wb.remove_host_function("HOSTTEST")
        self.assertIsNone(self.wb.get_host_function("HOSTTEST"))
        self.assertEqual(calls, after_recalc)

    def test_edit_calc_tracks_the_detail_sheet_after_an_applied_show_details_error(self) -> None:
        cache = self._add_pivot_cache_for_edit_test()
        pivot = self.ws.add_pivot(PivotInput(name="Pivot1", cache_id=cache.cache_id, anchor=CellAddress(0, 4)))
        pivot.set_field_axis("Region", PivotAxis.ROW)
        pivot.set_field_axis("Amount", PivotAxis.VALUE)
        pivot.add_data_field(
            PivotDataFieldInput(name="Sum of Amount", field_index="Amount", aggregation=PivotAggregation.SUM)
        )
        cell = next(
            item
            for item in pivot.get_layout().cells
            if item.kind is PivotCellKind.GRAND_TOTAL and isinstance(item.value, (int, float))
        )

        injected = self._inject_failure_after_raw_success("fm_sheet_show_pivot_details", lambda args: args[1] == 0)
        with injected:
            error = self._expect_error(
                lambda: pivot.show_details(cell.row, cell.col),
                StatusCode.GRAPH_SCHEDULE_FAILED,
            )

        self._assert_applied_error(error, "Pivot.show_details")
        self.assertEqual(len(self.wb.list_sheets()), 2)
        self.assertIsNot(self.wb.sheet(0), self.ws)
        self.assertEqual(self.ws.index, 1)
        self.assertIs(self.wb.sheet(1), self.ws)
        self.assertIs(self.ws.list_pivots()[0], pivot)


if __name__ == "__main__":
    unittest.main()
