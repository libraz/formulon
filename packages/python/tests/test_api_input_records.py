"""Setters take record arguments positionally, and the record a getter returns passes back into its setter."""

from __future__ import annotations

import dataclasses
import datetime
import unittest
from typing import Any, Callable

import formulon
from formulon import (
    CellAddress,
    CellRect,
    ChartBarDirection,
    ChartPlotType,
    FontScheme,
    FormulonError,
    PivotAxis,
    PivotFilterKind,
    PivotInput,
    SheetRect,
    TableInput,
    Workbook,
)


def _grid(ws: Any) -> None:
    """A1:C4 header plus numbers, a table-shaped block."""
    for c, name in enumerate(("Name", "North", "South")):
        ws.set_text(0, c, name)
    for r in range(1, 4):
        ws.set_text(r, 0, f"row{r}")
        ws.set_number(r, 1, float(r))
        ws.set_number(r, 2, float(r * 2))


def _chart(wb: Workbook) -> Any:
    _grid(wb.sheet(0))
    return wb.sheet(0).add_chart(formulon.ChartInput(type=ChartPlotType.BAR, range="Sheet1!A1:C4"))


def _pivot_cache(wb: Workbook) -> Any:
    _grid(wb.sheet(0))
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(range="A1:C4", sheet=0))
    return cache


class PhoneticPropertiesSetterTests(unittest.TestCase):
    def test_setter_takes_the_record_the_getter_returns(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            props = formulon.PhoneticProperties(font_index=0, type=3, alignment=1)
            ws.set_cell_phonetic_properties("B1", props)
            self.assertEqual(ws.get_cell_phonetic_properties("B1").type, 3)
            ws.set_cell_phonetic_properties("A1", ws.get_cell_phonetic_properties("B1"))
            self.assertEqual(ws.get_cell_phonetic_properties("A1").alignment, 1)
            ws.set_cell_phonetic_properties(2, 2, props)
            self.assertEqual(ws.get_cell_phonetic_properties(2, 2).type, 3)

    def test_only_stated_has_a_default(self) -> None:
        for f in dataclasses.fields(formulon.PhoneticProperties):
            if f.name == "stated":
                self.assertIsNot(f.default, dataclasses.MISSING, f.name)
            else:
                self.assertIs(f.default, dataclasses.MISSING, f.name)

    def test_old_keyword_form_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError):
                wb.sheet(0).set_cell_phonetic_properties(0, 0, font_index=0, type=1, alignment=1)  # type: ignore[call-overload]


class ChartInputTests(unittest.TestCase):
    def test_add_chart_takes_an_insert_record(self) -> None:
        with Workbook.create_default() as wb:
            _grid(wb.sheet(0))
            chart = wb.sheet(0).add_chart(
                formulon.ChartInput(type=ChartPlotType.BAR, range="Sheet1!A1:C4", bar_direction=ChartBarDirection.BAR)
            )
            plot = chart.get_properties().plots[0]
            self.assertEqual(plot.type, ChartPlotType.BAR)
            self.assertEqual(plot.bar_direction, ChartBarDirection.BAR)

    def test_insert_range_accepts_a_sheet_rect(self) -> None:
        with Workbook.create_default() as wb:
            _grid(wb.sheet(0))
            a = wb.sheet(0).add_chart(
                formulon.ChartInput(type=ChartPlotType.LINE, range=SheetRect(0, CellRect(0, 0, 3, 2)))
            )
            b = wb.sheet(0).add_chart(formulon.ChartInput(type=ChartPlotType.LINE, range="Sheet1!A1:C4"))
            self.assertEqual(a.get_properties().source, b.get_properties().source)

    def test_insert_legend_defaults_to_bottom(self) -> None:
        self.assertEqual(
            formulon.ChartInput(type=ChartPlotType.BAR, range="A1:B2").legend, formulon.ChartLegendPosition.BOTTOM
        )

    def test_old_positional_kind_form_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            _grid(wb.sheet(0))
            with self.assertRaises(TypeError):
                wb.sheet(0).add_chart(0, "Sheet1!A1:C4")  # type: ignore[call-overload]

    def test_set_source_takes_the_record_the_getter_returns(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            source = chart.get_properties().source
            self.assertIsInstance(source.range, SheetRect)
            chart.set_source(source)
            self.assertEqual(chart.get_properties().source, source)

    def test_set_source_takes_an_input_record(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            chart.set_source(formulon.ChartSourceInput(range="Sheet1!A1:B4"))
            self.assertEqual(chart.get_properties().source.range, SheetRect(0, CellRect(0, 0, 3, 1)))
            chart.set_source(formulon.ChartSourceInput(range=SheetRect(0, CellRect(0, 0, 3, 2))))
            self.assertEqual(chart.get_properties().source.range, SheetRect(0, CellRect(0, 0, 3, 2)))

    def test_set_source_refuses_the_old_keyword_form(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            with self.assertRaises(TypeError):
                chart.set_source("Sheet1!A1:B4", direction=formulon.ChartSeriesDirection.AUTO)  # type: ignore[call-overload]

    def test_set_type_takes_a_plot_type_and_bar_direction(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            chart.set_type(0, ChartPlotType.BAR, bar_direction=ChartBarDirection.BAR)
            plot = chart.get_properties().plots[0]
            self.assertEqual((plot.type, plot.bar_direction), (ChartPlotType.BAR, ChartBarDirection.BAR))
            chart.set_type(0, plot.type, bar_direction=plot.bar_direction, grouping=plot.grouping)
            chart.set_type(0, ChartPlotType.LINE)
            self.assertEqual(chart.get_properties().plots[0].type, ChartPlotType.LINE)

    def test_set_type_refuses_an_unwritable_type(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            with self.assertRaises(FormulonError):
                chart.set_type(0, ChartPlotType.STOCK)
            with self.assertRaises(TypeError):
                chart.set_type(0, ChartPlotType.LINE, bar_direction=ChartBarDirection.BAR)

    def test_insert_refuses_a_bar_direction_on_a_non_bar_type(self) -> None:
        with Workbook.create_default() as wb:
            _grid(wb.sheet(0))
            with self.assertRaises(TypeError):
                wb.sheet(0).add_chart(
                    formulon.ChartInput(
                        type=ChartPlotType.LINE, range="Sheet1!A1:C4", bar_direction=ChartBarDirection.BAR
                    )
                )
            self.assertEqual(wb.sheet(0).list_charts(), [])

    def test_the_retired_insert_kind_enum_is_gone(self) -> None:
        self.assertFalse(hasattr(formulon, "ChartInsertKind"))


class PivotInputTests(unittest.TestCase):
    def test_worksheet_source_takes_the_record_it_returns(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            source = cache.get_worksheet_source()
            self.assertIsInstance(source.range, SheetRect)
            self.assertFalse(hasattr(source, "ref"))
            self.assertFalse(hasattr(source, "sheet"))
            cache.set_worksheet_source(source)
            self.assertEqual(cache.get_worksheet_source(), source)

    def test_worksheet_source_resolves_the_three_range_spellings(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            expected = SheetRect(0, CellRect(0, 0, 3, 2))
            for given in (
                formulon.PivotWorksheetSourceInput(range="A1:C4", sheet="Sheet1"),
                formulon.PivotWorksheetSourceInput(range="Sheet1!A1:C4"),
                formulon.PivotWorksheetSourceInput(range=expected),
            ):
                cache.set_worksheet_source(given)
                self.assertEqual(cache.get_worksheet_source().range, expected)

    def test_worksheet_source_range_without_a_sheet_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            before = cache.get_worksheet_source()
            with self.assertRaises(formulon.InvalidArgumentError) as caught:
                cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(range="A1:C10"))
            self.assertEqual(caught.exception.message, "PivotCache.set_worksheet_source source.range must name a sheet")
            self.assertEqual(caught.exception.context, 'source.range="A1:C10"')
            self.assertEqual(cache.get_worksheet_source(), before)

    def test_worksheet_source_range_follows_a_name_and_reads_none_once_it_is_deleted(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            self.assertEqual(cache.get_worksheet_source_range(), SheetRect(0, CellRect(0, 0, 3, 2)))
            wb.set_defined_name(formulon.DefinedNameInput(name="Src", formula="=Sheet1!$A$1:$C$3"))
            cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(name="Src"))
            self.assertEqual(cache.get_worksheet_source_range(), SheetRect(0, CellRect(0, 0, 2, 2)))
            self.assertIsNone(cache.get_worksheet_source().range)
            wb.remove_defined_name("Src")
            self.assertIsNone(cache.get_worksheet_source_range())
            self.assertEqual(cache.get_worksheet_source().name, "Src")
            cache.set_worksheet_source(None)
            self.assertIsNone(cache.get_worksheet_source_range())

    def test_worksheet_source_with_a_disagreeing_sheet_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            wb.add_sheet("Other")
            with self.assertRaises(FormulonError):
                cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(range="Sheet1!A1:C4", sheet="Other"))

    def test_worksheet_source_none_clears(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            cache.set_worksheet_source(None)
            self.assertIsNone(cache.get_worksheet_source())

    def test_worksheet_source_refuses_the_old_keyword_form(self) -> None:
        with Workbook.create_default() as wb:
            cache = _pivot_cache(wb)
            with self.assertRaises(TypeError):
                cache.set_worksheet_source(ref="A1:C4", sheet="Sheet1")  # type: ignore[call-overload]

    def test_date_group_setter_takes_a_group_record(self) -> None:
        with Workbook.create_default() as wb:
            sheet = wb.sheet(0)
            cache = wb.add_pivot_cache()
            cache.add_field("When")
            cache.add_field("Amount")
            for day in (datetime.date(2024, 1, 5), datetime.date(2024, 3, 9)):
                record = cache.add_record()
                cache.set_record_value(record, 0, day)
                cache.set_record_value(record, 1, 1.0)
            pivot = sheet.pivot(
                sheet.add_pivot(PivotInput(name="P", cache_id=cache.cache_id, anchor=CellAddress(0, 4)))
            )
            pivot.set_field_axis("When", PivotAxis.ROW)
            pivot.set_field_date_group(
                0,
                formulon.PivotDateGroupInput(
                    periods=formulon.PivotDatePeriod.MONTHS,
                    start=datetime.date(2024, 1, 1),
                    end=datetime.date(2024, 12, 31),
                ),
            )
            group = pivot.get_field_date_group(0)
            assert group is not None
            self.assertTrue(group.periods & formulon.PivotDatePeriod.MONTHS)
            with self.assertRaises(TypeError):
                pivot.set_field_date_group(0, periods=formulon.PivotDatePeriod.YEARS)  # type: ignore[call-overload]

    def _date_group_pivot(self, wb: Workbook):
        sheet = wb.sheet(0)
        cache = wb.add_pivot_cache()
        cache.add_field("When")
        cache.add_field("Amount")
        for day in (datetime.date(2024, 1, 5), datetime.date(2024, 3, 9)):
            record = cache.add_record()
            cache.set_record_value(record, 0, day)
            cache.set_record_value(record, 1, 1.0)
        pivot = sheet.pivot(sheet.add_pivot(PivotInput(name="P", cache_id=cache.cache_id, anchor=CellAddress(0, 4))))
        pivot.set_field_axis("When", PivotAxis.ROW)
        return pivot

    def test_date_group_read_record_is_written_back_unchanged(self) -> None:
        with Workbook.create_default() as wb:
            pivot = self._date_group_pivot(wb)
            for group in (
                formulon.PivotDateGroupInput(periods=formulon.PivotDatePeriod.MONTHS),
                formulon.PivotDateGroupInput(
                    periods=formulon.PivotDatePeriod.MONTHS,
                    start=datetime.datetime(2024, 1, 1, 13, 45, 30),
                    end=datetime.datetime(2024, 12, 31, 6, 7, 8),
                ),
            ):
                pivot.set_field_date_group(0, group)
                read = pivot.get_field_date_group(0)
                assert read is not None
                pivot.set_field_date_group(0, read)
                self.assertEqual(pivot.get_field_date_group(0), read)

    def test_date_group_bounds_are_the_stored_civil_fields(self) -> None:
        with Workbook.create_default() as wb:
            pivot = self._date_group_pivot(wb)
            pivot.set_field_date_group(
                0,
                formulon.PivotDateGroupInput(
                    periods=formulon.PivotDatePeriod.MONTHS,
                    start=datetime.datetime(2024, 1, 1, 13, 45, 30),
                    end=datetime.datetime(2024, 12, 31, 6, 7, 8),
                ),
            )
            read = pivot.get_field_date_group(0)
            assert read is not None
            self.assertEqual(read.start, datetime.datetime(2024, 1, 1, 13, 45, 30))
            self.assertEqual(read.end, datetime.datetime(2024, 12, 31, 6, 7, 8))
            self.assertFalse(read.auto_start or read.auto_end)

    def test_date_group_auto_flag_true_ignores_the_stored_bound(self) -> None:
        with Workbook.create_default() as wb:
            pivot = self._date_group_pivot(wb)
            pivot.set_field_date_group(0, formulon.PivotDateGroupInput(periods=formulon.PivotDatePeriod.MONTHS))
            auto = pivot.get_field_date_group(0)
            assert auto is not None
            self.assertTrue(auto.auto_start and auto.auto_end)
            stale = dataclasses.replace(auto, start=datetime.datetime(1999, 1, 1), end=datetime.datetime(2999, 1, 1))
            pivot.set_field_date_group(0, stale)
            self.assertEqual(pivot.get_field_date_group(0), auto)

    def test_date_group_explicit_false_auto_flag_requires_its_bound(self) -> None:
        with Workbook.create_default() as wb:
            pivot = self._date_group_pivot(wb)
            for name in ("start", "end"):
                fields = {
                    "periods": formulon.PivotDatePeriod.MONTHS,
                    "calendar": formulon.PivotCalendar.GREGORIAN,
                    "interval_days": 1,
                    "start": datetime.datetime(2024, 1, 1),
                    "end": datetime.datetime(2024, 12, 31),
                    "auto_start": False,
                    "auto_end": False,
                }
                fields[name] = None
                with self.assertRaises(TypeError) as raised:
                    pivot.set_field_date_group(0, formulon.PivotDateGroup(**fields))  # type: ignore[arg-type]
                self.assertIn(f"Pivot.set_field_date_group group.{name} is required", str(raised.exception))
            self.assertIsNone(pivot.get_field_date_group(0))

    def test_date_group_setter_refuses_a_foreign_record_and_a_non_date_field(self) -> None:
        with Workbook.create_default() as wb:
            pivot = self._date_group_pivot(wb)
            with self.assertRaises(TypeError) as raised:
                pivot.set_field_date_group(0, formulon.PivotNumericGroupInput(interval=1))  # type: ignore[arg-type]
            self.assertIn("a PivotDateGroup or None", str(raised.exception))
            self.assertNotIn("null", str(raised.exception))
        with Workbook.create_default() as wb:
            sheet = wb.sheet(0)
            cache = wb.add_pivot_cache()
            cache.add_field("Region")
            for region in ("East", "West"):
                cache.set_record_value(cache.add_record(), 0, region)
            pivot = sheet.pivot(
                sheet.add_pivot(PivotInput(name="P", cache_id=cache.cache_id, anchor=CellAddress(0, 4)))
            )
            with self.assertRaises(formulon.FormulonError) as err:
                pivot.set_field_date_group(0, formulon.PivotDateGroupInput(periods=formulon.PivotDatePeriod.YEARS))
            self.assertEqual(err.exception.code, formulon.StatusCode.PRECONDITION_FAILED)
        with Workbook.create_default() as wb:
            sheet = wb.sheet(0)
            cache = wb.add_pivot_cache()
            cache.add_field("Serial")
            for serial in (45292.0, 45323.0):
                cache.set_record_value(cache.add_record(), 0, serial)
            pivot = sheet.pivot(
                sheet.add_pivot(PivotInput(name="P", cache_id=cache.cache_id, anchor=CellAddress(0, 4)))
            )
            with self.assertRaises(formulon.FormulonError) as err:
                pivot.set_field_date_group(0, formulon.PivotDateGroupInput(periods=formulon.PivotDatePeriod.YEARS))
            self.assertEqual(err.exception.code, formulon.StatusCode.PRECONDITION_FAILED)

    def test_date_group_days_interval_runs_from_1_to_32767(self) -> None:
        days = formulon.PivotDatePeriod.DAYS
        with Workbook.create_default() as wb:
            pivot = self._date_group_pivot(wb)
            for interval in (0, 32768, 65536, 2147483647):
                with self.assertRaises(formulon.FormulonError) as err:
                    pivot.set_field_date_group(0, formulon.PivotDateGroupInput(periods=days, interval_days=interval))
                self.assertEqual(err.exception.code, formulon.StatusCode.INVALID_ARGUMENT, interval)
            self.assertIsNone(pivot.get_field_date_group(0))
            pivot.set_field_date_group(0, formulon.PivotDateGroupInput(periods=days, interval_days=32767))
            read = pivot.get_field_date_group(0)
            assert read is not None
            self.assertEqual(read.interval_days, 32767)

    def test_date_group_record_defaults(self) -> None:
        group = formulon.PivotDateGroupInput(periods=formulon.PivotDatePeriod.YEARS)
        self.assertEqual(group.calendar, formulon.PivotCalendar.GREGORIAN)
        self.assertEqual(group.interval_days, 1)
        self.assertIsNone(group.start)
        self.assertIsNone(group.end)

    def test_filter_records_are_keyword_only(self) -> None:
        for cls in (formulon.PivotFilterInput, formulon.PivotFilter):
            with self.assertRaises(TypeError):
                cls("Product", PivotFilterKind.LABEL_EQUAL)  # type: ignore[call-arg]
        built = formulon.PivotFilterInput(field_index="Product", kind=PivotFilterKind.LABEL_EQUAL)
        self.assertEqual(built.field_index, "Product")

    def test_column_patch_takes_the_column_record(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            table = ws.add_table(TableInput(range="A1:C4", name="T"))
            table.update(
                columns=[
                    formulon.TableColumnPatch(),
                    formulon.TableColumnPatch(totals_row_function=formulon.TableTotalsRowFunction.SUM),
                ]
            )
            column = table.get_properties().columns[1]
            self.assertEqual(column.totals_row_function, formulon.TableTotalsRowFunction.SUM)
            table.update(columns=[formulon.TableColumnPatch(), formulon.TableColumnPatch(), column])
            self.assertEqual(table.get_properties().columns[2].totals_row_function, formulon.TableTotalsRowFunction.SUM)

    def test_column_patch_refuses_the_old_key(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            table = ws.add_table(TableInput(range="A1:C4", name="T"))
            with self.assertRaises(TypeError):
                table.update(columns=[{"function": formulon.TableTotalsRowFunction.SUM}])  # type: ignore[list-item]

    def test_a_column_name_that_is_not_a_string_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            with self.assertRaises(TypeError) as raised:
                ws.add_table(TableInput(range="A1:B3", name="T", columns=["Key", 2]))  # type: ignore[list-item]
            self.assertIn("input.columns[1] must be a string", str(raised.exception))
            self.assertEqual(ws.list_tables(), [])


class SheetRecordInputTests(unittest.TestCase):
    def test_selection_takes_the_record_the_getter_returns(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_selection(formulon.SheetSelectionInput("C3", "A1:D5"))
            got = ws.get_selection()
            self.assertEqual(got.active, CellAddress(2, 2))
            self.assertEqual(got.ranges, [CellRect(0, 0, 4, 3)])
            ws.set_selection(formulon.SheetSelectionInput(CellAddress(1, 1), ["B2:C3"]))
            ws.set_selection(got)
            self.assertEqual(ws.get_selection(), got)
            with self.assertRaises(TypeError):
                ws.set_selection(active_row=1, active_col=1, ranges="B2:C3")  # type: ignore[call-overload]

    def test_auto_filter_input_takes_a_string_range(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            ws.set_auto_filter(formulon.AutoFilterInput("A1:C4"))
            self.assertEqual(ws.get_auto_filter().range, CellRect(0, 0, 3, 2))
            ws.set_auto_filter(ws.get_auto_filter())
            self.assertEqual(ws.get_auto_filter().range, CellRect(0, 0, 3, 2))

    def test_table_auto_filter_takes_the_input_record(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            table = ws.add_table(TableInput(range="A1:C4", name="T"))
            table.set_auto_filter(formulon.AutoFilterInput("A1:C4"))
            self.assertIsNotNone(table.get_auto_filter())

    def test_sparkline_group_input_takes_string_sources(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            group_id = ws.add_sparkline_group(
                formulon.SparklineGroupInput(sparklines=[formulon.SparklineInput("Sheet1!B2:C2", "E1")])
            )
            group = ws.list_sparkline_groups()[0]
            self.assertEqual(group.id, group_id)
            spark = group.sparklines[0]
            self.assertEqual(spark.source, SheetRect(0, CellRect(1, 1, 1, 2)))
            self.assertEqual(spark.location, CellAddress(0, 4))
            ws.add_sparkline_group(group)

    def test_a_read_validation_id_of_any_shape_is_ignored_on_add(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            first = ws.add_validation(
                formulon.DataValidationInput(
                    type=formulon.ValidationType.WHOLE, ranges="A1:A3", formula1="1", formula2="5"
                )
            )
            read = ws.list_validations()[0]
            added = [ws.add_validation(dataclasses.replace(read, id=bad)) for bad in ("", "not-a-guid", first)]
            self.assertEqual(len({first, *added}), 4)
            self.assertEqual(len(ws.list_validations()), 4)

    def test_a_read_sparkline_group_id_of_any_shape_is_ignored_on_add(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            _grid(ws)
            first = ws.add_sparkline_group(
                formulon.SparklineGroupInput(sparklines=[formulon.SparklineInput("Sheet1!B2:C2", "E1")])
            )
            read = ws.list_sparkline_groups()[0]
            added = [ws.add_sparkline_group(dataclasses.replace(read, id=bad)) for bad in ("", "not-a-guid", first)]
            self.assertEqual(len({first, *added}), 4)
            self.assertEqual(len(ws.list_sparkline_groups()), 4)

    def test_sparkline_group_date_axis_is_a_range(self) -> None:
        group = formulon.SparklineGroupInput(date_axis_range="Sheet1!A2:C2")
        self.assertEqual(group.date_axis_range, "Sheet1!A2:C2")
        self.assertFalse(hasattr(formulon.SparklineGroup(), "date_axis_ref"))

    def test_protected_range_input_takes_a_string(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_protected_range(formulon.ProtectedRangeInput(name="p", ranges="A1:B2"))
            read = ws.list_protected_ranges()[0]
            self.assertEqual(read.ranges, [CellRect(0, 0, 1, 1)])
            ws.add_protected_range(dataclasses.replace(read, name="q"))
            self.assertEqual(len(ws.list_protected_ranges()), 2)

    def test_update_protected_range_takes_a_string(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_protected_range(formulon.ProtectedRangeInput(name="p", ranges="A1:B2"))
            ws.update_protected_range(0, ranges=["B2"])
            self.assertEqual(ws.list_protected_ranges()[0].ranges, [CellRect(1, 1, 1, 1)])

    def test_array_formula_takes_an_a1_range(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_array_formula(formulon.ArrayFormula(range="A5:A6", formula="=SEQUENCE(2)"))
            read = ws.get_array_formula("A5")
            self.assertEqual(read.range, CellRect(4, 0, 5, 0))
            ws.set_array_formula(read)
            self.assertFalse(hasattr(read, "rect"))

    def test_every_array_block_cell_reads_the_formula_and_no_spill(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_array_formula(formulon.ArrayFormula(range="E1:E3", formula="=A1:A3*2"))
            for a1 in ("E1", "E2", "E3"):
                self.assertEqual(ws.get_formula(a1), "=A1:A3*2", a1)
                self.assertIsNone(ws.get_spill(a1), a1)
            self.assertEqual([c.formula for c in ws.list_cells("E1:E3")], ["=A1:A3*2"] * 3)
            ws.set_formula("G1", "=SEQUENCE(2)")
            self.assertIsNone(ws.get_formula("G2"))

    def test_print_titles_take_span_strings(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_print_titles(formulon.PrintTitlesInput(rows="1:2", columns="A:B"))
            read = ws.get_print_titles()
            self.assertEqual((read.rows.first, read.rows.last), (0, 1))
            self.assertEqual((read.columns.first, read.columns.last), (0, 1))
            ws.set_print_titles(read)
            self.assertEqual(ws.get_print_titles(), read)
            with self.assertRaises(FormulonError):
                ws.set_print_titles(formulon.PrintTitlesInput(rows="A:B", columns=None))

    def test_data_table_input_cell_takes_a_cell_address(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_data_table(formulon.DataTableInput(range="B2:D6", row_input=CellAddress(0, 0)))
            table = ws.get_data_table("B2")
            self.assertEqual(table.range, CellRect(1, 1, 5, 3))
            ws.add_data_table(formulon.DataTableInput(range="F2:H6", row_input=table.row_input))

    def test_comment_author_is_keyword_only_and_optional(self) -> None:
        self.assertIsNone(formulon.Comment("check this").author)
        self.assertEqual(formulon.Comment("check this", author="ann").author, "ann")
        with self.assertRaises(TypeError):
            formulon.Comment("ann", "check this")  # type: ignore[misc]
        with self.assertRaises(TypeError):
            formulon.Comment("check this", "ann")  # type: ignore[misc]

    def test_comment_round_trips_through_the_setter(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_comment("B2", formulon.Comment("check this"))
            self.assertEqual(ws.get_comment("B2"), formulon.Comment(text="check this"))
            ws.set_comment("C3", ws.get_comment("B2"))
            self.assertEqual(ws.get_comment("C3").text, "check this")
            self.assertIsNone(ws.get_comment("C3").author)

    def test_workbook_protection_input_defaults_and_union(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_workbook_protection(formulon.WorkbookProtectionInput(lock_structure=True))
            read = wb.get_workbook_protection()
            self.assertTrue(read.lock_structure)
            self.assertFalse(read.lock_windows)
            wb.set_workbook_protection(None)
            wb.set_workbook_protection(read)
            self.assertEqual(wb.get_workbook_protection(), read)


class ThemeInputTests(unittest.TestCase):
    def test_theme_fonts_have_no_defaults(self) -> None:
        with self.assertRaises(TypeError):
            formulon.ThemeFonts(major_latin="X")  # type: ignore[call-arg]
        for f in dataclasses.fields(formulon.ThemeFonts):
            self.assertIs(f.default, dataclasses.MISSING, f.name)
            self.assertIs(f.default_factory, dataclasses.MISSING, f.name)

    def test_theme_fonts_round_trip(self) -> None:
        with Workbook.create_default() as wb:
            fonts = wb.get_theme_fonts()
            wb.set_theme_fonts(fonts)
            self.assertEqual(wb.get_theme_fonts(), fonts)
            wb.set_theme_fonts(formulon.ThemeFonts("A", "B", "C", "D"))
            self.assertEqual(wb.get_theme_fonts(), formulon.ThemeFonts("A", "B", "C", "D"))

    def test_theme_colors_take_the_record_the_getter_returns(self) -> None:
        with Workbook.create_default() as wb:
            colors = list(wb.get_theme_colors().colors)
            colors[4] = "#123456"
            wb.set_theme_colors(formulon.ThemeColorsInput(colors=colors))
            read = wb.get_theme_colors()
            self.assertEqual(read.colors[4], formulon.Color(kind=formulon.ColorKind.RGB, argb=0xFF123456))
            wb.set_theme_colors(read)
            self.assertEqual(wb.get_theme_colors().colors, read.colors)
            with self.assertRaises(TypeError):
                wb.set_theme_colors(colors=colors)  # type: ignore[call-overload]

    def test_theme_script_font_takes_the_record_the_getter_returns(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_theme_script_font(
                formulon.ThemeScriptFont(scheme=FontScheme.MAJOR, script="Jpan", typeface="Meiryo")
            )
            read = wb.get_theme_script_font(scheme=FontScheme.MAJOR, script="Jpan")
            self.assertEqual(read.typeface, "Meiryo")
            wb.set_theme_script_font(dataclasses.replace(read, script="Hang"))
            self.assertEqual(wb.get_theme_script_font(scheme=FontScheme.MAJOR, script="Hang").typeface, "Meiryo")
            with self.assertRaises(TypeError):
                wb.set_theme_script_font(scheme=FontScheme.MAJOR, script="Jpan", typeface="X")  # type: ignore[call-overload]


class HandleConstructorTests(unittest.TestCase):
    def test_handles_cannot_be_constructed_directly(self) -> None:
        with Workbook.create_default() as wb:
            _grid(wb.sheet(0))
            with self.assertRaises(TypeError):
                formulon.Sheet(wb, 0, "X")  # type: ignore[call-arg]
            with self.assertRaises(TypeError):
                formulon.Table(wb, 0)  # type: ignore[call-arg]
            with self.assertRaises(TypeError):
                formulon.Pivot(wb.sheet(0), 0)  # type: ignore[call-arg]
            with self.assertRaises(TypeError):
                formulon.PivotCache(wb, 0)  # type: ignore[call-arg]

    def test_handle_accessors_still_work(self) -> None:
        with Workbook.create_default() as wb:
            self.assertIs(wb[0], wb.sheet(0))
            self.assertIsInstance(wb.sheet(0), formulon.Sheet)
            chart = _chart(wb)
            self.assertIsInstance(chart, formulon.Chart)
            with self.assertRaises(TypeError):
                formulon.Chart(wb.sheet(0), chart.object_id, formulon.DrawingObjectKind.CHART)  # type: ignore[call-arg]


class MissingRequiredMemberTests(unittest.TestCase):
    """``None`` on a required member is refused by the binding, before the engine sees it."""

    def assert_refused(self, call: Callable[[], Any], message: str) -> None:
        with self.assertRaises(TypeError) as caught:
            call()
        self.assertIs(type(caught.exception), TypeError)
        self.assertEqual(str(caught.exception), message)

    def test_a_table_or_pivot_name(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            cache = _pivot_cache(wb)
            self.assert_refused(
                lambda: ws.add_table(TableInput(range="A1:C4", name=None)),  # type: ignore[arg-type]
                "Sheet.add_table input.name is required",
            )
            self.assert_refused(
                lambda: ws.add_pivot(PivotInput(name=None, cache_id=cache.cache_id, anchor="E1")),  # type: ignore[arg-type]
                "Sheet.add_pivot input.name is required",
            )

    def test_a_defined_name_member(self) -> None:
        with Workbook.create_default() as wb:
            records = (
                ("name", formulon.DefinedNameInput(name=None, formula="1")),  # type: ignore[arg-type]
                ("formula", formulon.DefinedNameInput(name="Rate", formula=None)),  # type: ignore[arg-type]
            )
            for member, record in records:
                self.assert_refused(
                    lambda record=record: wb.set_defined_name(record),
                    f"Workbook.set_defined_name defined_name.{member} is required",
                )
                self.assert_refused(
                    lambda record=record: wb.resolve_defined_name_key(record),
                    f"Workbook.resolve_defined_name_key defined_name.{member} is required",
                )

    def test_cell_picture_bytes(self) -> None:
        with Workbook.create_default() as wb:
            picture = formulon.CellPictureInput(bytes=None)  # type: ignore[arg-type]
            self.assert_refused(
                lambda: wb.sheet(0).set_cell_picture("A1", picture),
                "Sheet.set_cell_picture picture.bytes is required",
            )

    def test_cell_text(self) -> None:
        with Workbook.create_default() as wb:
            self.assert_refused(
                lambda: wb.sheet(0).set_text("A1", None),  # type: ignore[arg-type]
                "Sheet.set_text value must be a string",
            )
