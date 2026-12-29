"""Refusals the bindings share: the exception class, the parameter name and the ``[i]`` path of an element."""

from __future__ import annotations

import array
import dataclasses
import io
import struct
import unittest
import zipfile
import zlib
from typing import Any, Callable

from formulon import (
    CalcMode,
    CellPictureInput,
    CellRect,
    CfExpressionRuleInput,
    ChartBarDirection,
    ChartFilter,
    ChartInput,
    ChartLegend,
    ChartLegendPosition,
    ChartMarkerSymbol,
    ChartPlotType,
    ChartSeriesInput,
    DataValidationInput,
    ErrorCode,
    ExcelError,
    HostFunctionInput,
    HostFunctionMode,
    IndexOutOfRangeError,
    InvalidArgumentError,
    NotFoundError,
    ParsedReference,
    PivotAggregation,
    PivotAxis,
    PivotInput,
    PivotWorksheetSourceInput,
    ProtectedRangeInput,
    ShapeInput,
    SheetSelectionInput,
    SlicerInput,
    TableInput,
    TableStyle,
    ValidationType,
    Value,
    ValueKind,
    Workbook,
    get_image_info,
)


def _text(error: BaseException) -> str:
    """The message of a failure without the ``[CODE_NAME]`` decoration ``str()`` adds."""
    message = getattr(error, "message", None)
    return message if isinstance(message, str) else str(error)


def _raised(expected: type, call: Callable[[], Any]) -> str:
    """The message of the ``expected`` failure ``call`` raises; any other outcome fails."""
    try:
        call()
    except expected as error:
        if type(error) is not expected:
            raise AssertionError(f"{type(error).__name__} raised instead of {expected.__name__}") from error
        return _text(error)
    raise AssertionError(f"{expected.__name__} was not raised")


def _chart(wb: Workbook) -> Any:
    """A bar chart over a small A1:C4 block on the first sheet."""
    ws = wb.sheet(0)
    ws.set_values("A1", [["Name", "North", "South"], ["a", 1, 2], ["b", 3, 4], ["c", 5, 6]])
    return ws.add_chart(ChartInput(type=ChartPlotType.BAR, range="Sheet1!A1:C4"))


def _line_chart(wb: Workbook) -> Any:
    """:func:`_chart` inserted as a line chart, so each series stores its own marker element."""
    ws = wb.sheet(0)
    ws.set_values("A1", [["Name", "North", "South"], ["a", 1, 2], ["b", 3, 4], ["c", 5, 6]])
    return ws.add_chart(ChartInput(type=ChartPlotType.LINE, range="Sheet1!A1:C4"))


class FiniteNumberTests(unittest.TestCase):
    def test_an_integer_too_large_for_a_float_is_a_value_error(self) -> None:
        with Workbook.create_default() as wb:
            spec = ShapeInput(preset_geometry="rect", rotation_deg=10**400)
            self.assertEqual(
                _raised(ValueError, lambda: wb.sheet(0).add_shape(spec)),
                "Sheet.add_shape spec.rotation_deg must be finite",
            )


class ChartTypeTests(unittest.TestCase):
    def test_the_type_is_checked_before_the_bar_direction(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            self.assertEqual(
                _raised(TypeError, lambda: chart.set_type(0, "x", bar_direction=ChartBarDirection.BAR)),
                "Chart.set_type type must be an integer",
            )

    def test_a_bar_direction_on_another_type_names_the_bar_type(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            rows = (
                (
                    "Chart.set_type bar_direction applies to the BAR type only",
                    lambda: chart.set_type(0, ChartPlotType.LINE, bar_direction=ChartBarDirection.BAR),
                ),
                (
                    "Sheet.add_chart input.bar_direction applies to the BAR type only",
                    lambda: wb.sheet(0).add_chart(
                        ChartInput(type=ChartPlotType.LINE, range="Sheet1!A1:C4", bar_direction=ChartBarDirection.BAR)
                    ),
                ),
            )
            for expected, call in rows:
                with self.subTest(expected=expected):
                    self.assertEqual(_raised(TypeError, call), expected)


class ChartFilterTests(unittest.TestCase):
    def test_a_none_list_hides_nothing(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            chart.set_filter(ChartFilter(hidden_series=[1], hidden_categories=[2]))
            chart.set_filter(ChartFilter(hidden_series=None, hidden_categories=[0]))  # type: ignore[arg-type]
            self.assertEqual(chart.get_properties().filter, ChartFilter(hidden_series=[], hidden_categories=[0]))
            chart.set_filter(ChartFilter(hidden_series=[1], hidden_categories=None))  # type: ignore[arg-type]
            self.assertEqual(chart.get_properties().filter, ChartFilter(hidden_series=[1], hidden_categories=[]))


class IdArrayTests(unittest.TestCase):
    def test_an_element_is_named_by_its_index_and_a_non_sequence_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            entries: Any = [0, "x"]
            legend = ChartLegend(position=ChartLegendPosition.RIGHT, overlay=False, hidden_entries=entries)
            rows = (
                ("Chart.set_legend legend.hidden_entries[1] must be an integer", lambda: chart.set_legend(legend)),
                (
                    "Chart.update_legend hidden_entries must be a sequence",
                    lambda: chart.update_legend(hidden_entries=5),  # type: ignore[arg-type]
                ),
                (
                    "Chart.set_filter filter.hidden_categories must be a sequence",
                    lambda: chart.set_filter(ChartFilter(hidden_categories={1})),  # type: ignore[arg-type]
                ),
            )
            for expected, call in rows:
                with self.subTest(expected=expected):
                    self.assertEqual(_raised(TypeError, call), expected)


class ChartAxisTests(unittest.TestCase):
    def test_an_axis_id_outside_the_id_range_names_no_axis(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            for axis in (-1, 2**32, 2**64):
                with self.subTest(axis=axis):
                    self.assertEqual(
                        _raised(NotFoundError, lambda axis=axis: chart.update_axis(axis, visible=True)),
                        "Chart.update_axis axis names no axis; address an axis by its kind",
                    )


class SlicerColumnTests(unittest.TestCase):
    def test_a_column_position_out_of_range_names_the_column_parameter(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Qty"], ["Apple", 3]])
            table = ws.add_table(TableInput(range="A1:B2", name="Sales"))
            for column in (-1, 2**32):
                with self.subTest(column=column):
                    call = lambda column=column: ws.add_slicer(table, column, SlicerInput())  # noqa: E731
                    self.assertEqual(
                        _raised(IndexOutOfRangeError, call),
                        f"Sheet.add_slicer column {column} is out of range",
                    )


class PivotSubtotalFunctionTests(unittest.TestCase):
    @staticmethod
    def _pivot(wb: Workbook) -> Any:
        ws = wb.sheet(0)
        ws.set_values("A1", [["Region", "Amount"], ["East", 10], ["West", 30]])
        cache = wb.add_pivot_cache()
        cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:B3", sheet="Sheet1"))
        cache.add_field("Region")
        cache.add_field("Amount")
        for region, amount in (("East", 10.0), ("West", 30.0)):
            record = cache.add_record()
            cache.set_record_value(record, 0, region)
            cache.set_record_value(record, 1, amount)
        pivot = ws.add_pivot(PivotInput(name="P", cache_id=cache, anchor="E1"))
        pivot.set_field_axis("Region", PivotAxis.ROW)
        pivot.set_field_axis("Amount", PivotAxis.VALUE)
        return pivot

    def test_an_element_is_named_by_its_index_and_a_set_or_dict_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            pivot = self._pivot(wb)
            label = "Pivot.set_field_subtotal_functions aggregations"
            rows = (
                (f"{label}[1] must be an integer", [PivotAggregation.SUM, "x"]),
                (f"{label} must be a sequence", {PivotAggregation.SUM}),
                (f"{label} must be a sequence", {PivotAggregation.SUM: 1}),
                (f"{label} must be a sequence", 5),
            )
            for expected, aggregations in rows:
                with self.subTest(aggregations=aggregations):
                    self.assertEqual(
                        _raised(TypeError, lambda a=aggregations: pivot.set_field_subtotal_functions(0, a)), expected
                    )
            self.assertEqual(pivot.get_field(0).subtotal_functions, [])


class HostFunctionResultTests(unittest.TestCase):
    def test_an_emitted_grid_element_is_named_by_its_row_and_column(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            wb.set_calc_mode(CalcMode.MANUAL)
            calls: list = []
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM), lambda call: calls.append(call)
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            rows = (
                ("HostCall.emit value must be a cell value", object()),
                ("HostCall.emit value[1][0] must be a cell value", [[1], [object()]]),
            )
            for expected, value in rows:
                with self.subTest(expected=expected):
                    self.assertEqual(_raised(TypeError, lambda value=value: calls[0].emit(value)), expected)
            calls[0].end()

    def test_a_returned_grid_element_is_named_by_its_row_and_column(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: [[1, object()]])
            with self.assertLogs("formulon", level="ERROR") as captured:
                ws.set_formula("D5", "=HOSTTEST()")
                value = ws.get_value("D5")
            self.assertEqual(value, ExcelError(ErrorCode.VALUE))
            messages = [
                str(record.exc_info[1])
                for record in captured.records
                if record.exc_info and record.exc_info[0] is TypeError
            ]
            self.assertTrue(messages)
            self.assertEqual(set(messages), {"host function callback result[0][1] must be a cell value"})


class SetValuesOriginTests(unittest.TestCase):
    def test_an_origin_outside_the_grid_is_refused_for_an_empty_grid_too(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for values in ([], [[]], [[1]]):
                with self.subTest(values=values):
                    self.assertEqual(
                        _raised(InvalidArgumentError, lambda values=values: ws.set_values(-1, 0, values)),
                        "Sheet.set_values row -1 is outside the grid",
                    )
                    self.assertEqual(
                        _raised(InvalidArgumentError, lambda values=values: ws.set_values(0, 2**31, values)),
                        f"Sheet.set_values col {2**31} is outside the grid",
                    )
                    self.assertEqual(
                        _raised(InvalidArgumentError, lambda values=values: ws.set_values(1048576, 0, values)),
                        "Sheet.set_values row 1048576 is outside the grid",
                    )
                    self.assertEqual(
                        _raised(InvalidArgumentError, lambda values=values: ws.set_values(0, 16384, values)),
                        "Sheet.set_values col 16384 is outside the grid",
                    )
            self.assertEqual(
                _raised(InvalidArgumentError, lambda: ws.set_values(1048575, 0, [[1], [2]])),
                "Sheet.set_values values reaches past the last row or column",
            )
            ws.set_values(1048575, 16383, [])
            self.assertEqual(
                _raised(InvalidArgumentError, lambda: ws.set_values(-1, 0, 5)),  # type: ignore[call-overload]
                "Sheet.set_values row -1 is outside the grid",
            )
            self.assertEqual(
                _raised(TypeError, lambda: ws.set_values(0.5, 0, [])),  # type: ignore[call-overload]
                "Sheet.set_values row must be an integer",
            )


class ThreadedCommentCellTests(unittest.TestCase):
    def test_a_cell_outside_the_grid_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            rows = (
                ("row 1048576", (1048576, 0)),
                ("col 16384", (0, 16384)),
                ("row -1", (-1, 0)),
            )
            for name, cell in rows:
                with self.subTest(cell=cell):
                    self.assertEqual(
                        _raised(InvalidArgumentError, lambda cell=cell: ws.list_threaded_comments(*cell)),
                        f"Sheet.list_threaded_comments {name} is outside the grid",
                    )
            self.assertEqual(ws.list_threaded_comments(1048575, 16383), [])


class FormatReferenceTests(unittest.TestCase):
    def test_a_parsed_reference_member_is_named_under_range(self) -> None:
        with Workbook.create_default() as wb:
            self.assertEqual(wb.format_reference(ParsedReference(sheet_name=None, range=CellRect(0, 0, 0, 0))), "A1")
            bad_name = ParsedReference(sheet_name=5, range=CellRect(0, 0, 0, 0))  # type: ignore[arg-type]
            self.assertEqual(
                _raised(TypeError, lambda: wb.format_reference(bad_name)),
                "Workbook.format_reference range.sheet_name must be a string or None",
            )
            bad_rect = ParsedReference(sheet_name="S", range=CellRect(-1, 0, 0, 0))
            self.assertEqual(
                _raised(InvalidArgumentError, lambda: wb.format_reference(bad_rect)),
                "Workbook.format_reference range.range.first_row -1 is outside the grid",
            )


class CfFormulaAnchorTests(unittest.TestCase):
    def test_the_a1_anchor_is_named_anchor(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            self.assertEqual(
                _raised(TypeError, lambda: ws.evaluate_cf_formula("A1", 5, "=TRUE")),  # type: ignore[call-overload]
                "Sheet.evaluate_cf_formula anchor must be a string",
            )
            with self.assertRaises(InvalidArgumentError) as caught:
                ws.evaluate_cf_formula("A1", "A1:B2", "=TRUE")
            self.assertEqual(caught.exception.message, "Sheet.evaluate_cf_formula anchor must name one cell")
            self.assertEqual(caught.exception.context, 'anchor="A1:B2"')
            self.assertEqual(
                _raised(InvalidArgumentError, lambda: ws.evaluate_cf_formula("A1:B2", "A1", "=TRUE")),
                "Sheet.evaluate_cf_formula a1 must name one cell",
            )
            self.assertIs(ws.evaluate_cf_formula("A1", "A1", "=TRUE"), True)


class RemapRangeXfsTests(unittest.TestCase):
    def test_the_mapping_and_each_entry_are_checked_under_mapping(self) -> None:
        with Workbook.create_default() as wb:
            ox = wb.sheet(0).ooxml
            label = "SheetOoxml.remap_range_xfs mapping"
            rows = (
                (TypeError, f"{label} must be a mapping of XF index to XF index", [(0, 0)]),
                (TypeError, f"{label}[1][1] must be an integer", {0: 0, 1: "x"}),
                (IndexOutOfRangeError, f"{label}[0][0] -1 is out of range", {-1: 0}),
            )
            for expected_type, expected, mapping in rows:
                with self.subTest(expected=expected):
                    self.assertEqual(
                        _raised(expected_type, lambda mapping=mapping: ox.remap_range_xfs("A1", mapping)), expected
                    )


class SequenceArgumentTests(unittest.TestCase):
    """A set, dict, generator or bare string is refused where a sequence is taken."""

    def test_a_pivot_field_order_is_a_sequence(self) -> None:
        with Workbook.create_default() as wb:
            pivot = PivotSubtotalFunctionTests._pivot(wb)
            makers = (lambda: {0}, lambda: {0: 0}, lambda: (i for i in [0]), lambda: "Region")
            for axis in ("row", "column", "page"):
                setter = getattr(pivot, f"set_{axis}_field_order")
                expected = f"Pivot.set_{axis}_field_order fields must be a sequence"
                for make in makers:
                    with self.subTest(axis=axis, fields=make()):
                        self.assertEqual(_raised(TypeError, lambda s=setter, m=make: s(m())), expected)
            self.assertEqual(pivot.get_row_field_order(), [0])

    def test_ranges_are_a_sequence_or_one_a1_string(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_protected_range(ProtectedRangeInput(name="P", ranges="A1"))
            ws.add_validation(DataValidationInput(type=ValidationType.WHOLE, ranges="A1", formula1="1"))
            ws.add_cf_rule(CfExpressionRuleInput(ranges="A1", formula1="TRUE"))
            array = "must be an array or one A1 string"
            rows: Any = (
                (
                    f"Sheet.add_protected_range input.ranges {array}",
                    lambda r: ws.add_protected_range(ProtectedRangeInput(name="Q", ranges=r)),
                ),
                (f"Sheet.update_protected_range ranges {array}", lambda r: ws.update_protected_range("P", ranges=r)),
                (f"Sheet.update_validation ranges {array}", lambda r: ws.update_validation(0, ranges=r)),
                (
                    f"Sheet.set_selection selection.ranges {array}",
                    lambda r: ws.set_selection(SheetSelectionInput(active="A1", ranges=r)),
                ),
                (
                    f"Sheet.add_cf_rule rule.ranges {array}",
                    lambda r: ws.add_cf_rule(CfExpressionRuleInput(ranges=r, formula1="TRUE")),
                ),
                (f"Sheet.update_cf_rule ranges {array}", lambda r: ws.update_cf_rule(0, ranges=r)),
                (
                    "Sheet.add_validation validation.ranges must be a list or one A1 string",
                    lambda r: ws.add_validation(DataValidationInput(type=ValidationType.WHOLE, ranges=r, formula1="1")),
                ),
            )
            makers = (lambda: {"B2"}, lambda: (r for r in ["B2"]))
            for expected, call in rows:
                for make in makers:
                    with self.subTest(expected=expected, ranges=make()):
                        self.assertEqual(_raised(TypeError, lambda c=call, m=make: c(m())), expected)
            self.assertEqual(len(ws.list_protected_ranges()), 1)
            self.assertEqual(len(ws.list_validations()), 1)
            self.assertEqual(len(ws.list_cf_rules()), 1)


class ArrayValueTests(unittest.TestCase):
    def test_a_row_or_cell_refusal_names_its_position(self) -> None:
        one = Value(kind=ValueKind.NUMBER, number=1.0)
        rows = (
            (TypeError, [[one], "ab"], "Value.array[1] must be a sequence of Values"),
            (TypeError, [[one], 5], "Value.array[1] must be a sequence of Values"),
            (TypeError, [[one, one], [one, 2]], "Value.array[1][1] must be a scalar Value"),
            (ValueError, [[one], []], "Value.array must hold at least one non-empty row"),
        )
        for expected, cells, message in rows:
            with self.subTest(message=message):
                self.assertEqual(_raised(expected, lambda a=cells: Value(kind=ValueKind.ARRAY, array=a)), message)


class ChartRecordPatchTests(unittest.TestCase):
    """Chart marker and labels take a read record or a patch mapping."""

    def test_a_marker_or_labels_that_is_no_mapping_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            sid = chart.get_properties().plots[0].series[0].series_id
            marker = "must be a ChartMarker, a patch or None"
            labels = "must be a ChartLabels, a patch or None"
            for bad in (5, "x"):
                rows = (
                    (f"Chart.update_series marker {marker}", lambda b=bad: chart.update_series(0, sid, marker=b)),
                    (f"Chart.update_series labels {labels}", lambda b=bad: chart.update_series(0, sid, labels=b)),
                    (f"Chart.update_point marker {marker}", lambda b=bad: chart.update_point(0, sid, 0, marker=b)),
                    (
                        f"Chart.add_series input.marker {marker}",
                        lambda b=bad: chart.add_series(0, ChartSeriesInput(values="Sheet1!B2:B4", marker=b)),
                    ),
                    (
                        f"Chart.add_series input.labels {labels}",
                        lambda b=bad: chart.add_series(0, ChartSeriesInput(values="Sheet1!B2:B4", labels=b)),
                    ),
                )
                for expected, call in rows:
                    with self.subTest(expected=expected, value=bad):
                        self.assertEqual(_raised(TypeError, call), expected)

    def test_a_read_marker_and_labels_pass_back_unchanged(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            chart.set_type(0, ChartPlotType.LINE)
            sid = chart.get_properties().plots[0].series[0].series_id
            chart.update_series(
                0,
                sid,
                marker={"symbol": ChartMarkerSymbol.CIRCLE, "size_pt": 8, "fill": {"color": "#FF0000"}},
                labels={"show_value": True, "separator": ";"},
            )
            before = chart.get_properties().plots[0].series[0]
            chart.update_series(0, sid, marker=before.marker, labels=before.labels)
            self.assertEqual(chart.get_properties().plots[0].series[0], before)

    def test_passing_back_absent_properties_writes_nothing(self) -> None:
        def part(wb: Workbook) -> bytes:
            with zipfile.ZipFile(io.BytesIO(wb.save())) as package:
                return package.read("xl/charts/chart1.xml")

        with Workbook.create_default() as wb:
            chart = _chart(wb)
            chart.set_type(0, ChartPlotType.LINE)
            sid = chart.get_properties().plots[0].series[0].series_id
            chart.update_series(0, sid, marker={"symbol": ChartMarkerSymbol.CIRCLE}, labels={"show_value": True})
            chart.update_series(0, sid, labels={"deleted": True})
            chart.update_series(0, sid, labels={"deleted": False})
            before = chart.get_properties().plots[0].series[0]
            saved = part(wb)
            chart.update_series(0, sid, marker=before.marker, labels=before.labels)
            self.assertEqual(part(wb), saved)
            self.assertEqual(chart.get_properties().plots[0].series[0], before)

    def test_a_none_field_of_a_read_record_clears_a_present_value(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            sid = chart.get_properties().plots[0].series[0].series_id
            chart.update_series(0, sid, labels={"font_size_pt": 14})
            labels = chart.get_properties().plots[0].series[0].labels
            self.assertEqual(labels.font_size_pt, 14)
            chart.update_series(0, sid, labels=dataclasses.replace(labels, font_size_pt=None))
            self.assertIsNone(chart.get_properties().plots[0].series[0].labels.font_size_pt)

    def test_a_read_marker_passes_back_to_update_point(self) -> None:
        with Workbook.create_default() as wb:
            chart = _chart(wb)
            chart.set_type(0, ChartPlotType.LINE)
            sid = chart.get_properties().plots[0].series[0].series_id
            chart.update_series(0, sid, marker={"symbol": ChartMarkerSymbol.CIRCLE})
            chart.update_point(0, sid, 0, marker={"symbol": ChartMarkerSymbol.DIAMOND, "size_pt": 9})
            marker = chart.get_properties().plots[0].series[0].points[0].marker
            chart.update_point(0, sid, 0, marker=marker)
            self.assertEqual(chart.get_properties().plots[0].series[0].points[0].marker, marker)

    def test_read_marker_and_labels_records_carry_over_to_an_added_series(self) -> None:
        with Workbook.create_default() as wb:
            _chart(wb)
            chart = wb.sheet(0).add_chart(ChartInput(type=ChartPlotType.SCATTER, range="Sheet1!A1:C4"))
            sid = chart.get_properties().plots[0].series[0].series_id
            chart.update_series(
                0, sid, marker={"fill": None, "line": None}, labels={"show_value": True, "separator": ";"}
            )
            source = chart.get_properties().plots[0].series[0]
            self.assertIsNone(source.marker.fill)

            def added(**members: Any) -> Any:
                new_id = chart.add_series(0, ChartSeriesInput(y="Sheet1!C2:C4", **members))
                return next(s for s in chart.get_properties().plots[0].series if s.series_id == new_id)

            # The template fills a scatter marker, so a record without a fill has to clear it.
            self.assertIsNotNone(added().marker.fill.color)
            copy = added(marker=source.marker, labels=source.labels)
            self.assertEqual(copy.marker, source.marker)
            self.assertEqual(copy.labels, source.labels)

    def test_restating_what_a_styled_marker_reads_writes_nothing(self) -> None:
        def part(wb: Workbook) -> bytes:
            with zipfile.ZipFile(io.BytesIO(wb.save())) as package:
                return package.read("xl/charts/chart1.xml")

        rels = (
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" '
            b'Target="style1.xml"/></Relationships>'
        )
        stored = (
            b'<c:marker><c:symbol val="circle"/></c:marker>'
            b'<c:dPt><c:idx val="1"/><c:marker><c:symbol val="diamond"/></c:marker><c:bubble3D val="0"/></c:dPt>'
        )
        with Workbook.create_default() as wb:
            chart = _line_chart(wb)
            object_id = chart.object_id
            saved = wb.save()

        rewritten = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(saved)) as source, zipfile.ZipFile(rewritten, "w") as target:
            for name in source.namelist():
                data = source.read(name)
                if name == "xl/charts/chart1.xml":
                    start = data.index(b"<c:marker>")
                    end = data.index(b"</c:marker>", start) + len(b"</c:marker>")
                    data = data[:start] + stored + data[end:]
                target.writestr(name, data)
            target.writestr("xl/charts/_rels/chart1.xml.rels", rels)
        with Workbook.load(rewritten.getvalue()) as loaded:
            chart = loaded.sheet(0).chart(object_id)
            series = chart.get_properties().plots[0].series[0]
            self.assertIsNone(series.marker.size_pt)
            before = part(loaded)
            chart.update_series(0, series.series_id, marker=series.marker)
            chart.update_point(0, series.series_id, 1, marker=series.points[0].marker)
            chart.update_series(0, series.series_id, marker={}, labels={})
            chart.update_point(0, series.series_id, 2, marker={})
            self.assertEqual(part(loaded), before)
            chart.update_series(0, series.series_id, marker={"size_pt": 7})
            marker = chart.get_properties().plots[0].series[0].marker
            self.assertIsNotNone(marker.fill.color)
            self.assertIsNotNone(marker.line.color)

    def test_a_picture_marker_record_is_written_back_only_onto_a_picture_marker(self) -> None:
        def part(wb: Workbook) -> bytes:
            with zipfile.ZipFile(io.BytesIO(wb.save())) as package:
                return package.read("xl/charts/chart1.xml")

        picture = (
            b'<c:marker><c:symbol val="picture"/><c:size val="7"/>'
            b"<c:spPr><a:blipFill><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr></c:marker>"
        )
        with Workbook.create_default() as wb:
            chart = _line_chart(wb)
            sid = chart.get_properties().plots[0].series[0].series_id
            chart.update_series(0, sid, marker={"symbol": ChartMarkerSymbol.CIRCLE})
            circle = chart.get_properties().plots[0].series[0].marker
            record = dataclasses.replace(circle, symbol=ChartMarkerSymbol.PICTURE)
            with self.assertRaises(InvalidArgumentError):
                chart.update_series(0, sid, marker=record)
            object_id = chart.object_id
            saved = wb.save()

        source = zipfile.ZipFile(io.BytesIO(saved))
        rewritten = io.BytesIO()
        with source, zipfile.ZipFile(rewritten, "w") as target:
            for name in source.namelist():
                data = source.read(name)
                if name == "xl/charts/chart1.xml":
                    start = data.index(b"<c:marker>")
                    end = data.index(b"</c:marker>", start) + len(b"</c:marker>")
                    data = data[:start] + picture + data[end:]
                target.writestr(name, data)
        with Workbook.load(rewritten.getvalue()) as loaded:
            chart = loaded.sheet(0).chart(object_id)
            series = chart.get_properties().plots[0].series[0]
            self.assertEqual(series.marker.symbol, ChartMarkerSymbol.PICTURE)
            before = part(loaded)
            chart.update_series(0, series.series_id, marker=series.marker)
            self.assertEqual(part(loaded), before)


class TableColumnSequenceTests(unittest.TestCase):
    def test_columns_are_a_sequence(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for make in (lambda: "abc", lambda: {"a"}, lambda: (c for c in ["a"])):
                columns: Any = make()
                with self.subTest(columns=columns):
                    spec = TableInput(range="A1:A3", name="T", columns=columns)
                    self.assertEqual(
                        _raised(TypeError, lambda s=spec: ws.add_table(s)),
                        "Sheet.add_table input.columns must be a sequence",
                    )
            table = ws.add_table(TableInput(range="A1:B3", name="T", columns=["a", "b"]))
            self.assertEqual([c.name for c in table.get_properties().columns], ["a", "b"])


class ListArgumentSequenceTests(unittest.TestCase):
    def test_table_style_elements_phonetic_runs_and_print_area_are_sequences(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_value("A1", "a")
            array = "must be an array or one A1 string"
            rows: Any = (
                (
                    "Workbook.set_table_style style.elements must be a sequence",
                    lambda v: wb.set_table_style(TableStyle(name="S", elements=v)),
                ),
                ("Sheet.set_cell_phonetic_runs runs must be a sequence", lambda v: ws.set_cell_phonetic_runs("A1", v)),
                (f"Sheet.set_print_area ranges {array}", ws.set_print_area),
            )
            makers = (lambda: {"A1"}, lambda: (v for v in ["A1"]))
            for expected, call in rows:
                for make in makers:
                    with self.subTest(expected=expected, value=make()):
                        self.assertEqual(_raised(TypeError, lambda c=call, m=make: c(m())), expected)
            self.assertEqual(
                _raised(TypeError, lambda: ws.set_print_area({"A1": 1})), f"Sheet.set_print_area ranges {array}"
            )


def _png(width: int, height: int) -> bytes:
    """A minimal valid RGB PNG of the given size."""

    def chunk(tag: bytes, body: bytes) -> bytes:
        return struct.pack(">I", len(body)) + tag + body + struct.pack(">I", zlib.crc32(tag + body))

    rows = b"".join(b"\x00" + b"\xff\x00\x00" * width for _ in range(height))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(rows))
        + chunk(b"IEND", b"")
    )


class BytesArgumentTests(unittest.TestCase):
    def test_any_buffer_is_bytes_like(self) -> None:
        png = _png(3, 2)
        for value in (bytearray(png), memoryview(png), array.array("B", png)):
            with self.subTest(value=type(value).__name__):
                self.assertEqual(get_image_info(value), get_image_info(png))

    def test_an_int_a_list_or_a_str_is_not_bytes_like(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            rows: Any = (
                ("Sheet.add_picture", ws.add_picture),
                ("Sheet.restore_drawing", ws.restore_drawing),
                ("SheetOoxml.restore_range_xfs", ws.ooxml.restore_range_xfs),
                ("Workbook.apply_theme", wb.apply_theme),
                ("formulon.get_image_info", get_image_info),
            )
            for name, call in rows:
                for bad in (3, [1, 2], "ab"):
                    with self.subTest(call=name, value=bad):
                        self.assertEqual(
                            _raised(TypeError, lambda c=call, b=bad: c(b)), f"{name} bytes must be bytes-like"
                        )
            self.assertEqual(
                _raised(TypeError, lambda: ws.set_cell_picture("A1", CellPictureInput(bytes=3))),
                "Sheet.set_cell_picture picture.bytes must be bytes-like",
            )


if __name__ == "__main__":
    unittest.main()
