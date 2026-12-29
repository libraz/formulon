"""A chart series source record: ``kind`` is required, a ``REF`` source needs its ``formula`` as a ``str`` and a
``LITERAL`` source its ``literal``, and a field the kind does not use is not read."""

from __future__ import annotations

import unittest

import _chart_input

from formulon import (
    AnchorKind,
    ChartDataSource,
    ChartDataSourceFieldsInput,
    ChartSeriesInput,
    ChartSourceKind,
    DrawingAnchorInput,
    InvalidArgumentError,
    Workbook,
)


def _chart_book() -> "tuple[Workbook, int]":
    wb = Workbook.create_default()
    ws = wb.sheet(0)
    for r in range(4):
        ws.set_number(r, 0, float(r))
        ws.set_number(r, 1, float(r * 2))
    chart = _chart_input.add_chart(
        ws, _chart_input.COLUMN, "A1:B4", anchor=DrawingAnchorInput(kind=AnchorKind.TWO_CELL, from_row=6)
    )
    return wb, chart.object_id


class ChartSeriesSourceFormulaTests(unittest.TestCase):
    def _refused(self, chart, source: object, message: str) -> None:
        before = chart.get_properties().plots[0].series
        with self.assertRaises(TypeError) as caught:
            chart.update_series(0, 0, values=source)
        self.assertEqual(str(caught.exception), message)
        self.assertEqual(chart.get_properties().plots[0].series, before)

    def test_a_reference_formula_that_is_not_a_str_is_a_type_error(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            source = ChartDataSource(kind=ChartSourceKind.REF, formula=42, literal=[1.0])  # type: ignore[arg-type]
            self._refused(chart, source, "Chart.update_series values.formula must be a string")

    def test_a_reference_without_a_formula_is_refused(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            source = ChartDataSourceFieldsInput(kind=ChartSourceKind.REF)
            self._refused(chart, source, "Chart.update_series values.formula is required")
            count = len(chart.get_properties().plots[0].series)
            with self.assertRaises(TypeError) as caught:
                chart.add_series(0, ChartSeriesInput(values=source))
            self.assertEqual(str(caught.exception), "Chart.add_series input.values.formula is required")
            self.assertEqual(len(chart.get_properties().plots[0].series), count)

    def test_a_literal_without_its_points_is_refused(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            source = ChartDataSourceFieldsInput(kind=ChartSourceKind.LITERAL)
            self._refused(chart, source, "Chart.update_series values.literal is required")

    def test_a_literal_given_as_one_str_is_refused(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            source = ChartDataSourceFieldsInput(kind=ChartSourceKind.LITERAL, literal="12")
            self._refused(chart, source, "Chart.update_series values.literal must be a sequence")

    def test_an_unknown_kind_is_refused_by_the_engine(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            source = ChartDataSourceFieldsInput(kind=7)  # type: ignore[arg-type]
            before = chart.get_properties().plots[0].series
            with self.assertRaises(InvalidArgumentError) as caught:
                chart.update_series(0, 0, values=source)
            self.assertEqual(caught.exception.message, "Chart.update_series values.kind 7 is out of range")
            with self.assertRaises(InvalidArgumentError) as caught:
                chart.add_series(0, ChartSeriesInput(values=source))
            self.assertEqual(caught.exception.message, "Chart.add_series input.values.kind 7 is out of range")
            self.assertEqual(chart.get_properties().plots[0].series, before)

    def test_a_source_without_a_kind_is_refused(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            source = ChartDataSourceFieldsInput(kind=None, formula="Sheet1!$B$1:$B$4")  # type: ignore[arg-type]
            self._refused(chart, source, "Chart.update_series values.kind is required")

    def test_a_field_the_kind_does_not_use_is_not_read(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            chart.update_series(
                0,
                0,
                values=ChartDataSource(kind=ChartSourceKind.LITERAL, formula=42, literal=[1.0, 2.0]),  # type: ignore[arg-type]
                name=ChartDataSourceFieldsInput(kind=ChartSourceKind.NONE, formula=42),  # type: ignore[arg-type]
            )
            series = chart.get_properties().plots[0].series[0]
            self.assertEqual(series.values.kind, ChartSourceKind.LITERAL)
            self.assertEqual(series.values.literal, [1.0, 2.0])
            self.assertEqual(series.name.kind, ChartSourceKind.NONE)

    def test_an_empty_formula_on_a_literal_or_absent_input_is_accepted(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            chart.update_series(
                0,
                0,
                values=ChartDataSourceFieldsInput(kind=ChartSourceKind.LITERAL, literal=[1.0, 2.0]),
                name=ChartDataSourceFieldsInput(kind=ChartSourceKind.NONE),
            )
            series = chart.get_properties().plots[0].series[0]
            self.assertEqual(series.values.kind, ChartSourceKind.LITERAL)
            self.assertEqual(series.values.literal, [1.0, 2.0])
            self.assertEqual(series.name.kind, ChartSourceKind.NONE)


if __name__ == "__main__":
    unittest.main()
