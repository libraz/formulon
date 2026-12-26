"""A chart series input carries reference text as a ``str`` on every kind, not only on a reference."""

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
    def test_a_non_string_formula_is_a_type_error_on_every_kind(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            before = chart.get_properties().plots[0].series
            for kind in (ChartSourceKind.REF, ChartSourceKind.LITERAL, ChartSourceKind.NONE):
                for formula in (42, None):
                    with self.subTest(kind=kind, formula=formula):
                        source = ChartDataSource(kind=kind, formula=formula, literal=[1.0])  # type: ignore[arg-type]
                        with self.assertRaises(TypeError) as caught:
                            chart.update_series(0, 0, values=source)
                        self.assertIn("values.formula", str(caught.exception))
                        self.assertEqual(chart.get_properties().plots[0].series, before)

    def test_a_series_record_with_a_non_string_formula_adds_nothing(self) -> None:
        wb, oid = _chart_book()
        with wb:
            chart = wb.sheet(0).chart(oid)
            count = len(chart.get_properties().plots[0].series)
            source = ChartDataSource(kind=ChartSourceKind.LITERAL, formula=42, literal=[1.0])  # type: ignore[arg-type]
            with self.assertRaises(TypeError) as caught:
                chart.add_series(0, ChartSeriesInput(values=source))
            self.assertIn("input.values.formula", str(caught.exception))
            self.assertEqual(len(chart.get_properties().plots[0].series), count)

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
