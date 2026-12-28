"""A conditional format's std_dev and an AutoFilter column's numbers must be finite, and a top 10 amount within
Excel's entry bounds; the refusal names the field."""

from __future__ import annotations

import math
import unittest

from formulon import (
    AutoFilterColumn,
    AutoFilterInput,
    CfAboveAverageRuleInput,
    DynamicFilterType,
    FilterKind,
    InvalidArgumentError,
    Workbook,
)


class CfFilterFiniteTests(unittest.TestCase):
    def assert_refused(self, call: object, message: str) -> None:
        with self.assertRaises(InvalidArgumentError) as raised:
            call()  # type: ignore[operator]
        self.assertEqual(raised.exception.message, message)

    def test_above_average_std_dev(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for value in (math.nan, math.inf):
                self.assert_refused(
                    lambda value=value: ws.add_cf_rule(CfAboveAverageRuleInput(ranges="A1:A4", std_dev=value)),
                    "Sheet.add_cf_rule rule.std_dev must be finite",
                )
            rule = ws.add_cf_rule(CfAboveAverageRuleInput(ranges="A1:A4", std_dev=1.0))
            self.assert_refused(
                lambda: ws.update_cf_rule(rule, std_dev=-math.inf), "Sheet.update_cf_rule std_dev must be finite"
            )

    def test_auto_filter_numbers(self) -> None:
        cases = [
            (
                AutoFilterColumn(column_offset=0, kind=FilterKind.TOP10, top_value=math.nan),
                "top_value",
            ),
            (
                AutoFilterColumn(column_offset=0, kind=FilterKind.TOP10, top_value=10.0, filter_value=math.inf),
                "filter_value",
            ),
            (
                AutoFilterColumn(
                    column_offset=0,
                    kind=FilterKind.DYNAMIC,
                    dynamic_type=DynamicFilterType.ABOVE_AVERAGE,
                    dynamic_value=math.nan,
                ),
                "dynamic_value",
            ),
            (
                AutoFilterColumn(
                    column_offset=0,
                    kind=FilterKind.DYNAMIC,
                    dynamic_type=DynamicFilterType.ABOVE_AVERAGE,
                    dynamic_max_value=-math.inf,
                ),
                "dynamic_max_value",
            ),
        ]
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for column, name in cases:
                self.assert_refused(
                    lambda column=column: ws.set_auto_filter(AutoFilterInput(range="A1:B3", columns=[column])),
                    f"Sheet.set_auto_filter filter.columns[0].{name} must be finite",
                )
            self.assertIsNone(ws.get_auto_filter())

    def test_auto_filter_top10_amount(self) -> None:
        def top10(top_value: float, percent: bool = False) -> AutoFilterInput:
            column = AutoFilterColumn(column_offset=0, kind=FilterKind.TOP10, percent=percent, top_value=top_value)
            return AutoFilterInput(range="A1:B3", columns=[column])

        items = "Sheet.set_auto_filter filter.columns[0].top_value must be in 1..500 for this filter type"
        percent = "Sheet.set_auto_filter filter.columns[0].top_value must be at least 1 for this filter type"
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for amount in (0.0, 0.5, 501.0):
                self.assert_refused(lambda amount=amount: ws.set_auto_filter(top10(amount)), items)
            self.assert_refused(lambda: ws.set_auto_filter(top10(0.0, percent=True)), percent)
            self.assertIsNone(ws.get_auto_filter())
            for amount, is_percent, stored in ((2.5, False, 2.0), (12.5, True, 12.0), (101.0, True, 101.0)):
                ws.set_auto_filter(top10(amount, percent=is_percent))
                got = ws.get_auto_filter()
                assert got is not None
                self.assertEqual(got.columns[0].top_value, stored)


if __name__ == "__main__":
    unittest.main()
