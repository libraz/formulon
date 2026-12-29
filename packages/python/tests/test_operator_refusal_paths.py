"""An engine refusal of a member published under another name (``op`` is ``operator``, ``date_axis_ref`` is
``date_axis_range``) names the public path in both the message and the context."""

from __future__ import annotations

import unittest
from typing import Any, Callable

from formulon import (
    AutoFilterColumn,
    AutoFilterCondition,
    AutoFilterInput,
    CfCellIsRuleInput,
    ComparisonOperator,
    DataValidationInput,
    FilterKind,
    InvalidArgumentError,
    SparklineGroupInput,
    SparklineInput,
    StatusCode,
    TableInput,
    ValidationType,
    Workbook,
)


def _validation(**extra: Any) -> DataValidationInput:
    return DataValidationInput(type=ValidationType.WHOLE, ranges="B1:B3", formula1="1", formula2="9", **extra)


def _cell_is(operator: Any = ComparisonOperator.EQUAL) -> CfCellIsRuleInput:
    return CfCellIsRuleInput(ranges="A1:A3", operator=operator, formula1="1")


def _custom_filter(operator: Any) -> AutoFilterInput:
    condition = AutoFilterCondition(operator=operator, value="2")
    column = AutoFilterColumn(column_offset=0, kind=FilterKind.CUSTOM, conditions=[condition])
    return AutoFilterInput(range="A1:B3", columns=[column])


class OperatorRefusalPathTests(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.addCleanup(self.wb.close)
        self.ws = self.wb.sheet(0)

    def _assert_refused(self, call: Callable[[], Any], message: str, context: str) -> None:
        with self.assertRaises(InvalidArgumentError) as caught:
            call()
        self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)
        self.assertEqual(caught.exception.message, message)
        self.assertEqual(caught.exception.context, context)

    def test_add_validation_operator(self) -> None:
        self._assert_refused(
            lambda: self.ws.add_validation(_validation(operator=99)),
            "Sheet.add_validation validation.operator 99 is out of range",
            "validation.operator=99 min=0 max=7",
        )
        self.assertEqual(self.ws.list_validations(), [])

    def test_update_validation_operator(self) -> None:
        validation_id = self.ws.add_validation(_validation())
        before = self.ws.list_validations()
        self._assert_refused(
            lambda: self.ws.update_validation(validation_id, operator=99),  # type: ignore[arg-type]
            "Sheet.update_validation operator 99 is out of range",
            "operator=99 min=0 max=7",
        )
        self.assertEqual(self.ws.list_validations(), before)

    def test_add_cf_rule_operator(self) -> None:
        self._assert_refused(
            lambda: self.ws.add_cf_rule(_cell_is(99)),
            "Sheet.add_cf_rule rule.operator 99 is out of range",
            "rule.operator=99 min=0 max=7",
        )
        self.assertEqual(self.ws.list_cf_rules(), [])

    def test_update_cf_rule_operator(self) -> None:
        rule_id = self.ws.add_cf_rule(_cell_is())
        before = self.ws.list_cf_rules()
        self._assert_refused(
            lambda: self.ws.update_cf_rule(rule_id, operator=99),  # type: ignore[arg-type]
            "Sheet.update_cf_rule operator 99 is out of range",
            "operator=99 min=0 max=7",
        )
        self.assertEqual(self.ws.list_cf_rules(), before)

    def test_sheet_set_auto_filter_condition_operator(self) -> None:
        before = self.ws.get_auto_filter()
        self._assert_refused(
            lambda: self.ws.set_auto_filter(_custom_filter(99)),
            "Sheet.set_auto_filter filter.columns[0].conditions[0].operator 99 is out of range",
            "filter.columns[0].conditions[0].operator=99 min=2 max=7",
        )
        self.assertEqual(self.ws.get_auto_filter(), before)

    def test_table_set_auto_filter_condition_operator(self) -> None:
        table = self.ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["a", "b"]))
        before = table.get_auto_filter()
        self._assert_refused(
            lambda: table.set_auto_filter(_custom_filter(99)),
            "Table.set_auto_filter filter.columns[0].conditions[0].operator 99 is out of range",
            "filter.columns[0].conditions[0].operator=99 min=2 max=7",
        )
        self.assertEqual(table.get_auto_filter(), before)

    def test_add_sparkline_group_empty_date_axis_range(self) -> None:
        sparklines = [SparklineInput(source="Sheet1!A1:D1", location="F1")]
        self._assert_refused(
            lambda: self.ws.add_sparkline_group(
                SparklineGroupInput(sparklines=sparklines, date_axis_range="")  # type: ignore[arg-type]
            ),
            "Sheet.add_sparkline_group spec.date_axis_range must not be empty",
            "spec.date_axis_range=",
        )
        self.assertEqual(self.ws.list_sparkline_groups(), [])


if __name__ == "__main__":
    unittest.main()
