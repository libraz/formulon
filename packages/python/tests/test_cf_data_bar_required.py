"""A data bar's ``min``, ``max`` and ``fill`` are required: left out or ``None``, the rule is refused as a
``TypeError`` and nothing is added."""

from __future__ import annotations

import unittest

from formulon import (
    CfDataBarInput,
    CfDataBarRuleInput,
    CfValueObject,
    CfValueObjectType,
    Color,
    ColorKind,
    Workbook,
)


def _bar(**overrides: object) -> CfDataBarInput:
    fields = {
        "min": CfValueObject(CfValueObjectType.MIN),
        "max": CfValueObject(CfValueObjectType.MAX),
        "fill": Color(ColorKind.RGB, argb=0xFF0000FF),
    }
    fields.update(overrides)
    return CfDataBarInput(**fields)  # type: ignore[arg-type]


class CfDataBarRequiredTests(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.ws = self.wb.sheet(0)

    def tearDown(self) -> None:
        self.wb.close()

    def test_a_data_bar_with_every_required_key_is_added(self) -> None:
        self.ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=_bar()))
        self.assertEqual(len(self.ws.list_cf_rules()), 1)

    def test_a_required_key_left_out_is_a_type_error(self) -> None:
        for key in ("min", "max", "fill"):
            with self.subTest(key=key), self.assertRaises(TypeError):
                CfDataBarInput(**{k: v for k, v in vars(_bar()).items() if k != key})  # type: ignore[arg-type]

    def test_a_required_key_given_as_none_is_refused_and_adds_nothing(self) -> None:
        for key in ("min", "max", "fill"):
            with self.subTest(key=key):
                with self.assertRaisesRegex(TypeError, rf"rule\.data_bar\.{key} is required"):
                    self.ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=_bar(**{key: None})))
                self.assertEqual(len(self.ws.list_cf_rules()), 0)


if __name__ == "__main__":
    unittest.main()
