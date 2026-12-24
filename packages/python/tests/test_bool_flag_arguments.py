"""Flag arguments: a ``bool`` field refuses ``None`` and truthy non-bools; an ``Optional[bool]`` field keeps ``None``."""

from __future__ import annotations

import datetime
import unittest

from formulon import (
    CfColorScaleInput,
    CfColorScaleRuleInput,
    CfValueObject,
    Color,
    ColorKind,
    DataValidationInput,
    SheetProtectionInput,
    TableInput,
    TableStyle,
    ValidationType,
    Workbook,
)

_BAD = (1, "no")


def _rgb(red: int, green: int, blue: int) -> Color:
    return Color(ColorKind.RGB, argb=0xFF000000 | (red << 16) | (green << 8) | blue)


class RequiredBoolFieldTests(unittest.TestCase):
    def test_table_input_flags_refuse_none_and_non_bools(self) -> None:
        for name in ("styled", "header_row", "totals_row"):
            for bad in (None, *_BAD):
                with self.subTest(field=name, value=bad), Workbook.create_default() as wb:
                    table = TableInput(range="A1:B3", name="T", **{name: bad})  # type: ignore[arg-type]
                    with self.assertRaises(TypeError):
                        wb.sheet(0).add_table(table)

    def test_table_style_flags_refuse_none_and_non_bools(self) -> None:
        for name in ("pivot", "table"):
            for bad in (None, *_BAD):
                with self.subTest(field=name, value=bad), Workbook.create_default() as wb:
                    with self.assertRaises(TypeError):
                        wb.set_table_style(TableStyle(name="S", **{name: bad}))  # type: ignore[arg-type]


class OptionalBoolFieldTests(unittest.TestCase):
    def test_table_show_flags_refuse_non_bools(self) -> None:
        for name in ("show_first_column", "show_last_column", "show_row_stripes", "show_column_stripes"):
            for bad in _BAD:
                with self.subTest(field=name, value=bad), Workbook.create_default() as wb:
                    table = TableInput(range="A1:B3", name="T", **{name: bad})  # type: ignore[arg-type]
                    with self.assertRaises(TypeError):
                        wb.sheet(0).add_table(table)

    def test_table_show_flag_none_is_the_default(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).add_table(TableInput(range="A1:B3", name="T", show_row_stripes=None))

    def test_validation_flags_refuse_non_bools(self) -> None:
        for name in ("allow_blank", "show_input_message", "show_error_message", "show_in_cell_dropdown"):
            for bad in _BAD:
                with self.subTest(field=name, value=bad), Workbook.create_default() as wb:
                    rule = DataValidationInput(type=ValidationType.WHOLE, ranges="A1", formula1="1", **{name: bad})
                    with self.assertRaises(TypeError):
                        wb.sheet(0).add_validation(rule)

    def test_validation_flag_none_is_the_default(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).add_validation(
                DataValidationInput(type=ValidationType.WHOLE, ranges="A1", formula1="1", allow_blank=None)  # type: ignore[arg-type]
            )

    def test_validation_patch_flag_refuses_non_bools(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_validation(DataValidationInput(type=ValidationType.WHOLE, ranges="A1", formula1="1"))
            for bad in _BAD:
                with self.subTest(value=bad), self.assertRaises(TypeError):
                    ws.update_validation(ws.list_validations()[0], allow_blank=bad)  # type: ignore[arg-type]

    def test_protection_select_flags_refuse_non_bools(self) -> None:
        for name in ("allow_select_locked_cells", "allow_select_unlocked_cells"):
            for bad in _BAD:
                with self.subTest(field=name, value=bad), Workbook.create_default() as wb:
                    with self.assertRaises(TypeError):
                        wb.sheet(0).set_sheet_protection(SheetProtectionInput(**{name: bad}))  # type: ignore[arg-type]

    def test_cfvo_gte_refuses_non_bools(self) -> None:
        for bad in _BAD:
            with self.subTest(value=bad), Workbook.create_default() as wb:
                rule = CfColorScaleRuleInput(
                    ranges="A1:A3",
                    color_scale=CfColorScaleInput(
                        [CfValueObject(0, "1", gte=bad), CfValueObject(0, "2")],  # type: ignore[arg-type]
                        [_rgb(255, 0, 0), _rgb(0, 255, 0)],
                    ),
                )
                with self.assertRaises(TypeError):
                    wb.sheet(0).add_cf_rule(rule)


class CfRangeTodayTests(unittest.TestCase):
    def test_today_is_validated_when_time_period_rules_are_off(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_number(0, 0, 1.0)
            for flag in (True, False):
                with self.subTest(time_period_rules=flag), self.assertRaises(ValueError) as caught:
                    ws.evaluate_cf_range(
                        "A1", today=datetime.datetime(2024, 1, 2, tzinfo=datetime.timezone.utc), time_period_rules=flag
                    )
                self.assertIn("today", str(caught.exception))

    def test_a_valid_today_is_ignored_when_time_period_rules_are_off(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_number(0, 0, 1.0)
            self.assertEqual(ws.evaluate_cf_range("A1", today=datetime.date(2024, 1, 2), time_period_rules=False), [])


if __name__ == "__main__":
    unittest.main()
