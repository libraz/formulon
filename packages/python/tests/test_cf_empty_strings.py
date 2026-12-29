"""Empty-value rules of the conditional-format rule input.

``""`` is refused for the id, the two formulas and a threshold value, and is a value for the text of a text rule, as
Excel stores it.
"""

from __future__ import annotations

import io
import re
import unittest
import zipfile
from typing import Optional

from formulon import (
    CellRect,
    CfCellIsRuleInput,
    CfColorScaleInput,
    CfColorScaleRuleInput,
    CfDataBar,
    CfDataBarInput,
    CfDataBarRuleInput,
    CfExpressionRuleInput,
    CfIconSetInput,
    CfIconSetRuleInput,
    CfRuleType,
    CfTextRuleInput,
    CfValueObject,
    CfValueObjectType,
    Color,
    ColorKind,
    ComparisonOperator,
    IconSetName,
    InvalidArgumentError,
    Workbook,
    WorkbookFormat,
)

GUID = re.compile(r"^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$")
RANGE = [CellRect(0, 0, 3, 0)]
# An x14-only expression rule with an empty formula and a between rule with an empty second formula.
X14_EMPTY_FORMULAS = (
    b'<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/of'
    b'fice/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="htt'
    b'p://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1" id="{3B'
    b'4F1C22-0000-4000-8000-0123456789AB}"><xm:f/></x14:cfRule><x14:cfRule type="cellIs" priority="2" oper'
    b'ator="between" id="{3B4F1C22-0000-4000-8000-0123456789AC}"><xm:f>1</xm:f><xm:f/></x14:cfRule><xm:sqr'
    b"ef>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"
)


def _rgb(red: int, green: int, blue: int) -> Color:
    return Color(ColorKind.RGB, argb=0xFF000000 | (red << 16) | (green << 8) | blue)


class _Base(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.addCleanup(self.wb.close)
        self.ws = self.wb.sheet(0)


class IdAndFormulaTests(_Base):
    def test_empty_id_is_refused_and_none_generates(self) -> None:
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(CfExpressionRuleInput(ranges=RANGE, formula1="TRUE", id=""))
        self.assertEqual(len(self.ws.list_cf_rules()), 0)
        rule_id = self.ws.add_cf_rule(CfExpressionRuleInput(ranges=RANGE, formula1="TRUE"))
        self.assertRegex(rule_id, GUID)
        self.assertEqual(len(self.ws.list_cf_rules()), 1)

    def test_empty_formula1_is_refused_and_none_fills_a_text_rule(self) -> None:
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(CfExpressionRuleInput(ranges=RANGE, formula1=""))
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(CfCellIsRuleInput(ranges=RANGE, operator=ComparisonOperator.GREATER_THAN, formula1=""))
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(CfTextRuleInput(ranges=RANGE, type=CfRuleType.CONTAINS_TEXT, text="ab", formula1=""))
        self.assertEqual(len(self.ws.list_cf_rules()), 0)
        rule_id = self.ws.add_cf_rule(CfTextRuleInput(ranges=RANGE, type=CfRuleType.CONTAINS_TEXT, text="ab"))
        self.assertEqual(self.ws.get_cf_rule(rule_id).formula1, '=NOT(ISERROR(SEARCH("ab",A1)))')

    def test_empty_formula2_is_refused_and_none_is_absent(self) -> None:
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(
                CfCellIsRuleInput(ranges=RANGE, operator=ComparisonOperator.BETWEEN, formula1="1", formula2="")
            )
        self.assertEqual(len(self.ws.list_cf_rules()), 0)
        rule_id = self.ws.add_cf_rule(
            CfCellIsRuleInput(ranges=RANGE, operator=ComparisonOperator.GREATER_THAN, formula1="1", formula2=None)
        )
        self.assertIsNone(self.ws.get_cf_rule(rule_id).formula2)

    def test_update_refuses_an_empty_formula_and_changes_nothing(self) -> None:
        rule_id = self.ws.add_cf_rule(
            CfCellIsRuleInput(ranges=RANGE, operator=ComparisonOperator.BETWEEN, formula1="1", formula2="9")
        )
        with self.assertRaises(InvalidArgumentError):
            self.ws.update_cf_rule(rule_id, formula1="")
        with self.assertRaises(InvalidArgumentError):
            self.ws.update_cf_rule(rule_id, formula2="")
        rule = self.ws.get_cf_rule(rule_id)
        self.assertEqual(rule.formula1, "=1")
        self.assertEqual(rule.formula2, "=9")

    def test_a_loaded_x14_rule_whose_formula_element_is_empty_reads_that_formula_as_none(self) -> None:
        source = zipfile.ZipFile(io.BytesIO(self.wb.save()))
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as target:
            for info in source.infolist():
                data = source.read(info.filename)
                if info.filename == "xl/worksheets/sheet1.xml":
                    self.assertNotIn(b"<extLst", data)
                    edited = data.replace(b"</worksheet>", X14_EMPTY_FORMULAS + b"</worksheet>")
                    self.assertNotEqual(edited, data)
                    data = edited
                target.writestr(info, data)
        with Workbook.load(out.getvalue()) as loaded:
            rules = loaded.sheet(0).list_cf_rules()
            expression = next(r for r in rules if r.type == CfRuleType.EXPRESSION)
            between = next(r for r in rules if r.type == CfRuleType.CELL_IS)
            self.assertIsNone(expression.formula1)
            self.assertEqual(between.formula1, "=1")
            self.assertIsNone(between.formula2)


class ThresholdValueTests(_Base):
    def test_empty_threshold_value_is_refused_and_none_reads_none(self) -> None:
        def color_scale(value: object) -> CfColorScaleRuleInput:
            return CfColorScaleRuleInput(
                ranges=RANGE,
                color_scale=CfColorScaleInput(
                    [CfValueObject(CfValueObjectType.MIN), CfValueObject(CfValueObjectType.NUMBER, value)],
                    [_rgb(255, 0, 0), _rgb(0, 255, 0)],
                ),
            )

        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(color_scale(""))
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(
                CfDataBarRuleInput(
                    ranges=RANGE,
                    data_bar=CfDataBarInput(
                        CfValueObject(CfValueObjectType.MIN),
                        CfValueObject(CfValueObjectType.NUMBER, ""),
                        _rgb(0, 0, 255),
                    ),
                )
            )
        self.assertEqual(len(self.ws.list_cf_rules()), 0)
        rule_id = self.ws.add_cf_rule(color_scale("10"))
        self.assertIsNone(self.ws.get_cf_rule(rule_id).color_scale.thresholds[0].value)

    def test_color_scale_auto_threshold_is_refused_and_changes_nothing(self) -> None:
        def color_scale(first: CfValueObjectType, second: CfValueObjectType) -> CfColorScaleInput:
            return CfColorScaleInput([CfValueObject(first), CfValueObject(second)], [_rgb(255, 0, 0), _rgb(0, 255, 0)])

        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(
                CfColorScaleRuleInput(
                    ranges=RANGE, color_scale=color_scale(CfValueObjectType.AUTO_MIN, CfValueObjectType.MAX)
                )
            )
        self.assertEqual(len(self.ws.list_cf_rules()), 0)
        rule_id = self.ws.add_cf_rule(
            CfColorScaleRuleInput(ranges=RANGE, color_scale=color_scale(CfValueObjectType.MIN, CfValueObjectType.MAX))
        )
        with self.assertRaises(InvalidArgumentError):
            self.ws.update_cf_rule(
                rule_id, color_scale=vars(color_scale(CfValueObjectType.MIN, CfValueObjectType.AUTO_MAX))
            )
        thresholds = self.ws.get_cf_rule(rule_id).color_scale.thresholds
        self.assertEqual([t.type for t in thresholds], [CfValueObjectType.MIN, CfValueObjectType.MAX])

    def test_icon_set_auto_threshold_or_floor_is_refused_and_changes_nothing(self) -> None:
        def pct(value: str) -> CfValueObject:
            return CfValueObject(CfValueObjectType.PERCENT, value)

        def icons(thresholds: list[CfValueObject], floor: CfValueObject | None = None) -> CfIconSetRuleInput:
            return CfIconSetRuleInput(
                ranges=RANGE, icon_set=CfIconSetInput(IconSetName.THREE_ARROWS, thresholds, floor=floor)
            )

        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(icons([CfValueObject(CfValueObjectType.AUTO_MIN), pct("67")]))
        with self.assertRaises(InvalidArgumentError):
            self.ws.add_cf_rule(icons([pct("33"), pct("67")], floor=CfValueObject(CfValueObjectType.AUTO_MAX)))
        self.assertEqual(len(self.ws.list_cf_rules()), 0)
        rule_id = self.ws.add_cf_rule(icons([pct("33"), pct("67")], floor=pct("0")))
        with self.assertRaises(InvalidArgumentError):
            self.ws.update_cf_rule(
                rule_id, icon_set={"thresholds": [pct("33"), CfValueObject(CfValueObjectType.AUTO_MAX)]}
            )
        with self.assertRaises(InvalidArgumentError):
            self.ws.update_cf_rule(rule_id, icon_set={"floor": CfValueObject(CfValueObjectType.AUTO_MIN)})
        stored = self.ws.get_cf_rule(rule_id).icon_set
        self.assertEqual([t.type for t in stored.thresholds], [CfValueObjectType.PERCENT, CfValueObjectType.PERCENT])
        self.assertEqual(stored.floor.type, CfValueObjectType.PERCENT)

    def test_a_data_bar_that_states_no_negative_fill_or_axis_colour_reads_the_fill_and_opaque_black(self) -> None:
        rule_id = self.ws.add_cf_rule(
            CfDataBarRuleInput(
                ranges=RANGE,
                data_bar=CfDataBarInput(
                    CfValueObject(CfValueObjectType.MIN), CfValueObject(CfValueObjectType.MAX), _rgb(0x63, 0x8E, 0xC6)
                ),
            )
        )

        def check(bar: Optional[CfDataBar]) -> None:
            assert bar is not None
            self.assertEqual(bar.fill.argb, 0xFF638EC6)
            self.assertEqual(bar.negative_fill.argb, 0xFF638EC6)
            self.assertEqual(bar.axis_color.argb, 0xFF000000)
            self.assertIsNone(bar.border)
            self.assertIsNone(bar.negative_border)

        check(self.ws.get_cf_rule(rule_id).data_bar)
        with Workbook.load(self.wb.save()) as loaded:
            check(loaded.sheet(0).list_cf_rules()[0].data_bar)


class TextTests(_Base):
    def _text_rule(self, **kwargs: object) -> CfTextRuleInput:
        return CfTextRuleInput(ranges=RANGE, type=CfRuleType.CONTAINS_TEXT, **kwargs)  # type: ignore[arg-type]

    def test_empty_text_is_a_value_and_none_is_refused(self) -> None:
        empty = self.ws.add_cf_rule(self._text_rule(text=""))
        self.assertEqual(self.ws.get_cf_rule(empty).text, "")
        self.assertEqual(self.ws.get_cf_rule(empty).formula1, '=NOT(ISERROR(SEARCH("",A1)))')
        # A text rule requires its text, so an absent one is refused rather than stored.
        with self.assertRaisesRegex(TypeError, "^Sheet.add_cf_rule rule.text is required$"):
            self.ws.add_cf_rule(self._text_rule(text=None))

    def test_update_to_empty_text_is_kept(self) -> None:
        rule_id = self.ws.add_cf_rule(CfTextRuleInput(ranges=RANGE, type=CfRuleType.BEGINS_WITH, text="ab"))
        self.ws.update_cf_rule(rule_id, text="")
        self.assertEqual(self.ws.get_cf_rule(rule_id).text, "")

    def test_empty_text_is_saved_as_an_attribute_and_round_trips(self) -> None:
        self.ws.add_cf_rule(self._text_rule(text=""))
        xlsx = self.wb.save()
        with zipfile.ZipFile(io.BytesIO(xlsx)) as package:
            xml = package.read("xl/worksheets/sheet1.xml").decode("utf-8")
        self.assertIn('type="containsText"', xml)
        self.assertIn('operator="containsText"', xml)
        self.assertIn('text=""', xml)
        for data in (xlsx, self.wb.save(format=WorkbookFormat.XLSB)):
            with Workbook.load(data) as reloaded:
                rules = reloaded.sheet(0).list_cf_rules()
                self.assertEqual(len(rules), 1)
                self.assertEqual(rules[0].text, "")

    def test_contains_empty_text_matches_every_cell_that_is_not_an_error(self) -> None:
        self.ws.set_text("A1", "abc")
        self.ws.set_number("A2", 5)
        self.ws.set_formula("A4", "=1/0")
        self.wb.recalc()
        self.ws.add_cf_rule(self._text_rule(text=""))
        self.assertEqual([cell.row for cell in self.ws.evaluate_cf_range("A1:A4")], [0, 1, 2])


if __name__ == "__main__":
    unittest.main()
