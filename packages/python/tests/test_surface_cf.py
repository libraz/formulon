"""Conditional-format surface tests."""

from __future__ import annotations

import unittest
from dataclasses import replace

from formulon import (
    CellRect,
    CfAboveAverageRuleInput,
    CfCellIsRuleInput,
    CfColorScaleInput,
    CfColorScaleRuleInput,
    CfDataBarDirection,
    CfDataBarInput,
    CfDataBarRuleInput,
    CfExpressionRuleInput,
    CfIcon,
    CfIconSetInput,
    CfIconSetRuleInput,
    CfTimePeriodRuleInput,
    CfTop10RuleInput,
    CfValueObject,
    Color,
    ColorKind,
    ComparisonOperator,
    ConditionalFormatInput,
    DxfInput,
    InvalidArgumentError,
    NotFoundError,
    Workbook,
)


def _rgb(red: int, green: int, blue: int) -> Color:
    return Color(ColorKind.RGB, argb=0xFF000000 | (red << 16) | (green << 8) | blue)


class ConditionalFormatTests(unittest.TestCase):
    def test_cf_add_get_evaluate_clear(self) -> None:
        with Workbook.create_default() as wb:
            for r in range(3):
                wb.sheet(0).set_number(r, 0, float(r * 5))  # A1=0, A2=5, A3=10
            # A rule's dxf_index must resolve against a registered dxf.
            dxf_index = wb.ooxml.add_dxf(DxfInput())
            wb.sheet(0).add_cf_rule(
                CfCellIsRuleInput(
                    ranges=[CellRect(0, 0, 2, 0)],  # cellIs
                    operator=ComparisonOperator.GREATER_THAN,
                    formula1="4",
                    dxf_index=dxf_index,
                ),
            )
            rules = wb.sheet(0).list_cf_rules()
            self.assertEqual(len(rules), 1)
            self.assertEqual(rules[0].type, 1)
            self.assertEqual(rules[0].formula1, "=4")

            wb.recalc()
            cells = wb.sheet(0).evaluate_cf_range(CellRect(0, 0, 2, 0))
            matched = {(c.row, c.col) for c in cells if c.matches}
            # A2 (=5) and A3 (=10) exceed 4; A1 (=0) does not.
            self.assertIn((1, 0), matched)
            self.assertIn((2, 0), matched)
            self.assertNotIn((0, 0), matched)

            wb.sheet(0).clear_cf_rules()
            self.assertEqual(wb.sheet(0).list_cf_rules(), [])

    def test_cell_is_op_alone_is_engaged(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).add_cf_rule(
                CfCellIsRuleInput(ranges=[CellRect(0, 0, 2, 0)], operator=3, formula1="5"),
            )
            rule = wb.sheet(0).list_cf_rules()[0]
            self.assertEqual(rule.operator, 3)
            self.assertIsNone(rule.rank)
            self.assertIsNone(rule.std_dev)
            self.assertIsNone(rule.time_period)
            self.assertIsNone(rule.dxf_index)

    def test_unset_rank_reads_back_none(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).add_cf_rule(CfTop10RuleInput(ranges=[CellRect(0, 0, 2, 0)]))
            rule = wb.sheet(0).list_cf_rules()[0]
            self.assertIsNone(rule.rank)
            self.assertIsNone(rule.operator)

    def test_get_then_add_reproduces_engaged_fields(self) -> None:
        with Workbook.create_default() as wb:
            dxf_index = wb.ooxml.add_dxf(DxfInput())
            sqref = [CellRect(0, 0, 2, 0)]
            wb.sheet(0).add_cf_rule(
                CfCellIsRuleInput(
                    ranges=sqref, operator=ComparisonOperator.LESS_THAN, formula1="1", dxf_index=dxf_index
                )
            )
            wb.sheet(0).add_cf_rule(CfTop10RuleInput(ranges=sqref, rank=0, dxf_index=dxf_index))
            wb.sheet(0).add_cf_rule(CfAboveAverageRuleInput(ranges=sqref, std_dev=0.0))
            wb.sheet(0).add_cf_rule(CfTimePeriodRuleInput(ranges=sqref, time_period=0))
            first = wb.sheet(0).list_cf_rules()
            wb.sheet(0).clear_cf_rules()
            for r in first:
                wb.sheet(0).add_cf_rule(r)
            again = wb.sheet(0).list_cf_rules()
            for x, y in zip(first, again):
                for f in ("operator", "rank", "std_dev", "time_period", "dxf_index"):
                    self.assertEqual(getattr(x, f), getattr(y, f), f)

    def test_visual_rules_roundtrip(self) -> None:
        with Workbook.create_default() as wb:
            rules = [
                CfColorScaleRuleInput(
                    ranges=[CellRect(0, 0, 2, 0)],
                    color_scale=CfColorScaleInput(
                        [CfValueObject(3), CfValueObject(4)],
                        [_rgb(255, 0, 0), _rgb(0, 255, 0)],
                    ),
                ),
                CfDataBarRuleInput(
                    ranges=[CellRect(0, 1, 2, 1)],
                    data_bar=CfDataBarInput(CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255)),
                ),
                CfIconSetRuleInput(
                    ranges=[CellRect(0, 2, 2, 2)],
                    icon_set=CfIconSetInput(0, [CfValueObject(1, "33"), CfValueObject(1, "67")]),
                ),
            ]
            for rule in rules:
                wb.sheet(0).add_cf_rule(rule)
            got = wb.sheet(0).list_cf_rules()
            self.assertEqual(got[0].color_scale.colors[1], _rgb(0, 255, 0))
            self.assertEqual(got[1].data_bar.fill, _rgb(0, 0, 255))
            self.assertEqual(got[2].icon_set.thresholds[1].value, "67")

    # `CfValueObject.type`: 0 num, 1 percent, 2 percentile, 3 min, 4 max,
    # 5 formula, 6 autoMin, 7 autoMax. Every threshold below states a
    # `value`, which is what puts a borrowed string behind each CFVO.
    EXPECTED_CFVO_VALUES = ["0", "50", "100", "5", "95", "0", "33", "67"]

    @staticmethod
    def _cfvo_rules() -> list[ConditionalFormatInput]:
        """Build one color-scale, one data-bar and one icon-set rule."""
        return [
            CfColorScaleRuleInput(
                ranges=[CellRect(0, 0, 4, 0)],
                color_scale=CfColorScaleInput(
                    [CfValueObject(0, "0"), CfValueObject(1, "50"), CfValueObject(0, "100")],
                    [_rgb(248, 105, 107), _rgb(255, 235, 132), _rgb(99, 190, 123)],
                ),
            ),
            CfDataBarRuleInput(
                ranges=[CellRect(0, 1, 4, 1)],
                data_bar=CfDataBarInput(CfValueObject(0, "5"), CfValueObject(0, "95"), _rgb(0, 112, 192)),
            ),
            CfIconSetRuleInput(
                ranges=[CellRect(0, 2, 4, 2)],
                # 4Arrows: a 4-icon set carries three thresholds.
                icon_set=CfIconSetInput(8, [CfValueObject(1, "0"), CfValueObject(1, "33"), CfValueObject(1, "67")]),
            ),
        ]

    @staticmethod
    def _cfvo_values(rules: list) -> list[str]:
        """Flatten the threshold value strings of the three visual rules."""
        by_type = {rule.type: rule for rule in rules}
        color_scale = by_type[2].color_scale
        data_bar = by_type[3].data_bar
        icon_set = by_type[4].icon_set
        return (
            [t.value for t in color_scale.thresholds]
            + [data_bar.min.value, data_bar.max.value]
            + [t.value for t in icon_set.thresholds]
        )

    def test_cfvo_value_strings_survive_read_back_and_a_save_load_cycle(self) -> None:
        # Each CFVO `value` crosses the C ABI as a borrowed `const char*`.
        # A store that relocates while the later thresholds are pulled
        # publishes a pointer into freed bytes, so the strings come back
        # wrong or empty even though the rule count and colors look right.
        with Workbook.create_default() as wb:
            for rule in self._cfvo_rules():
                wb.sheet(0).add_cf_rule(rule)

            in_session = wb.sheet(0).list_cf_rules()
            self.assertEqual(len(in_session), 3)
            self.assertEqual(self._cfvo_values(in_session), self.EXPECTED_CFVO_VALUES)
            by_type = {rule.type: rule for rule in in_session}
            # The type travels with the value: a percent threshold read
            # back as type 0 would mean an absolute number instead.
            self.assertEqual([t.type for t in by_type[2].color_scale.thresholds], [0, 1, 0])
            self.assertEqual([t.type for t in by_type[4].icon_set.thresholds], [1, 1, 1])
            self.assertEqual(by_type[2].color_scale.colors[2], _rgb(99, 190, 123))
            self.assertEqual(by_type[3].data_bar.fill, _rgb(0, 112, 192))
            saved = wb.save()

        with Workbook.load(saved) as reloaded:
            rules = reloaded.sheet(0).list_cf_rules()
            self.assertEqual(len(rules), 3)
            self.assertEqual(self._cfvo_values(rules), self.EXPECTED_CFVO_VALUES)

    def test_data_bar_x14_fields_survive_save_and_load(self) -> None:
        # These six live in the `x14` extension, not the legacy `<dataBar>`
        # element. An in-session round-trip alone would not catch a writer
        # that never emits the extension, which is how they were lost
        # before: the values came back from the model and disappeared on
        # the way through the file.
        bar = CfDataBarInput(
            CfValueObject(3),
            CfValueObject(4),
            _rgb(0, 0, 255),
            gradient=False,
            axis_position=1,
            negative_fill=_rgb(255, 0, 0),
            border=_rgb(9, 9, 9),
            negative_border=_rgb(8, 8, 8),
            axis_color=_rgb(1, 2, 3),
            direction=2,
        )
        with Workbook.create_default() as wb:
            wb.sheet(0).add_cf_rule(CfDataBarRuleInput(ranges=[CellRect(0, 0, 2, 0)], data_bar=bar))
            saved = wb.save()

        with Workbook.load(saved) as reloaded:
            got = reloaded.sheet(0).list_cf_rules()[0].data_bar
            self.assertIs(got.gradient, False)
            self.assertEqual(got.axis_position, 1)
            self.assertEqual(got.negative_fill, _rgb(255, 0, 0))
            self.assertEqual(got.border, _rgb(9, 9, 9))
            self.assertEqual(got.negative_border, _rgb(8, 8, 8))
            self.assertEqual(got.axis_color, _rgb(1, 2, 3))
            self.assertEqual(got.direction, 2)
            # Feeding the decoded bar straight back must reproduce it.
            reloaded.sheet(0).add_cf_rule(CfDataBarRuleInput(ranges=[CellRect(4, 0, 6, 0)], data_bar=got))
            self.assertEqual(reloaded.sheet(0).list_cf_rules()[1].data_bar, got)

    def test_icon_set_floor_survives_save_and_load(self) -> None:
        icons = CfIconSetInput(
            2, [CfValueObject(0, "7"), CfValueObject(0, "9")], floor=CfValueObject(0, "5", gte=False)
        )
        with Workbook.create_default() as wb:
            wb.sheet(0).add_cf_rule(CfIconSetRuleInput(ranges=[CellRect(0, 0, 9, 0)], icon_set=icons))
            saved = wb.save()
        with Workbook.load(saved) as reloaded:
            got = reloaded.sheet(0).list_cf_rules()[0].icon_set
            self.assertEqual(got.floor, CfValueObject(0, "5", gte=False))

    def test_omitted_data_bar_x14_fields_keep_the_model_defaults(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).add_cf_rule(
                CfDataBarRuleInput(
                    ranges=[CellRect(0, 0, 2, 0)],
                    data_bar=CfDataBarInput(CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255)),
                ),
            )
            got = wb.sheet(0).list_cf_rules()[0].data_bar
            # An omitted setting reads as its default, an unstated negative fill as `None`.
            self.assertIs(got.gradient, True)
            self.assertEqual(got.axis_position, 0)
            self.assertIsNone(got.negative_fill)

    def test_omitted_and_none_optionals_read_as_excel_defaults(self) -> None:
        for given in ("omitted", "none"):
            with self.subTest(given=given), Workbook.create_default() as wb:
                ws = wb.sheet(0)
                nones = {"show_value": None, "min_length_pct": None, "max_length_pct": None}
                extra = {} if given == "omitted" else nones
                ws.add_cf_rule(
                    CfDataBarRuleInput(
                        ranges="A1:A3",
                        data_bar=CfDataBarInput(CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255), **extra),
                    )
                )
                icon_extra = {} if given == "omitted" else {"show_value": None, "percent": None}
                ws.add_cf_rule(
                    CfIconSetRuleInput(
                        ranges="B1:B3",
                        icon_set=CfIconSetInput(2, [CfValueObject(0, "7"), CfValueObject(0, "9")], **icon_extra),
                    )
                )
                above = {} if given == "omitted" else {"above_average": None}
                ws.add_cf_rule(CfAboveAverageRuleInput(ranges="C1:C3", **above))
                bar, icons, avg = (r for r in ws.list_cf_rules())
                self.assertEqual((bar.data_bar.show_value, bar.data_bar.min_length_pct), (True, 10))
                self.assertEqual(bar.data_bar.max_length_pct, 90)
                self.assertEqual((bar.data_bar.gradient, bar.data_bar.axis_position), (True, 0))
                self.assertEqual((icons.icon_set.show_value, icons.icon_set.percent), (True, True))
                self.assertIs(avg.above_average, True)

    def test_false_optionals_read_false(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(
                CfDataBarRuleInput(
                    ranges="A1:A3",
                    data_bar=CfDataBarInput(
                        CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255), show_value=False, min_length_pct=20
                    ),
                )
            )
            ws.add_cf_rule(CfAboveAverageRuleInput(ranges="C1:C3", above_average=False))
            bar, avg = ws.list_cf_rules()
            self.assertEqual((bar.data_bar.show_value, bar.data_bar.min_length_pct), (False, 20))
            self.assertIs(avg.above_average, False)

    def _non_default_bar(self) -> CfDataBarInput:
        return CfDataBarInput(
            CfValueObject(3),
            CfValueObject(4),
            _rgb(0, 0, 255),
            show_value=False,
            min_length_pct=20,
            max_length_pct=80,
            gradient=False,
            axis_position=1,
            negative_fill=_rgb(255, 0, 0),
            border=_rgb(0, 255, 0),
            negative_border=_rgb(0, 0, 0),
            axis_color=_rgb(9, 9, 9),
            direction=2,
        )

    def test_a_shared_negative_fill_reads_none_and_a_stated_one_reads_as_itself(self) -> None:
        fill = _rgb(0, 0, 255)
        for negative_fill in (None, fill):
            with self.subTest(negative_fill=negative_fill), Workbook.create_default() as wb:
                ws = wb.sheet(0)
                bar = CfDataBarInput(CfValueObject(3), CfValueObject(4), fill, negative_fill=negative_fill)
                ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=bar))
                self.assertEqual(ws.get_cf_rule(0).data_bar.negative_fill, negative_fill)
                ws.update_cf_rule(0, data_bar={"fill": _rgb(1, 2, 3)})
                self.assertEqual(ws.get_cf_rule(0).data_bar.negative_fill, negative_fill)
                ws.update_cf_rule(0, data_bar={"negative_fill": None})
                self.assertIsNone(ws.get_cf_rule(0).data_bar.negative_fill)

    def test_update_data_bar_omitted_keys_keep_the_stored_value(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            before = ws.get_cf_rule(0).data_bar
            ws.update_cf_rule(0, data_bar={"fill": _rgb(1, 2, 3)})
            got = ws.get_cf_rule(0).data_bar
            self.assertEqual(got.fill, _rgb(1, 2, 3))
            self.assertEqual(replace(got, fill=before.fill), before)
            self.assertEqual((got.gradient, got.min_length_pct, got.max_length_pct), (False, 20, 80))
            self.assertEqual(got.border, _rgb(0, 255, 0))
            ws.update_cf_rule(0, data_bar={})
            self.assertEqual(ws.get_cf_rule(0).data_bar, got)

    def test_update_data_bar_none_restores_every_clearable_default(self) -> None:
        clear = {
            key: None
            for key in (
                "show_value",
                "min_length_pct",
                "max_length_pct",
                "gradient",
                "axis_position",
                "negative_fill",
                "border",
                "negative_border",
                "axis_color",
                "direction",
            )
        }
        plain = CfDataBarInput(CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255))
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            ws.add_cf_rule(CfDataBarRuleInput(ranges="B1:B3", data_bar=plain))
            ws.update_cf_rule(0, data_bar=clear)
            restored, fresh = (rule.data_bar for rule in ws.list_cf_rules())
            self.assertEqual(restored, fresh)
            self.assertEqual(
                (restored.show_value, restored.min_length_pct, restored.max_length_pct, restored.gradient),
                (True, 10, 90, True),
            )
            self.assertEqual(restored.direction, CfDataBarDirection.CONTEXT)

    def test_update_data_bar_none_resets_one_key_only(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            ws.update_cf_rule(0, data_bar={"show_value": None})
            got = ws.get_cf_rule(0).data_bar
            self.assertEqual((got.show_value, got.min_length_pct, got.max_length_pct), (True, 20, 80))
            self.assertIs(got.gradient, False)

    def test_update_icon_set_omitted_keys_keep_the_stored_value(self) -> None:
        thresholds = [CfValueObject(1, "33"), CfValueObject(1, "67")]
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(
                CfIconSetRuleInput(
                    ranges="A1:A3",
                    icon_set=CfIconSetInput(
                        0, thresholds, reverse=True, show_value=False, floor=CfValueObject(0, "5", gte=False)
                    ),
                )
            )
            before = ws.get_cf_rule(0).icon_set
            ws.update_cf_rule(0, icon_set={"percent": False})
            got = ws.get_cf_rule(0).icon_set
            self.assertIs(got.percent, False)
            self.assertEqual(replace(got, percent=before.percent), before)
            self.assertEqual(got.floor, CfValueObject(0, "5", gte=False))

    def test_update_icon_set_none_restores_every_clearable_default(self) -> None:
        thresholds = [CfValueObject(1, "33"), CfValueObject(1, "67")]
        non_default = CfIconSetInput(
            0,
            thresholds,
            show_value=False,
            percent=False,
            floor=CfValueObject(0, "5", gte=False),
            icons=[CfIcon(0, 0), CfIcon(0, 1), CfIcon(0, 2)],
        )
        plain = CfIconSetInput(0, thresholds)
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfIconSetRuleInput(ranges="A1:A3", icon_set=non_default))
            ws.add_cf_rule(CfIconSetRuleInput(ranges="B1:B3", icon_set=plain))
            ws.update_cf_rule(0, icon_set={"show_value": None, "percent": None, "floor": None, "icons": None})
            restored, fresh = (rule.icon_set for rule in ws.list_cf_rules())
            self.assertEqual(restored, fresh)
            self.assertEqual((restored.show_value, restored.percent), (True, True))
            self.assertFalse(restored.icons)

    def test_a_non_sequence_list_field_is_a_type_error_and_writes_nothing(self) -> None:
        cfvos = [CfValueObject(1, "0"), CfValueObject(1, "100")]
        colors = [_rgb(255, 0, 0), _rgb(0, 255, 0)]
        icon_thresholds = [CfValueObject(1, "33"), CfValueObject(1, "67")]
        adds = [
            CfColorScaleRuleInput(ranges="A1:A3", color_scale=CfColorScaleInput("x", colors)),  # type: ignore[arg-type]
            CfColorScaleRuleInput(ranges="A1:A3", color_scale=CfColorScaleInput(cfvos, "x")),  # type: ignore[arg-type]
            CfIconSetRuleInput(ranges="A1:A3", icon_set=CfIconSetInput(0, "x")),  # type: ignore[arg-type]
            CfIconSetRuleInput(ranges="A1:A3", icon_set=CfIconSetInput(0, icon_thresholds, icons="x")),  # type: ignore[arg-type]
        ]
        patches = [
            {"color_scale": {"thresholds": "x"}},
            {"color_scale": {"colors": "x"}},
            {"icon_set": {"thresholds": "x"}},
            {"icon_set": {"icons": "x"}},
        ]
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for rule in adds:
                with self.subTest(rule=rule), self.assertRaises(TypeError):
                    ws.add_cf_rule(rule)
            self.assertEqual(ws.list_cf_rules(), [])
            ws.add_cf_rule(CfColorScaleRuleInput(ranges="A1:A3", color_scale=CfColorScaleInput(cfvos, colors)))
            ws.add_cf_rule(CfIconSetRuleInput(ranges="B1:B3", icon_set=CfIconSetInput(0, icon_thresholds)))
            before = ws.list_cf_rules()
            for patch in patches:
                index = 0 if "color_scale" in patch else 1
                with self.subTest(patch=patch), self.assertRaises(TypeError):
                    ws.update_cf_rule(index, **patch)  # type: ignore[arg-type]
            self.assertEqual(ws.list_cf_rules(), before)

    def test_a_colour_scale_count_mismatch_is_an_invalid_argument_on_add_and_update(self) -> None:
        cfvos = [CfValueObject(1, "0"), CfValueObject(1, "100")]
        colors = [_rgb(255, 0, 0), _rgb(0, 255, 0)]
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            with self.assertRaises(InvalidArgumentError) as add:
                ws.add_cf_rule(CfColorScaleRuleInput(ranges="A1:A3", color_scale=CfColorScaleInput(cfvos, colors[:1])))
            self.assertIn("rule.color_scale must hold as many thresholds as colors", add.exception.message)
            self.assertEqual(add.exception.context, "rule.color_scale.thresholds=[] count=2 colors=1")
            self.assertEqual(ws.list_cf_rules(), [])
            ws.add_cf_rule(CfColorScaleRuleInput(ranges="A1:A3", color_scale=CfColorScaleInput(cfvos, colors)))
            before = ws.list_cf_rules()
            with self.assertRaises(InvalidArgumentError) as update:
                ws.update_cf_rule(0, color_scale={"colors": colors + [_rgb(0, 0, 255)]})
            self.assertEqual(update.exception.context, "color_scale.thresholds=[] count=2 colors=3")
            self.assertEqual(ws.list_cf_rules(), before)

    def test_update_color_scale_patch_keeps_the_omitted_key(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(
                CfColorScaleRuleInput(
                    ranges="A1:A3",
                    color_scale=CfColorScaleInput(
                        [CfValueObject(1, "0"), CfValueObject(1, "100")], [_rgb(255, 0, 0), _rgb(0, 255, 0)]
                    ),
                )
            )
            ws.update_cf_rule(0, color_scale={"colors": [_rgb(1, 1, 1), _rgb(2, 2, 2)]})
            got = ws.get_cf_rule(0).color_scale
            self.assertEqual(got.colors, [_rgb(1, 1, 1), _rgb(2, 2, 2)])
            self.assertEqual([t.value for t in got.thresholds], ["0", "100"])

    def test_update_payload_none_on_a_required_key_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            ws.add_cf_rule(
                CfIconSetRuleInput(
                    ranges="B1:B3", icon_set=CfIconSetInput(0, [CfValueObject(1, "33"), CfValueObject(1, "67")])
                )
            )
            before = ws.list_cf_rules()
            for rule, keyword, path in (
                (0, {"data_bar": {"min": None}}, "data_bar.min"),
                (1, {"icon_set": {"name": None}}, "icon_set.name"),
                (1, {"icon_set": {"thresholds": None}}, "icon_set.thresholds"),
                (1, {"color_scale": {"colors": None}}, "color_scale.colors"),
            ):
                with self.subTest(path=path), self.assertRaisesRegex(TypeError, path.replace(".", r"\.")):
                    ws.update_cf_rule(rule, **keyword)
            self.assertEqual(ws.list_cf_rules(), before)

    def test_update_payload_unknown_key_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            with self.assertRaisesRegex(TypeError, "colour"):
                ws.update_cf_rule(0, data_bar={"colour": _rgb(1, 2, 3)})

    def test_update_payload_read_record_passes_back_unchanged(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            ws.add_cf_rule(
                CfIconSetRuleInput(
                    ranges="B1:B3",
                    icon_set=CfIconSetInput(
                        0, [CfValueObject(1, "33"), CfValueObject(1, "67")], floor=CfValueObject(0, "5", gte=False)
                    ),
                )
            )
            before = ws.list_cf_rules()
            ws.update_cf_rule(0, data_bar=before[0].data_bar)
            ws.update_cf_rule(1, icon_set=before[1].icon_set)
            self.assertEqual(ws.list_cf_rules(), before)

    def test_update_payload_read_record_of_another_rule_sets_every_field(self) -> None:
        plain = CfDataBarInput(CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255))
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            ws.add_cf_rule(CfDataBarRuleInput(ranges="B1:B3", data_bar=plain))
            ws.update_cf_rule(0, data_bar=ws.get_cf_rule(1).data_bar)
            self.assertEqual(ws.get_cf_rule(0).data_bar, ws.get_cf_rule(1).data_bar)

    def test_update_payload_add_time_dataclass_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfDataBarRuleInput(ranges="A1:A3", data_bar=self._non_default_bar()))
            with self.assertRaisesRegex(TypeError, "CfDataBarPatch.*not CfDataBarInput"):
                ws.update_cf_rule(0, data_bar=self._non_default_bar())  # type: ignore[arg-type]
            with self.assertRaisesRegex(TypeError, "CfIconSetPatch.*not CfIconSetInput"):
                ws.update_cf_rule(0, icon_set=CfIconSetInput(0, []))  # type: ignore[arg-type]
            with self.assertRaisesRegex(TypeError, "CfColorScalePatch.*not CfColorScaleInput"):
                ws.update_cf_rule(0, color_scale=CfColorScaleInput([], []))  # type: ignore[arg-type]

    def test_add_data_bar_direction_none_reads_context(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(
                CfDataBarRuleInput(
                    ranges="A1:A3",
                    data_bar=CfDataBarInput(CfValueObject(3), CfValueObject(4), _rgb(0, 0, 255), direction=None),
                )
            )
            self.assertEqual(ws.get_cf_rule(0).data_bar.direction, CfDataBarDirection.CONTEXT)
            self.assertEqual(ws.get_cf_rule(0).data_bar.direction, 0)

    def test_non_bool_optional_raises_type_error(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaisesRegex(TypeError, "Sheet.add_cf_rule"):
                bad_average = CfAboveAverageRuleInput(ranges="A1:A3", above_average=1)  # type: ignore[arg-type]
                wb.sheet(0).add_cf_rule(bad_average)
            with self.assertRaisesRegex(TypeError, "Sheet.add_cf_rule"):
                wb.sheet(0).add_cf_rule(
                    CfDataBarRuleInput(
                        ranges="A1:A3",
                        data_bar=CfDataBarInput(
                            CfValueObject(3),
                            CfValueObject(4),
                            _rgb(0, 0, 255),
                            show_value="no",  # type: ignore[arg-type]
                        ),
                    )
                )
            self.assertEqual(wb.sheet(0).list_cf_rules(), [])

    def test_kind_specific_flags_read_none_for_other_kinds(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfExpressionRuleInput(ranges="A1:A3", formula1="A1>1"))
            ws.add_cf_rule(CfTop10RuleInput(ranges="B1:B3", rank=3))
            ws.add_cf_rule(CfAboveAverageRuleInput(ranges="C1:C3"))
            expr, top, avg = ws.list_cf_rules()
            self.assertEqual((expr.percent, expr.bottom, expr.above_average, expr.equal_average), (None,) * 4)
            self.assertEqual((top.percent, top.bottom), (False, False))
            self.assertEqual((top.above_average, top.equal_average), (None, None))
            self.assertEqual((avg.percent, avg.bottom, avg.above_average, avg.equal_average), (None, None, True, False))
        # A read rule carries its id, so it feeds straight back into another workbook.
        with Workbook.create_default() as other:
            other.sheet(0).add_cf_rule(expr)
            other.sheet(0).add_cf_rule(avg)
            self.assertEqual(other.sheet(0).list_cf_rules(), [expr, avg])

    def test_update_ignores_none_for_arguments_the_rule_does_not_use(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfExpressionRuleInput(ranges="A1:A3", formula1="A1>1"))
            before = ws.get_cf_rule(0)
            ws.update_cf_rule(0, operator=None, rank=None, text=None)  # type: ignore[arg-type]
            ws.update_cf_rule(0, formula2=None)
            self.assertEqual(ws.get_cf_rule(0), before)

    def test_update_refuses_none_for_an_argument_the_rule_uses(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_cf_rule(CfTop10RuleInput(ranges="A1:A3", rank=3))
            with self.assertRaisesRegex(TypeError, "rank"):
                ws.update_cf_rule(0, rank=None)  # type: ignore[arg-type]
            self.assertEqual(ws.get_cf_rule(0).rank, 3)

    def test_update_with_none_names_a_missing_rule(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(NotFoundError):
                wb.sheet(0).update_cf_rule("missing", rank=None)  # type: ignore[arg-type]


if __name__ == "__main__":
    unittest.main()
