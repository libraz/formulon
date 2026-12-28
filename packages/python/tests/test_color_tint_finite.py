"""A write that takes a colour refuses a non-finite tint, naming the colour by its public path."""

from __future__ import annotations

import math
import unittest

from formulon import (
    AnchorKind,
    Border,
    BorderSide,
    CfColorScaleInput,
    CfColorScaleRuleInput,
    CfDataBarInput,
    CfDataBarRuleInput,
    CfExpressionRuleInput,
    CfValueObject,
    CfValueObjectType,
    ChartFill,
    ChartInput,
    ChartLine,
    ChartPlotType,
    ChartSeriesInput,
    Color,
    ColorContext,
    ColorKind,
    DrawingAnchorInput,
    DxfInput,
    Fill,
    Font,
    GradientFill,
    GradientStop,
    InvalidArgumentError,
    ShapeInput,
    SparklineGroupInput,
    SparklineInput,
    Workbook,
)

NAN_COLOR = Color(ColorKind.THEME, theme=4, tint=math.nan)


def _anchor() -> DrawingAnchorInput:
    return DrawingAnchorInput(kind=AnchorKind.TWO_CELL, from_row=1, from_col=1, to_row=5, to_col=4)


class ColorTintFiniteTests(unittest.TestCase):
    def assert_refused(self, call: object, where: str) -> None:
        with self.assertRaises(InvalidArgumentError) as raised:
            call()  # type: ignore[operator]
        self.assertEqual(raised.exception.message, f"{where}.tint must be finite")

    def test_style_table_writes_name_the_colour(self) -> None:
        with Workbook.create_default() as wb:
            self.assert_refused(lambda: wb.ooxml.add_font(Font(color=NAN_COLOR)), "WorkbookOoxml.add_font record.color")
            self.assert_refused(
                lambda: wb.set_default_font(Font(color=NAN_COLOR)), "Workbook.set_default_font record.color"
            )
            self.assert_refused(
                lambda: wb.ooxml.add_fill(Fill(foreground=NAN_COLOR)), "WorkbookOoxml.add_fill record.foreground"
            )
            gradient = GradientFill(stops=[GradientStop(position=0.0, color=NAN_COLOR)])
            self.assert_refused(
                lambda: wb.ooxml.add_fill(Fill(gradient=gradient)),
                "WorkbookOoxml.add_fill record.gradient.stops[0].color",
            )
            self.assert_refused(
                lambda: wb.ooxml.add_border(Border(left=BorderSide(color=NAN_COLOR))),
                "WorkbookOoxml.add_border record.left.color",
            )
            self.assert_refused(
                lambda: wb.ooxml.add_dxf(DxfInput(font=Font(color=NAN_COLOR))),
                "WorkbookOoxml.add_dxf input.font.color",
            )

    def test_cell_format_tab_colour_and_resolution_name_the_colour(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            self.assert_refused(
                lambda: ws.update_cell_format("B2", font={"color": NAN_COLOR}), "Sheet.update_cell_format font.color"
            )
            self.assert_refused(
                lambda: ws.update_cell_format("B2", fill={"foreground": NAN_COLOR}),
                "Sheet.update_cell_format fill.foreground",
            )
            self.assert_refused(
                lambda: ws.update_cell_format("B2", border={"right": {"color": NAN_COLOR}}),
                "Sheet.update_cell_format border.right.color",
            )
            self.assert_refused(lambda: ws.set_tab_color(NAN_COLOR), "Sheet.set_tab_color color")
            self.assert_refused(lambda: wb.resolve_color(NAN_COLOR, ColorContext(0)), "Workbook.resolve_color spec")

    def test_conditional_format_writes_name_the_colour(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            low = CfValueObject(CfValueObjectType.MIN)
            high = CfValueObject(CfValueObjectType.MAX)
            scale = ws.add_cf_rule(
                CfColorScaleRuleInput(
                    ranges="A1:A4",
                    color_scale=CfColorScaleInput(thresholds=[low, high], colors=["#FF0000", "#00FF00"]),
                )
            )
            bar = ws.add_cf_rule(
                CfDataBarRuleInput(ranges="B1:B4", data_bar=CfDataBarInput(min=low, max=high, fill="#638EC6"))
            )
            self.assert_refused(
                lambda: ws.add_cf_rule(
                    CfExpressionRuleInput(ranges="C1", formula1="TRUE", format=DxfInput(font=Font(color=NAN_COLOR)))
                ),
                "Sheet.add_cf_rule rule.format.font.color",
            )
            self.assert_refused(
                lambda: ws.add_cf_rule(
                    CfColorScaleRuleInput(
                        ranges="D1:D4",
                        color_scale=CfColorScaleInput(thresholds=[low, high], colors=[NAN_COLOR, "#00FF00"]),
                    )
                ),
                "Sheet.add_cf_rule rule.color_scale.colors[0]",
            )
            self.assert_refused(
                lambda: ws.update_cf_rule(scale, color_scale={"colors": [NAN_COLOR, "#00FF00"]}),
                "Sheet.update_cf_rule color_scale.colors[0]",
            )
            self.assert_refused(
                lambda: ws.update_cf_rule(bar, data_bar={"fill": NAN_COLOR}), "Sheet.update_cf_rule data_bar.fill"
            )

    def test_sparkline_writes_name_the_colour(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            sparklines = [SparklineInput(source="Sheet1!A1:D1", location="F1")]
            self.assert_refused(
                lambda: ws.add_sparkline_group(SparklineGroupInput(sparklines=sparklines, color_series=NAN_COLOR)),
                "Sheet.add_sparkline_group spec.color_series",
            )
            group = ws.add_sparkline_group(SparklineGroupInput(sparklines=sparklines))
            self.assert_refused(
                lambda: ws.update_sparkline_group(group, color_high=NAN_COLOR),
                "Sheet.update_sparkline_group color_high",
            )

    def test_shape_writes_name_the_colour(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            self.assert_refused(
                lambda: ws.add_shape(ShapeInput(anchor=_anchor(), fill=ChartFill(color=NAN_COLOR))),
                "Sheet.add_shape spec.fill.color.base",
            )
            self.assert_refused(
                lambda: ws.add_shape(ShapeInput(anchor=_anchor(), line=ChartLine(color=NAN_COLOR))),
                "Sheet.add_shape spec.line.color.base",
            )
            self.assert_refused(
                lambda: ws.add_shape(ShapeInput(anchor=_anchor(), font_color=NAN_COLOR)),
                "Sheet.add_shape spec.font_color.base",
            )
            shape = ws.add_shape(ShapeInput(anchor=_anchor()))
            self.assert_refused(lambda: shape.update(fill={"color": NAN_COLOR}), "Shape.update fill.color.base")
            self.assert_refused(lambda: shape.update(font_color=NAN_COLOR), "Shape.update font_color.base")

    def test_chart_writes_name_the_colour(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_text(0, 1, "S1")
            for row in range(1, 4):
                ws.set_text(row, 0, f"c{row}")
                ws.set_number(row, 1, float(row))
            chart = ws.add_chart(ChartInput(type=ChartPlotType.BAR, range="Sheet1!$A$1:$B$4"))
            fill = {"color": NAN_COLOR}
            self.assert_refused(lambda: chart.update_series(0, 0, fill=fill), "Chart.update_series fill.color.base")
            self.assert_refused(
                lambda: chart.update_series(0, 0, labels={"font_color": NAN_COLOR}),
                "Chart.update_series labels.font_color",
            )
            self.assert_refused(
                lambda: chart.update_point(0, 0, 0, line={"color": NAN_COLOR}), "Chart.update_point line.color.base"
            )
            self.assert_refused(
                lambda: chart.add_series(0, ChartSeriesInput(values="Sheet1!$B$2:$B$4", fill=fill)),
                "Chart.add_series input.fill.color.base",
            )
            self.assert_refused(
                lambda: chart.update_display(chart_area={"fill": fill}),
                "Chart.update_display chart_area.fill.color.base",
            )
            self.assert_refused(
                lambda: chart.update_display(plot_area={"line": {"color": NAN_COLOR}}),
                "Chart.update_display plot_area.line.color.base",
            )


if __name__ == "__main__":
    unittest.main()
