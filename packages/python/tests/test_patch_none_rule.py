"""The ``None`` rule of an ``update_*`` method, for every record of ``tools/api/patch_clear_cases.json``: ``None`` on a
non-clearable key is a ``TypeError`` worded ``<Class.method> <key> must not be None`` (a nested record carries its
path), and a clearable key is seeded, read back set, cleared with ``None`` and read back absent or at the value its
read derives. A record of the table without a row fails the suite.
"""

from __future__ import annotations

import base64
import datetime
import json
import re
import unittest
from dataclasses import dataclass, field
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Callable, Dict, List, Optional

import formulon
from formulon import (
    AnchorKind,
    BlanksAs,
    CellRect,
    CfRuleType,
    ChartAxisKind,
    ChartDataSourceFieldsInput,
    ChartInput,
    ChartLabelPosition,
    ChartLineDash,
    ChartLineEnd,
    ChartLineEndInput,
    ChartLineEndSize,
    ChartLineEndType,
    ChartMarkerSymbol,
    ChartPlotType,
    ChartSourceKind,
    ChartTickLabelPosition,
    Color,
    ColorKind,
    ComparisonOperator,
    DatePeriod,
    DrawingAnchorInput,
    DxfInput,
    Font,
    FontFamily,
    GradientFill,
    GradientStop,
    HorizontalAlign,
    PageOrientation,
    ReadingOrder,
    ShapeInput,
    ShapeTextAlign,
    ShapeTextAnchor,
    ShapeTextVert,
    SparklineAxisType,
    VerticalAlign,
    Workbook,
)

CASES: Dict[str, Dict[str, List[str]]] = json.loads(
    (Path(__file__).resolve().parents[3] / "tools" / "api" / "patch_clear_cases.json").read_text()
)

#: The parameter names that differ from the table's snake_case of the d.ts name.
PY_NAMES = {"split_xtwips": "split_x_twips", "split_ytwips": "split_y_twips", "display_xaxis": "display_x_axis"}


def _py_key(key: str) -> str:
    return PY_NAMES.get(key, key)


#: Seed the opposite of what the getter reads before the patch.
FLIP = object()
#: Expect the value the getter read before the seed.
BEFORE = object()
_UNSET = object()


@dataclass
class Case:
    """A clearable key: seed ``v`` (or flip the pre-read bool) through ``patch(v)``, expect ``want``, then send
    ``clear_patch`` (default ``{key: None}``) and expect ``cleared``. ``make`` replaces the row's setup; ``refused``
    is the message of an ``InvalidArgumentError`` every buildable target raises on the clear."""

    v: Any = None
    get: Optional[Callable[[Any], Any]] = None
    want: Any = _UNSET
    patch: Optional[Callable[[Any], Dict[str, Any]]] = None
    cleared: Any = None
    clear_patch: Optional[Dict[str, Any]] = None
    make: Optional[Callable[[Any, Any], Any]] = None
    refused: Optional[str] = None


@dataclass
class Row:
    """A record reached through one public call: ``call`` and ``path`` build the refusal label; ``make(ws, wb)``
    builds the target ``update(target, patch)`` and ``read(target)`` work on; ``refuse[key]`` replaces ``make`` for a
    refused key whose rule type must use it; ``clear`` seeds each clearable key."""

    call: str
    make: Callable[[Any, Any], Any]
    update: Callable[[Any, Dict[str, Any]], None]
    read: Callable[[Any], Any]
    clear: Dict[str, Case] = field(default_factory=dict)
    path: str = ""
    refuse: Dict[str, Callable[[Any, Any], Any]] = field(default_factory=dict)

    def label(self, key: str) -> str:
        return f"{self.call} {self.path}.{key}" if self.path else f"{self.call} {key}"


def _argb(color: Any) -> Optional[int]:
    return None if color is None else color.argb & 0xFFFFFFFF


def _paint_argb(color: Any) -> Optional[int]:
    """The base colour of a fill or outline ``DrawingColor``."""
    return None if color is None else _argb(color.base)


def _rgb(argb: int) -> Color:
    return Color(kind=ColorKind.RGB, argb=argb)


def _grid(ws: Any) -> None:
    """Sheet1: B1:D1 series names, A2:A5 categories, B2:D5 numbers."""
    for c, name in enumerate(("S1", "S2", "S3")):
        ws.set_text(0, c + 1, name)
    for r, category in enumerate(("a", "b", "c", "d")):
        ws.set_text(r + 1, 0, category)
        for c in range(3):
            ws.set_number(r + 1, c + 1, float((r + 1) * (c + 2)))


def _chart(ws: Any, kind: ChartPlotType = ChartPlotType.BAR) -> Any:
    _grid(ws)
    return ws.add_chart(ChartInput(type=kind, range="Sheet1!A1:D5"))


def _bar_chart(ws: Any, wb: Any) -> Any:
    return _chart(ws)


def _line_chart(ws: Any, wb: Any) -> Any:
    return _chart(ws, ChartPlotType.LINE)


def _scatter_chart(ws: Any, wb: Any) -> Any:
    return _chart(ws, ChartPlotType.SCATTER)


def _first_series(chart: Any) -> Any:
    return chart.get_properties().plots[0].series[0]


def _value_axis(chart: Any) -> Any:
    return next(a for a in chart.get_properties().axes if a.kind == ChartAxisKind.VALUE)


def _literal(*points: Any) -> ChartDataSourceFieldsInput:
    return ChartDataSourceFieldsInput(kind=ChartSourceKind.LITERAL, literal=list(points))


def _points(source: Any) -> List[Any]:
    return [] if source is None else list(source.literal)


def _fill_table(ws: Any) -> None:
    ws.set_text("A1", "Region")
    ws.set_text("B1", "Amount")
    ws.set_text("A2", "East")
    ws.set_number("B2", 10.0)
    ws.set_text("A3", "West")
    ws.set_number("B3", 30.0)


def _table(ws: Any, wb: Any) -> Any:
    _fill_table(ws)
    return ws.add_table(formulon.TableInput(range="A1:B3", name="Tbl"))


def _pivot(ws: Any, wb: Any) -> SimpleNamespace:
    """A pivot over A1:B3: Region on rows (items East, West), a Sum of Amount."""
    _fill_table(ws)
    cache = wb.add_pivot_cache()
    cache.add_field("Region")
    cache.add_field("Amount")
    for item in ("East", "West"):
        cache.add_field_shared_item(0, item)
    for values in ((0, 10.0), (1, 30.0)):
        record = cache.add_record()
        for field_index, value in enumerate(values):
            cache.set_record_value(record, field_index, value)
    pivot = ws.add_pivot(formulon.PivotInput(name="P", cache_id=cache.cache_id, anchor="E1"))
    pivot.set_field_axis("Region", formulon.PivotAxis.ROW)
    pivot.set_field_axis("Amount", formulon.PivotAxis.VALUE)
    pivot.add_data_field(
        formulon.PivotDataFieldInput(name="Sum of Amount", field_index=1, aggregation=formulon.PivotAggregation.SUM)
    )
    return SimpleNamespace(cache=cache, pivot=pivot)


def _format_row(group: str, clear: Dict[str, Case]) -> Row:
    """A cell-format group row: the group's keys are patched and read on B2."""
    return Row(
        call="Sheet.update_cell_format",
        path=group,
        make=lambda ws, wb: ws,
        update=lambda ws, p: ws.update_cell_format("B2", **{group: p}),
        read=lambda ws: getattr(ws.get_cell_format("B2"), group),
        clear=clear,
    )


def _sheet_row(method: str, getter: str, clear: Optional[Dict[str, Case]] = None) -> Row:
    """A row whose patch is the keyword arguments of a sheet method."""
    return Row(
        call=f"Sheet.{method}",
        make=lambda ws, wb: ws,
        update=lambda ws, p: getattr(ws, method)(**p),
        read=lambda ws: getattr(ws, getter)(),
        clear=clear or {},
    )


def _pivot_row(method: str, getter: str, clear: Optional[Dict[str, Case]] = None) -> Row:
    return Row(
        call=f"Pivot.{method}",
        make=_pivot,
        update=lambda t, p: getattr(t.pivot, method)(**p),
        read=lambda t: getattr(t.pivot, getter)(),
        clear=clear or {},
    )


def _cf_maker(rule: Any) -> Callable[[Any, Any], Any]:
    """A sheet with a filler rule (so a second dxf exists) and the format rule ``rule`` on A1:A2."""

    def make(ws: Any, wb: Any) -> Any:
        ws.set_number("A1", 1.0)
        ws.set_number("A2", 5.0)
        ws.add_cf_rule(
            formulon.CfExpressionRuleInput(ranges="E1:E2", formula1="TRUE", format=DxfInput(font=Font(italic=True)))
        )
        return SimpleNamespace(ws=ws, id=ws.add_cf_rule(rule))

    return make


def _cf_payload_maker(rule: Any) -> Callable[[Any, Any], Any]:
    """A sheet whose only rule is the payload rule ``rule``."""
    return lambda ws, wb: SimpleNamespace(ws=ws, id=ws.add_cf_rule(rule))


def _cfvo(kind: int, value: Optional[str] = None, gte: bool = True) -> Any:
    return formulon.CfValueObject(formulon.CfValueObjectType(kind), value, gte)


_BOLD = DxfInput(font=Font(bold=True))
_CELL_IS = _cf_maker(
    formulon.CfCellIsRuleInput(ranges="A1:A2", operator=ComparisonOperator.GREATER_THAN, formula1="3", format=_BOLD)
)
# Every flag is stated, so the read record holds a value the update does not drop as unchanged.
_TOP10 = _cf_maker(formulon.CfTop10RuleInput(ranges="A1:A2", rank=1, percent=True, bottom=True, format=_BOLD))
_AVERAGE = _cf_maker(
    formulon.CfAboveAverageRuleInput(ranges="A1:A2", above_average=False, equal_average=True, std_dev=1.0, format=_BOLD)
)
_COLOR_SCALE = _cf_payload_maker(
    formulon.CfColorScaleRuleInput(
        ranges="A1:A3",
        color_scale=formulon.CfColorScaleInput([_cfvo(1, "0"), _cfvo(1, "100")], [_rgb(0xFFFF0000), _rgb(0xFF00FF00)]),
    )
)
_CF_BAR_FILL = _rgb(0xFF0000FF)
_DATA_BAR = _cf_payload_maker(
    formulon.CfDataBarRuleInput(ranges="A1:A3", data_bar=formulon.CfDataBarInput(_cfvo(3), _cfvo(4), _CF_BAR_FILL))
)
_ICON_SET = _cf_payload_maker(
    formulon.CfIconSetRuleInput(
        ranges="A1:A3",
        icon_set=formulon.CfIconSetInput(formulon.IconSetName.THREE_ARROWS, [_cfvo(1, "33"), _cfvo(1, "67")]),
    )
)

_PNG_1X1 = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)
_PERSON = "{00000000-0000-4000-8000-0000000000A1}"
_COMMENT = "{00000000-0000-4000-8000-000000000001}"
_SPARKLINE_COLORS = ("series", "negative", "axis", "markers", "first", "last", "high", "low")


def _sparkline_group(ws: Any, wb: Any) -> Any:
    _grid(ws)
    ws.add_sparkline_group(
        formulon.SparklineGroupInput(
            type=formulon.SparklineType.LINE, sparklines=[formulon.SparklineInput("Sheet1!A1:D1", "F1")]
        )
    )
    return ws


def _threaded_comment(ws: Any, wb: Any) -> Any:
    wb.add_person(formulon.Person(id=_PERSON, display_name="Alice", user_id="alice", provider_id="None"))
    ws.add_threaded_comment(
        formulon.ThreadedCommentInput(
            id=_COMMENT,
            person_id=_PERSON,
            text="hello world",
            cell="C5",
            created=datetime.datetime(2026, 1, 2, 3, 4, 5),
        )
    )
    return ws


def _column_table(ws: Any, wb: Any) -> Any:
    """Table Tbl over A1:B4 with a totals row: headers Item / Qty, data rows 2..3."""
    ws.set_text("A1", "Item")
    ws.set_text("B1", "Qty")
    for row, qty in ((2, 1.0), (3, 2.0)):
        ws.set_text(f"A{row}", f"r{row}")
        ws.set_number(f"B{row}", qty)
    return ws.add_table(formulon.TableInput(range="A1:B4", name="Tbl", totals_row=True))


def _validation(ws: Any, wb: Any) -> Any:
    validation = formulon.DataValidationInput(
        type=formulon.ValidationType.WHOLE,
        ranges="A1:A3",
        operator=ComparisonOperator.BETWEEN,
        formula1="1",
        formula2="10",
    )
    return SimpleNamespace(ws=ws, id=ws.add_validation(validation))


def _protected_sheet(ws: Any, wb: Any) -> Any:
    ws.set_sheet_protection(formulon.SheetProtectionInput())
    return ws


def _protected_range(ws: Any, wb: Any) -> Any:
    ws.add_protected_range(formulon.ProtectedRangeInput(name="Totals", ranges="B2:C3"))
    return ws


def _labels_chart(ws: Any, wb: Any) -> Any:
    chart = _line_chart(ws, wb)
    chart.update_series(0, 0, labels={"show_value": True})
    return chart


def _protection_seeds() -> Dict[str, Case]:
    return {
        "algorithm_name": Case("SHA-512"),
        "hash_value": Case("aGFzaA=="),
        "salt_value": Case("c2FsdA=="),
        "legacy_password_hash": Case("CC1A"),
    }


ROWS: Dict[str, Row] = {
    "AlignmentPatch": _format_row(
        "alignment",
        {
            "horizontal": Case(HorizontalAlign.CENTER),
            "vertical": Case(VerticalAlign.TOP),
            "wrap_text": Case(FLIP),
            "shrink_to_fit": Case(FLIP),
            "indent": Case(3, patch=lambda v: {"horizontal": HorizontalAlign.LEFT, "indent": v}),
            "text_rotation": Case(45),
            "reading_order": Case(ReadingOrder.RIGHT_TO_LEFT),
            "justify_last_line": Case(
                FLIP, patch=lambda v: {"horizontal": HorizontalAlign.JUSTIFY, "justify_last_line": v}
            ),
            "relative_indent": Case(2),
        },
    ),
    "CellProtectionPatch": _format_row("protection", {"locked": Case(FLIP), "hidden": Case(FLIP)}),
    "FontPatch": _format_row(
        "font",
        {
            # A cleared name or size reads the Normal font's.
            "name": Case("Courier New", cleared=BEFORE),
            "size_pt": Case(17.0, cleared=11.0),
            "bold": Case(FLIP),
            "italic": Case(FLIP),
            "strike": Case(FLIP),
            "outline": Case(FLIP),
            "shadow": Case(FLIP),
            "condense": Case(FLIP),
            "extend": Case(FLIP),
            "family": Case(FontFamily.MODERN),
            "charset": Case(128),
            # A cleared colour reads as the absent colour.
            "color": Case("#123456", get=lambda r: r.color.kind, want=ColorKind.RGB, cleared=ColorKind.NONE),
        },
    ),
    "FillPatch": _format_row(
        "fill",
        {
            "gradient": Case(
                GradientFill(
                    angle_deg=45.0,
                    stops=[GradientStop(0.0, _rgb(0xFFFF0000)), GradientStop(1.0, _rgb(0xFF0000FF))],
                ),
                get=lambda r: r.gradient and r.gradient.angle_deg,
                want=45.0,
            ),
        },
    ),
    "ChartFillPatch": Row(
        call="Chart.update_series",
        path="fill",
        make=_bar_chart,
        update=lambda chart, p: chart.update_series(0, 0, fill=p),
        read=lambda chart: _first_series(chart).fill,
        clear={
            "color": Case("#FF0000", get=lambda r: _paint_argb(r and r.color), want=0xFFFF0000),
            "transparency_pct": Case(
                40, get=lambda r: r and r.transparency_pct, patch=lambda v: {"color": "#FF0000", "transparency_pct": v}
            ),
        },
    ),
    "ChartLinePatch": Row(
        call="Chart.update_series",
        path="line",
        make=_line_chart,
        update=lambda chart, p: chart.update_series(0, 0, line=p),
        read=lambda chart: _first_series(chart).line,
        clear={
            "color": Case("#00FF00", get=lambda r: _paint_argb(r and r.color), want=0xFF00FF00),
            "transparency_pct": Case(
                25, get=lambda r: r and r.transparency_pct, patch=lambda v: {"color": "#00FF00", "transparency_pct": v}
            ),
            "width_pt": Case(3.5, get=lambda r: r and r.width_pt),
            "dash": Case(ChartLineDash.DOT, get=lambda r: r and r.dash),
            "head_end": Case(
                ChartLineEndInput(ChartLineEndType.ARROW, width=ChartLineEndSize.LARGE),
                get=lambda r: r and r.head_end,
                want=ChartLineEnd(ChartLineEndType.ARROW, ChartLineEndSize.LARGE, None),
            ),
            "tail_end": Case(
                ChartLineEndInput(ChartLineEndType.OVAL, length=ChartLineEndSize.SMALL),
                get=lambda r: r and r.tail_end,
                want=ChartLineEnd(ChartLineEndType.OVAL, None, ChartLineEndSize.SMALL),
            ),
        },
    ),
    "ChartMarkerPatch": Row(
        call="Chart.update_series",
        path="marker",
        make=_line_chart,
        update=lambda chart, p: chart.update_series(0, 0, marker=p),
        read=lambda chart: _first_series(chart).marker,
        clear={
            # A cleared marker size reads Excel's default, 5 pt.
            "size_pt": Case(
                11,
                get=lambda r: r and r.size_pt,
                patch=lambda v: {"symbol": ChartMarkerSymbol.CIRCLE, "size_pt": v},
                cleared=5,
            ),
            "fill": Case(
                {"color": "#FF0000"},
                get=lambda r: _paint_argb(r and r.fill and r.fill.color),
                want=0xFFFF0000,
                patch=lambda v: {"symbol": ChartMarkerSymbol.CIRCLE, "fill": v},
            ),
            "line": Case(
                {"color": "#00FF00"},
                get=lambda r: _paint_argb(r and r.line and r.line.color),
                want=0xFF00FF00,
                patch=lambda v: {"symbol": ChartMarkerSymbol.CIRCLE, "line": v},
            ),
        },
    ),
    "ChartLabelsPatch": Row(
        call="Chart.update_series",
        path="labels",
        make=_labels_chart,
        update=lambda chart, p: chart.update_series(0, 0, labels=p),
        read=lambda chart: _first_series(chart).labels,
        clear={
            "separator": Case("; ", get=lambda r: r and r.separator),
            "position": Case(ChartLabelPosition.ABOVE, get=lambda r: r and r.position),
            "number_format": Case("0.00", get=lambda r: r and r.number_format),
            "font_color": Case("#0000FF", get=lambda r: _argb(r and r.font_color), want=0xFF0000FF),
            "font_size_pt": Case(14, get=lambda r: r and r.font_size_pt),
        },
    ),
    "ChartSeriesPatch": Row(
        call="Chart.update_series",
        make=_line_chart,
        update=lambda chart, p: chart.update_series(0, 0, **p),
        read=_first_series,
        clear={
            # A cleared name, category or x source reads as an empty literal.
            "name": Case(_literal("Fixed"), get=lambda r: _points(r.name), want=["Fixed"], cleared=[]),
            "categories": Case(
                _literal("p", "q", "r", "s"), get=lambda r: _points(r.categories), want=["p", "q", "r", "s"], cleared=[]
            ),
            "x": Case(
                _literal(5.0, 6.0, 7.0, 8.0),
                make=_scatter_chart,
                get=lambda r: _points(r.x),
                want=[5.0, 6.0, 7.0, 8.0],
                cleared=[],
            ),
            "marker": Case(
                {"symbol": ChartMarkerSymbol.DIAMOND},
                get=lambda r: r.marker and r.marker.symbol,
                want=ChartMarkerSymbol.DIAMOND,
            ),
            "fill": Case(
                {"color": "#FF0000"},
                make=_bar_chart,
                get=lambda r: _paint_argb(r.fill and r.fill.color),
                want=0xFFFF0000,
            ),
            "line": Case({"color": "#00FF00"}, get=lambda r: _paint_argb(r.line and r.line.color), want=0xFF00FF00),
            # Cleared labels read as no label shown.
            "labels": Case(
                {"show_value": True}, get=lambda r: bool(r.labels and r.labels.show_value), want=True, cleared=False
            ),
        },
    ),
    "ChartPointPatch": Row(
        call="Chart.update_point",
        make=_line_chart,
        update=lambda chart, p: chart.update_point(0, 0, 1, **p),
        read=lambda chart: next((p for p in _first_series(chart).points if p.index == 1), None),
        clear={
            "marker": Case(
                {"symbol": ChartMarkerSymbol.STAR},
                get=lambda r: r and r.marker and r.marker.symbol,
                want=ChartMarkerSymbol.STAR,
            ),
            "fill": Case(
                {"color": "#FF0000"},
                make=_bar_chart,
                get=lambda r: _paint_argb(r and r.fill and r.fill.color),
                want=0xFFFF0000,
            ),
            "line": Case(
                {"color": "#00FF00"}, get=lambda r: _paint_argb(r and r.line and r.line.color), want=0xFF00FF00
            ),
        },
    ),
    "ChartPlotPatch": Row(
        call="Chart.update_plot",
        make=_bar_chart,
        update=lambda chart, p: chart.update_plot(0, **p),
        read=lambda chart: chart.get_properties().plots[0],
    ),
    "ChartAxisPatch": Row(
        call="Chart.update_axis",
        make=_bar_chart,
        update=lambda chart, p: chart.update_axis(_value_axis(chart).id, **p),
        read=_value_axis,
        clear={
            "title": Case("Amount", get=lambda r: r.title and r.title.text),
            "min": Case(1.0),
            "max": Case(100.0),
            "major_unit": Case(5.0),
            "minor_unit": Case(0.5),
            "number_format": Case("0.00"),
            "log_base": Case(10.0),
            # A cleared tick-label position reads Excel's default, next to the axis.
            "tick_label_position": Case(ChartTickLabelPosition.LOW, cleared=ChartTickLabelPosition.NEXT_TO),
        },
    ),
    "ChartLegendPatch": Row(
        call="Chart.update_legend",
        make=_bar_chart,
        update=lambda chart, p: chart.update_legend(**p),
        read=lambda chart: chart.get_properties().legend,
    ),
    "ChartDisplayPatch": Row(
        call="Chart.update_display",
        make=_bar_chart,
        update=lambda chart, p: chart.update_display(**p),
        read=lambda chart: chart.get_properties(),
        clear={
            "blanks_as": Case(BlanksAs.SPAN),
            # A cleared flag reads Excel's default: plot visible cells only.
            "plot_visible_only": Case(
                FLIP, get=lambda r: True if r.plot_visible_only is None else r.plot_visible_only, cleared=True
            ),
            # Only True is stored; False and None both remove the setting, which reads back None.
            "na_as_blank": Case(True),
            "style": Case(26),
        },
    ),
    "ChartAreaPaintPatch": Row(
        call="Chart.update_display",
        path="chart_area",
        make=_bar_chart,
        update=lambda chart, p: chart.update_display(chart_area=p),
        read=lambda chart: chart.get_properties().chart_area,
        clear={
            "fill": Case({"color": "#FF0000"}, get=lambda r: _paint_argb(r.fill and r.fill.color), want=0xFFFF0000),
            "line": Case({"color": "#00FF00"}, get=lambda r: _paint_argb(r.line and r.line.color), want=0xFF00FF00),
        },
    ),
    "IterativeSettingsPatch": Row(
        call="Workbook.update_iterative",
        make=lambda ws, wb: wb,
        update=lambda wb, p: wb.update_iterative(**p),
        read=lambda wb: wb.get_iterative(),
    ),
    "TableStyleDefaultsPatch": Row(
        call="Workbook.update_table_style_defaults",
        make=lambda ws, wb: wb,
        update=lambda wb, p: wb.update_table_style_defaults(**p),
        read=lambda wb: wb.get_table_style_defaults(),
        clear={"table_style_name": Case("TableStyleLight3"), "pivot_style_name": Case("PivotStyleLight12")},
    ),
    "PageSetupPatch": _sheet_row(
        "update_page_setup", "get_page_setup", {"orientation": Case(PageOrientation.LANDSCAPE)}
    ),
    "PageMarginsPatch": _sheet_row("update_page_margins", "get_page_margins"),
    "PrintOptionsPatch": _sheet_row("update_print_options", "get_print_options"),
    "HeaderFooterPatch": _sheet_row(
        "update_header_footer",
        "get_header_footer",
        {
            "odd_header": Case("&CHead"),
            "odd_footer": Case("&CFoot"),
            "even_header": Case("&CEvenHead", patch=lambda v: {"different_odd_even": True, "even_header": v}),
            "even_footer": Case("&CEvenFoot", patch=lambda v: {"different_odd_even": True, "even_footer": v}),
            "first_header": Case("&CFirstHead", patch=lambda v: {"different_first": True, "first_header": v}),
            "first_footer": Case("&CFirstFoot", patch=lambda v: {"different_first": True, "first_footer": v}),
        },
    ),
    "SheetViewPatch": _sheet_row("update_view", "get_view"),
    "SheetFormatDefaultsPatch": _sheet_row(
        "update_format_defaults",
        "get_format_defaults",
        {"default_column_width_chars": Case(12.5), "default_row_height_pt": Case(21.0)},
    ),
    "SheetProtectionPatch": Row(
        call="Sheet.update_sheet_protection",
        make=_protected_sheet,
        update=lambda ws, p: ws.update_sheet_protection(**p),
        read=lambda ws: ws.get_sheet_protection(),
        # A cleared spin count reads as its absent value 0.
        clear={**_protection_seeds(), "spin_count": Case(100000, cleared=0)},
    ),
    "ProtectedRangePatch": Row(
        call="Sheet.update_protected_range",
        make=_protected_range,
        update=lambda ws, p: ws.update_protected_range(0, **p),
        read=lambda ws: ws.list_protected_ranges()[0],
        clear={**_protection_seeds(), "security_descriptor": Case("O:BAG:BA")},
    ),
    "DataValidationPatch": Row(
        call="Sheet.update_validation",
        make=_validation,
        update=lambda t, p: t.ws.update_validation(t.id, **p),
        read=lambda t: t.ws.get_validation(t.id),
        clear={
            "formula1": Case("2", want="=2"),
            "formula2": Case("20", want="=20"),
            "error_title": Case("Bad"),
            "error_message": Case("Not allowed"),
            "prompt_title": Case("Hint"),
            "prompt_message": Case("Enter 1 to 10"),
        },
    ),
    "ConditionalFormatPatch": Row(
        call="Sheet.update_cf_rule",
        make=_CELL_IS,
        update=lambda t, p: t.ws.update_cf_rule(t.id, **p),
        read=lambda t: t.ws.get_cf_rule(t.id),
        # A key the rule's type leaves unset reads None, which the update drops as unchanged; each key is refused
        # on a rule whose type sets it.
        refuse={
            "rank": _TOP10,
            "percent": _TOP10,
            "bottom": _TOP10,
            "above_average": _AVERAGE,
            "equal_average": _AVERAGE,
            "std_dev": _AVERAGE,
            "text": _cf_maker(
                formulon.CfTextRuleInput(ranges="A1:A2", type=CfRuleType.CONTAINS_TEXT, text="ab", format=_BOLD)
            ),
            "time_period": _cf_maker(
                formulon.CfTimePeriodRuleInput(ranges="A1:A2", time_period=DatePeriod.TODAY, format=_BOLD)
            ),
            "color_scale": _COLOR_SCALE,
            "data_bar": _DATA_BAR,
            "icon_set": _ICON_SET,
        },
        clear={
            "dxf_index": Case(0),
            # formula2 is optional on a cell-is rule outside between / not-between.
            "formula2": Case("9", want="=9"),
            # A cell-is rule requires formula1, so its clear is refused.
            "formula1": Case(refused="formula1 is required by the rule type"),
        },
    ),
    "CfDataBarPatch": Row(
        call="Sheet.update_cf_rule",
        path="data_bar",
        make=_DATA_BAR,
        update=lambda t, p: t.ws.update_cf_rule(t.id, data_bar=p),
        read=lambda t: t.ws.get_cf_rule(t.id).data_bar,
        # A cleared key reads Excel's default; an unstated negative fill reads as the bar's own fill.
        clear={
            "show_value": Case(FLIP, cleared=True),
            "min_length_pct": Case(20, cleared=10),
            "max_length_pct": Case(80, cleared=90),
            "gradient": Case(FLIP, cleared=True),
            "axis_position": Case(
                formulon.CfDataBarAxisPosition.MIDDLE, cleared=formulon.CfDataBarAxisPosition.AUTOMATIC
            ),
            "negative_fill": Case(_rgb(0xFFFF0000), cleared=_CF_BAR_FILL),
            "border": Case(_rgb(0xFF00FF00)),
            "negative_border": Case(_rgb(0xFF010101)),
            "axis_color": Case(_rgb(0xFF090909), cleared=_rgb(0xFF000000)),
            "direction": Case(formulon.CfDataBarDirection.RIGHT_TO_LEFT, cleared=formulon.CfDataBarDirection.CONTEXT),
        },
    ),
    "CfIconSetPatch": Row(
        call="Sheet.update_cf_rule",
        path="icon_set",
        make=_ICON_SET,
        update=lambda t, p: t.ws.update_cf_rule(t.id, icon_set=p),
        read=lambda t: t.ws.get_cf_rule(t.id).icon_set,
        # A cleared key reads Excel's default; an unstated floor is a percent threshold of 0.
        clear={
            "show_value": Case(FLIP, cleared=True),
            "percent": Case(FLIP, cleared=True),
            "floor": Case(_cfvo(0, "5", gte=False), cleared=_cfvo(1, "0")),
            "icons": Case([formulon.CfIcon(formulon.IconSetName.THREE_FLAGS, i) for i in range(3)]),
        },
    ),
    "SparklineGroupPatch": Row(
        call="Sheet.update_sparkline_group",
        make=_sparkline_group,
        update=lambda ws, p: ws.update_sparkline_group(0, **p),
        read=lambda ws: ws.list_sparkline_groups()[0],
        clear={
            **{
                f"color_{name}": Case(
                    "#CC3300", get=lambda r, key=f"color_{name}": _argb(getattr(r, key)), want=0xFFCC3300
                )
                for name in _SPARKLINE_COLORS
            },
            "manual_min": Case(-2.5, patch=lambda v: {"min_axis_type": SparklineAxisType.CUSTOM, "manual_min": v}),
            "manual_max": Case(7.5, patch=lambda v: {"max_axis_type": SparklineAxisType.CUSTOM, "manual_max": v}),
            # A date axis range is stored with the date axis switched on.
            "date_axis_range": Case(
                "Sheet1!A3:D3",
                get=lambda r: r.date_axis_range and r.date_axis_range.rect,
                want=CellRect(2, 0, 2, 3),
                patch=lambda v: {"date_axis": True, "date_axis_range": v},
            ),
        },
    ),
    "ThreadedCommentPatch": Row(
        call="Sheet.update_threaded_comment",
        make=_threaded_comment,
        update=lambda ws, p: ws.update_threaded_comment(_COMMENT, **p),
        read=lambda ws: ws.get_threaded_comment(_COMMENT),
    ),
    "TablePatch": Row(
        call="Table.update",
        make=_table,
        update=lambda table, p: table.update(**p),
        read=lambda table: table.get_properties(),
    ),
    "TableColumnPatch": Row(
        call="Table.update",
        path="columns[1]",
        make=_column_table,
        update=lambda table, p: table.update(columns=[formulon.TableColumnPatch(), formulon.TableColumnPatch(**p)]),
        read=lambda table: table.get_properties().columns[1],
        clear={
            # A cleared totals function reads as NONE.
            "totals_row_function": Case(
                formulon.TableTotalsRowFunction.MAX, cleared=formulon.TableTotalsRowFunction.NONE
            ),
            "totals_row_label": Case("Total"),
            # A totals formula is stored only under a custom function, so its clear also leaves custom.
            "totals_row_formula": Case(
                "=5",
                patch=lambda v: {
                    "totals_row_function": formulon.TableTotalsRowFunction.CUSTOM,
                    "totals_row_formula": v,
                },
                clear_patch={"totals_row_function": formulon.TableTotalsRowFunction.MAX, "totals_row_formula": None},
            ),
            "calculated_formula": Case("=[@Qty]*10"),
        },
    ),
    "TableStyleOptionsPatch": Row(
        call="Table.update_style_options",
        make=_table,
        update=lambda table, p: table.update_style_options(**p),
        read=lambda table: table.get_style_options(),
        clear={"style_name": Case("TableStyleLight9", get=lambda r: r and r.style_name)},
    ),
    "PivotStyleOptionsPatch": _pivot_row(
        "update_style_options",
        "get_style_options",
        {"style_name": Case("PivotStyleMedium5", get=lambda r: r and r.style_name)},
    ),
    "PivotGrandTotalsPatch": _pivot_row("update_grand_totals", "get_grand_totals"),
    "PivotOptionsPatch": _pivot_row(
        "update_options",
        "get_options",
        {
            "error_caption": Case("Oops", patch=lambda v: {"show_error": True, "error_caption": v}),
            "missing_caption": Case("none", patch=lambda v: {"show_missing": True, "missing_caption": v}),
            "alt_text": Case("Alt"),
            "alt_text_summary": Case("Summary"),
            "grand_total_caption": Case("Everything"),
        },
    ),
    "PivotCacheOptionsPatch": Row(
        call="PivotCache.update_options",
        make=_pivot,
        update=lambda t, p: t.cache.update_options(**p),
        read=lambda t: t.cache.get_options(),
        clear={"missing_items_limit": Case(5)},
    ),
    "PivotFieldPatch": Row(
        call="Pivot.update_field",
        make=_pivot,
        update=lambda t, p: t.pivot.update_field(0, **p),
        read=lambda t: t.pivot.get_field(0),
        clear={
            "custom_name": Case("Territory"),
            "number_format": Case("0.00"),
            "sort_by_field": Case(
                "Sum of Amount",
                patch=lambda v: {"sort_order": formulon.PivotSortOrder.ASCENDING, "sort_by_field": v},
            ),
        },
    ),
    "PivotItemPatch": Row(
        call="Pivot.update_field_item",
        make=_pivot,
        update=lambda t, p: t.pivot.update_field_item(0, 0, **p),
        read=lambda t: t.pivot.get_field_item(0, 0),
        clear={"caption": Case("Eastern")},
    ),
    # The common drawing keys, reached through a picture.
    "DrawingPatch": Row(
        call="Picture.update",
        make=lambda ws, wb: ws.add_picture(_PNG_1X1),
        update=lambda picture, p: picture.update(**p),
        read=lambda picture: picture.get_drawing_properties(),
        clear={"description": Case("Alt text")},
    ),
    "PicturePatch": Row(
        call="Picture.update",
        make=lambda ws, wb: ws.add_picture(_PNG_1X1),
        update=lambda picture, p: picture.update(**p),
        read=lambda picture: picture.get_properties(),
    ),
    "ShapePatch": Row(
        call="Shape.update",
        # The text gives the character keys a run to be written to.
        make=lambda ws, wb: ws.add_shape(
            ShapeInput(
                anchor=DrawingAnchorInput(kind=AnchorKind.TWO_CELL, from_row=1, from_col=1, to_row=5, to_col=4),
                text="Text",
            )
        ),
        update=lambda shape, p: shape.update(**p),
        read=lambda shape: shape.get_properties(),
        clear={
            "text_vert": Case(ShapeTextVert.VERT270),
            "text_anchor": Case(ShapeTextAnchor.CENTER),
            "text_align": Case(ShapeTextAlign.RIGHT),
            "text_inset_left_pt": Case(10.0),
            "text_inset_top_pt": Case(11.0),
            "text_inset_right_pt": Case(12.0),
            "text_inset_bottom_pt": Case(13.0),
            "font_size_pt": Case(14.0),
            "font_color": Case(_rgb(0xFFFF0000), get=lambda r: _paint_argb(r.font_color), want=0xFFFF0000),
            "fill": Case({"color": "#FF0000"}, get=lambda r: _paint_argb(r.fill and r.fill.color), want=0xFFFF0000),
            "line": Case({"color": "#00FF00"}, get=lambda r: _paint_argb(r.line and r.line.color), want=0xFF00FF00),
        },
    ),
    "SlicerPatch": Row(
        call="Slicer.update",
        make=lambda ws, wb: ws.add_slicer(
            _table(ws, wb),
            0,
            formulon.SlicerInput(anchor=DrawingAnchorInput(from_row=20, from_col=3, to_row=30, to_col=5)),
        ),
        update=lambda slicer, p: slicer.update(**p),
        read=lambda slicer: slicer.get_properties(),
        clear={"style_name": Case("SlicerStyleLight3")},
    ),
}

#: Records no public call reaches, each with the reason.
SKIPS: Dict[str, str] = {}


def _refuses(test: unittest.TestCase, record: str) -> None:
    row = ROWS[record]
    for key in map(_py_key, CASES[record]["non_clearable"]):
        with test.subTest(key=key), Workbook.create_default() as wb:
            target = row.refuse.get(key, row.make)(wb.sheet(0), wb)
            with test.assertRaises(TypeError) as caught:
                row.update(target, {key: None})
            test.assertEqual(str(caught.exception), f"{row.label(key)} must not be None")


def _clears(test: unittest.TestCase, record: str) -> None:
    row = ROWS[record]
    for key in map(_py_key, CASES[record]["clearable"]):
        case = row.clear.get(key)
        if case is None:
            continue
        with test.subTest(key=key), Workbook.create_default() as wb:
            target = (case.make or row.make)(wb.sheet(0), wb)
            get = case.get or (lambda r, key=key: getattr(r, key))
            before = get(row.read(target))
            if case.refused is not None:
                with test.assertRaises(formulon.InvalidArgumentError) as caught:
                    row.update(target, {key: None})
                test.assertIn(case.refused, str(caught.exception))
                test.assertEqual(get(row.read(target)), before, f"{key} changed on a refused clear")
                continue
            value = (not before) if case.v is FLIP else case.v
            want = value if case.want is _UNSET else case.want
            cleared = before if case.cleared is BEFORE else case.cleared
            test.assertNotEqual(want, cleared, f"{key}: the seed must differ from the cleared value")
            row.update(target, case.patch(value) if case.patch else {key: value})
            test.assertEqual(get(row.read(target)), want, f"{key} was not stored")
            row.update(target, case.clear_patch if case.clear_patch is not None else {key: None})
            test.assertEqual(get(row.read(target)), cleared, f"None did not clear {key}")


class RecordCoverageTest(unittest.TestCase):
    def test_every_record_has_a_row(self) -> None:
        missing = sorted(set(CASES) - set(ROWS) - set(SKIPS))
        self.assertEqual(missing, [], f"records without a row: {', '.join(missing)}")

    def test_no_row_or_skip_names_a_record_the_table_lacks(self) -> None:
        self.assertEqual(sorted((set(ROWS) | set(SKIPS)) - set(CASES)), [])

    def test_each_row_seeds_exactly_its_clearable_keys(self) -> None:
        for record, row in ROWS.items():
            if record in CASES:
                with self.subTest(record=record):
                    self.assertEqual(sorted(row.clear), sorted(map(_py_key, CASES[record]["clearable"])))


class NoneRuleTest(unittest.TestCase):
    """Two generated tests per record: the refusals of its non-clearable keys and the clears of the rest."""


def _attach() -> None:
    for record in ROWS:
        if record not in CASES:
            continue
        stem = re.sub(r"(?<!^)(?=[A-Z])", "_", record).lower()
        setattr(NoneRuleTest, f"test_{stem}__refuses_none", lambda self, r=record: _refuses(self, r))
        setattr(NoneRuleTest, f"test_{stem}__none_clears", lambda self, r=record: _clears(self, r))


_attach()


if __name__ == "__main__":
    unittest.main()
