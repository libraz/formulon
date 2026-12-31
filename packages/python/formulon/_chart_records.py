"""The chart records: properties, plots, series, points, axes, titles, legends, labels, markers and area paint,
the chart data and source reads, and the chart patches and inputs.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, TypedDict, Union

from ._coordinates import SheetRect
from ._drawing_records import (  # noqa: F401 -- ChartInput's inherited anchor field is annotated with it
    DrawingAnchorInput,
    DrawingPlacementInput,
)
from ._enums import (
    BlanksAs,
    ChartAxisCrosses,
    ChartAxisKind,
    ChartAxisPosition,
    ChartBarDirection,
    ChartDomain,
    ChartExtendedLayout,
    ChartGrouping,
    ChartLabelPosition,
    ChartLegendPosition,
    ChartMarkerSymbol,
    ChartPlotType,
    ChartPointState,
    ChartRole,
    ChartSeriesDirection,
    ChartSourceKind,
    ChartTickLabelPosition,
    ChartTitleKind,
)
from ._paint_records import ChartFill, ChartFillPatch, ChartLine, ChartLinePatch
from ._style_records import Color, ColorInput


@dataclass(frozen=True)
class ChartDataSource:
    """One series input: ``kind`` is ``NONE``, ``REF`` (``formula`` set) or ``LITERAL`` (``literal`` set)."""

    #: Whether the input is empty, a range reference or literal points.
    kind: ChartSourceKind
    #: The reference text of a range-reference input, leading ``=`` included; empty for another kind.
    formula: str
    #: The literal points of a literal input, numbers or strings in order; empty for another kind.
    literal: List[Union[float, str]]


@dataclass(frozen=True)
class ChartDataSourceFieldsInput:
    """The record form of a series input: a :class:`ChartDataSource` whose ``formula`` and ``literal`` may be left out.

    A :class:`ChartDataSource` read back passes as is.
    """

    #: Whether the input is empty, a range reference or literal points.
    kind: ChartSourceKind
    #: The reference text of a range-reference input, leading ``=`` optional; required of a ``REF`` source, omitted
    #: or ``None`` for another kind.
    formula: Optional[str] = None
    #: The literal points of a literal input, numbers or strings in order; required of a ``LITERAL`` source, omitted
    #: or ``None`` for another kind.
    literal: Optional[Sequence[Union[float, str]]] = None


@dataclass(frozen=True)
class ChartTitle:
    """A chart or axis title.

    A ``TEXT`` title needs ``text``.
    """

    #: Whether the title is absent, automatic, literal text or a cell reference.
    kind: ChartTitleKind
    #: The flattened rich text of a text title; ``None`` for another kind.
    text: Optional[str] = None
    #: The reference of a reference title, leading ``=`` included on read and optional on input; ``None`` for
    #: another kind. On input every A1 area names its sheet (an area without one is refused with
    #: ``StatusCode.IO_CHART_INVALID_REFERENCE``), and is stored ``$``-absolute as a series reference is;
    #: the whitespace a series reference refuses is refused here too.
    formula: Optional[str] = None


@dataclass(frozen=True)
class ChartAreaPaint:
    """The paint of the chart area or the plot area; a ``None`` member is stated by the file as nothing and the chart
    style supplies it."""

    #: The area's fill.
    fill: Optional[ChartFill]
    #: The area's outline.
    line: Optional[ChartLine]


@dataclass(frozen=True)
class ChartMarker:
    """Series or point marker; ``size_pt`` is in points."""

    #: The marker symbol.
    symbol: ChartMarkerSymbol
    #: The marker size in points; ``None`` when the marker states none.
    size_pt: Optional[int]
    #: The marker fill; ``None`` when the marker states none of its own.
    fill: ChartFill
    #: The marker outline; ``None`` when the marker states none of its own.
    line: ChartLine


@dataclass(frozen=True)
class ChartLabels:
    """Data labels of a series."""

    #: ``True`` when the label shows the point value.
    show_value: bool
    #: ``True`` when the label shows the category name.
    show_category: bool
    #: ``True`` when the label shows the series name.
    show_series: bool
    #: ``True`` when the label shows the percentage of the whole (pie-type plots).
    show_percent: bool
    #: ``True`` when the label shows the legend key.
    show_legend_key: bool
    #: The text placed between the label parts; ``None`` when the chart states none.
    separator: Optional[str]
    #: Where the label sits relative to its point; ``None`` when the chart states none.
    position: Optional[ChartLabelPosition]
    #: The number format code of the label; ``None`` when the chart states none.
    number_format: Optional[str]
    #: ``True`` when the label number format follows the source cells.
    source_linked: bool
    #: The label font colour; ``None`` when the chart states none.
    font_color: Optional[Color]
    #: The label font size in points; ``None`` when the chart states none.
    font_size_pt: Optional[float]
    #: ``True`` when the labels are deleted (c:delete) for the series.
    deleted: bool


@dataclass(frozen=True)
class ChartPoint:
    """One formatted data point (``c:dPt``)."""

    #: The 0-based index of the data point within its series.
    index: int
    #: The point fill; ``None`` when the point states none of its own.
    fill: Optional[ChartFill]
    #: The point outline; ``None`` when the point states none of its own.
    line: Optional[ChartLine]
    #: The point marker; ``None`` when the point states none of its own.
    marker: Optional[ChartMarker]


@dataclass(frozen=True)
class ChartSeries:
    """One series of a plot group; ``series_id`` is its ``c:idx``, the key the series methods take."""

    #: The series' ``c:idx``, the key the series update and remove operations take.
    series_id: int
    #: The plotting order of the series within the chart (``c:order``).
    order: int
    #: ``True`` when the chart filter hides the series.
    filtered: bool
    #: The input that supplies the series name.
    name: ChartDataSource
    #: The input that supplies the category labels.
    categories: ChartDataSource
    #: The input that supplies the values of a category plot.
    values: ChartDataSource
    #: The input that supplies the x values of a scatter or bubble series.
    x: ChartDataSource
    #: The input that supplies the y values of a scatter or bubble series.
    y: ChartDataSource
    #: The input that supplies the bubble sizes of a bubble series.
    size: ChartDataSource
    #: The series fill; ``None`` when the series states none of its own.
    fill: Optional[ChartFill]
    #: The series outline; ``None`` when the series states none of its own.
    line: Optional[ChartLine]
    #: The series marker; ``None`` when the series has none.
    marker: Optional[ChartMarker]
    #: ``True`` when a line or scatter series draws a smoothed line; ``None`` when the series states none.
    smooth: Optional[bool]
    #: The formatted data points of the series.
    points: List[ChartPoint]
    #: The data labels of the series; ``None`` when the series has none.
    labels: Optional[ChartLabels]


@dataclass(frozen=True)
class ChartPlot:
    """One plot group."""

    #: The plot type of the group.
    type: ChartPlotType
    #: The series layout of an extended plot; ``None`` for any other plot type.
    extended_layout: Optional[ChartExtendedLayout]
    #: Whether bars run vertically (column) or horizontally; ``None`` outside the bar family or when the file omits it.
    bar_direction: Optional[ChartBarDirection]
    #: How the series are stacked or grouped (standard, stacked, percent-stacked); ``None`` when the plot type has none.
    grouping: Optional[ChartGrouping]
    #: ``True`` when each point of a single-series plot takes its own colour.
    vary_colors: bool
    #: The gap between bar clusters as a percentage of the bar width; ``None`` when the plot type has none.
    gap_width_pct: Optional[int]
    #: The overlap between bars of a cluster as a percentage of the bar width; ``None`` when the plot type has none.
    overlap_pct: Optional[int]
    #: The doughnut hole size as a percentage of the doughnut diameter; ``None`` when the plot type has none.
    hole_size_pct: Optional[int]
    #: The angle in degrees of the first pie or doughnut slice; ``None`` when the plot type has none.
    first_slice_angle_deg: Optional[int]
    #: The ids of the axes the plot group uses.
    axis_ids: List[int]
    #: The series of the plot group, in order.
    series: List[ChartSeries]


@dataclass(frozen=True)
class ChartAxis:
    """One axis; ``crosses_at`` is ``None`` unless ``crosses`` is ``AT``, and ``title`` is ``None`` without a title."""

    #: The axis id (c:axId) that ``cross_axis`` and a plot group's axis ids refer to.
    id: int
    #: The kind of the axis (category, value, date or series).
    kind: ChartAxisKind
    #: The side of the plot area the axis sits on.
    position: ChartAxisPosition
    #: ``True`` when the axis is shown; ``False`` for a deleted axis (``c:delete``).
    visible: bool
    #: The id of the axis this axis crosses.
    cross_axis: int
    #: Where this axis crosses its cross axis (automatic, minimum, maximum or at ``crosses_at``); ``None`` when the file
    #: omits it.
    crosses: Optional[ChartAxisCrosses]
    #: The value on the cross axis where this axis crosses; ``None`` unless ``crosses`` is the at-value kind.
    crosses_at: Optional[float]
    #: The fixed minimum of the axis scale; ``None`` when it is automatic.
    min: Optional[float]
    #: The fixed maximum of the axis scale; ``None`` when it is automatic.
    max: Optional[float]
    #: The fixed distance between major ticks; ``None`` when it is automatic.
    major_unit: Optional[float]
    #: The fixed distance between minor ticks; ``None`` when it is automatic.
    minor_unit: Optional[float]
    #: The base of a logarithmic scale; ``None`` for a linear axis.
    log_base: Optional[float]
    #: ``True`` when the axis runs in reverse order.
    reversed: bool
    #: The number format code of the tick labels; ``None`` when the axis states none. A value axis over a category plot
    #: whose format follows the source cells reads the code of the first cell of its first series' values, ``General``
    #: when that cell has none, as it draws and saves.
    number_format: Optional[str]
    #: ``True`` when the tick label number format follows the source cells.
    source_linked: bool
    #: The axis title; ``None`` when the axis has none.
    title: Optional[ChartTitle]
    #: ``True`` when major gridlines are drawn.
    major_gridlines: bool
    #: ``True`` when minor gridlines are drawn.
    minor_gridlines: bool
    #: Where the tick labels sit relative to the axis; ``None`` when the axis element is absent.
    tick_label_position: Optional[ChartTickLabelPosition]


@dataclass(frozen=True)
class ChartAxisKey:
    """An axis addressed by its kind within plot group ``plot`` (the first by default)."""

    #: The kind of axis to address.
    kind: ChartAxisKind
    #: The 0-based position of the plot group; 0 when omitted.
    plot: int = 0


#: An axis id, a :class:`ChartAxisKind` (the first plot group's axis of that kind) or a :class:`ChartAxisKey`.
ChartAxisRef = Union[int, ChartAxisKind, ChartAxisKey]


@dataclass(frozen=True)
class ChartLegend:
    """Legend state; ``hidden_entries`` lists the ``c:idx`` of series whose legend entry is hidden.

    ``position`` and ``overlay`` are required; an omitted ``hidden_entries`` hides no entry.
    """

    #: Where the legend sits relative to the plot.
    position: ChartLegendPosition
    #: ``True`` when the legend overlays the plot area.
    overlay: bool
    #: The ``c:idx`` values of the series whose legend entry is hidden.
    hidden_entries: List[int] = field(default_factory=list)


@dataclass(frozen=True)
class ChartSource:
    """The rectangle every series was split from and how it was split."""

    #: The rectangle every series was split from.
    range: SheetRect
    #: Whether the series run along rows or columns of ``range``.
    direction: ChartSeriesDirection
    #: ``True`` when the first row of ``range`` holds series or category names rather than data.
    header_row: bool
    #: ``True`` when the first column of ``range`` holds series or category names rather than data.
    header_column: bool


@dataclass
class ChartSourceInput:
    """A chart source :meth:`Chart.set_source` takes. A :class:`ChartSource` read back is accepted in its
    place. ``None`` on ``direction`` takes its default.
    """

    #: The source range, a rectangle or an A1 range (an unqualified one resolves on the chart's sheet), whose text is
    #: taken as in :class:`ChartInput`.
    range: Union[SheetRect, str]
    #: Whether the series run along rows or columns of the range; automatic when omitted.
    direction: ChartSeriesDirection = ChartSeriesDirection.AUTO
    #: ``True`` when the first row holds names; ``None`` or omitted follows Excel's detection.
    header_row: Optional[bool] = None
    #: ``True`` when the first column holds names; ``None`` or omitted follows Excel's detection.
    header_column: Optional[bool] = None


@dataclass(frozen=True)
class ChartFilter:
    """The series and categories a chart filter hides, as ``c:idx`` / category indices; both empty when unfiltered."""

    #: The ``c:idx`` values of the series the filter hides.
    hidden_series: List[int] = field(default_factory=list)
    #: The 0-based indexes of the categories the filter hides.
    hidden_categories: List[int] = field(default_factory=list)


@dataclass
class ChartInput(DrawingPlacementInput):
    """A chart :meth:`Sheet.add_chart` creates; the name, description, visibility and ``anchor`` are those of
    :class:`DrawingPlacementInput`.

    The anchor reads as for :meth:`Sheet.add_picture`, except that a zero ``width_emu`` or ``height_emu`` means
    Excel's default 360 x 216 pt frame and an omitted anchor kind is two-cell. ``None`` on ``grouping`` or
    ``direction`` takes its default.
    """

    #: The plot type of the new chart: bar, line, area, pie, doughnut or scatter.
    type: ChartPlotType = field(kw_only=True)
    #: The source range, a rectangle or an A1 range (an unqualified one resolves on the receiving sheet). Whitespace
    #: beside its ``:`` or at its end is dropped; a tab or carriage return is
    #: ``StatusCode.IO_CHART_INVALID_REFERENCE``.
    range: Union[SheetRect, str] = field(kw_only=True)
    #: Whether bars run vertically (column) or horizontally; applies to bar plots only, column when omitted.
    bar_direction: Optional[ChartBarDirection] = None
    #: How the series are stacked or grouped; applies to bar, line and area plots.
    grouping: ChartGrouping = ChartGrouping.CLUSTERED
    #: Whether the series run along rows or columns of the source range; automatic when omitted.
    direction: ChartSeriesDirection = ChartSeriesDirection.AUTO
    #: ``True`` when the first row of the source holds names; ``None`` or omitted follows Excel's detection.
    header_row: Optional[bool] = None
    #: ``True`` when the first column of the source holds names; ``None`` or omitted follows Excel's detection.
    header_column: Optional[bool] = None
    #: The chart title; omitted is Excel's automatic title, ``None`` is no title, and empty text is rejected.
    title: Union[str, ChartTitle, None] = ChartTitle(ChartTitleKind.AUTO)
    #: The legend position; omitted is the bottom (Excel's default for a new chart), ``None`` is no legend.
    legend: Optional[ChartLegendPosition] = ChartLegendPosition.BOTTOM


@dataclass(frozen=True)
class ChartProperties:
    """The typed view of a chart (:meth:`Chart.get_properties`); the anchor, name and description are on
    :class:`DrawingProperties`.
    """

    #: The id of the chart's drawing object on its sheet.
    object_id: int
    #: ``True`` for an extended (``cx:``) chart.
    is_extended: bool
    #: ``True`` when the chart is bound to a pivot table.
    is_pivot_chart: bool
    #: ``True`` when the chart lives on a chartsheet rather than as an embedded object.
    on_chartsheet: bool
    #: The chart title; ``None`` when the chart has none.
    title: Optional[ChartTitle]
    #: ``True`` when the automatic title is deleted; ``None`` when the chart states none.
    auto_title_deleted: Optional[bool]
    #: The chart legend; ``None`` when the chart has none.
    legend: Optional[ChartLegend]
    #: How empty cells are plotted (gap, zero or span); ``None`` when the file omits it.
    blanks_as: Optional[BlanksAs]
    #: ``True`` when only visible cells are plotted; ``None`` when the chart states none.
    plot_visible_only: Optional[bool]
    #: The chart style number (1..48); ``None`` when the chart states none.
    style: Optional[int]
    #: The plot groups of the chart.
    plots: List[ChartPlot]
    #: The axes of the chart.
    axes: List[ChartAxis]
    #: The series and categories the chart filter hides.
    filter: ChartFilter
    #: The range every series was split from; ``None`` when the series share no such rectangle.
    source: Optional[ChartSource]
    #: ``True`` when ``#N/A`` points draw as blank cells; ``None`` when the chart carries no setting.
    na_as_blank: Optional[bool]
    #: The paint of the chart area.
    chart_area: ChartAreaPaint
    #: The paint of the plot area.
    plot_area: ChartAreaPaint


@dataclass(frozen=True)
class ChartSeriesRanges:
    """The resolved rectangles of each series input."""

    #: The rectangles the series name reads.
    name: List[SheetRect] = field(default_factory=list)
    #: The rectangles the category labels read.
    categories: List[SheetRect] = field(default_factory=list)
    #: The rectangles the values read.
    values: List[SheetRect] = field(default_factory=list)
    #: The rectangles the x values read.
    x: List[SheetRect] = field(default_factory=list)
    #: The rectangles the y values read.
    y: List[SheetRect] = field(default_factory=list)
    #: The rectangles the bubble sizes read.
    size: List[SheetRect] = field(default_factory=list)


@dataclass(frozen=True)
class ChartDataSeries:
    """One resolved series; ``values`` and ``states`` (:class:`ChartPointState`) are parallel."""

    #: The 0-based position of the series' plot group.
    plot_index: int
    #: The series' ``c:idx``.
    series_id: int
    #: The resolved series name; ``None`` when the series has no name reference.
    name: Optional[str]
    #: The number format code of the values (the y values in the XY domain). A code read from a cell is the one
    #: :meth:`WorkbookOoxml.get_number_format` returns for the cell's id; one from a literal or the chart cache is as
    #: the chart spells it.
    number_format: str
    #: The number format code of the x values; ``None`` outside the XY domain. A code read from a cell is the one
    #: :meth:`WorkbookOoxml.get_number_format` returns for the cell's id; one from a literal or the chart cache is as
    #: the chart spells it.
    x_number_format: Optional[str]
    #: ``True`` when the chart filter hides the series.
    filtered: bool
    #: The resolved values, one per point (the y values in the XY domain).
    values: List[float]
    #: The state of each point, parallel to ``values``.
    states: List[ChartPointState]
    #: The resolved x values, one per point; ``None`` outside the XY domain.
    x: Optional[List[float]]
    #: The resolved bubble sizes, one per point; ``None`` unless the series is a bubble series.
    sizes: Optional[List[float]]
    #: The cell ranges each input of the series reads.
    ranges: ChartSeriesRanges


@dataclass(frozen=True)
class ChartCategories:
    """Resolved categories; ``values`` is set for numeric (date) categories and ``generated`` when the labels are 1..n."""

    #: The category labels, one per category.
    labels: List[str]
    #: The labels of the upper levels of a multi-level category axis, outermost first; the lowest level is ``labels``. A
    #: group label sits at the points where it is not blank and is empty elsewhere.
    levels: List[List[str]]
    #: The numeric (date) category values; ``None`` when the categories are not numeric.
    values: Optional[List[Optional[float]]]
    #: The number format code of the numeric category values; ``None`` when not numeric. A code read from a cell is the
    #: one :meth:`WorkbookOoxml.get_number_format` returns for the cell's id; one from a literal or the chart cache is
    #: as the chart spells it.
    number_format: Optional[str]
    #: ``True`` when the chart has no category reference and the labels are generated as 1..n.
    generated: bool


@dataclass(frozen=True)
class ChartAxisTitleText:
    """Resolved title text of one axis."""

    #: The id of the axis the title belongs to.
    axis_id: int
    #: The resolved title text.
    text: str


@dataclass(frozen=True)
class ChartUnresolved:
    """An input that did not resolve; its points read from the part's cached values, a gap where the cache has none.

    An A1 area stored without its sheet is one, as Excel leaves it unresolved.
    """

    #: The ``c:idx`` of the series the input belongs to; 0 for a title.
    series_id: int
    #: The role of the input that did not resolve.
    role: ChartRole
    #: The id of the axis when the role is an axis title.
    axis_id: int


@dataclass
class ChartData:
    """A chart's series resolved against the current cell values (:meth:`Chart.get_data`)."""

    #: Whether the data is in the category domain or the XY domain.
    domain: ChartDomain
    #: The number of points per series.
    point_count: int
    #: The resolved category labels.
    categories: ChartCategories
    #: The resolved series.
    series: List[ChartDataSeries]
    #: The resolved chart title text; ``None`` when the chart has none.
    title_text: Optional[str]
    #: The resolved title text of each axis that has one.
    axis_title_texts: List[ChartAxisTitleText]
    #: The inputs that did not resolve; their points read as gaps.
    unresolved: List[ChartUnresolved]


class ChartAreaPaintPatch(TypedDict, total=False):
    """Paint patch of the chart area or the plot area; the area itself cannot be removed."""

    #: The patch applied to the area's fill. Omitted keeps it, ``None`` removes it.
    fill: Optional[ChartFillPatch]
    #: The patch applied to the area's outline. Omitted keeps it, ``None`` removes it.
    line: Optional[ChartLinePatch]


class ChartMarkerPatch(TypedDict, total=False):
    """Marker patch."""

    #: The marker symbol; the picture symbol is accepted only on a picture marker, which keeps it. Omitted keeps
    #: it; ``None`` is rejected.
    symbol: Optional[ChartMarkerSymbol]
    #: The marker size in points. Omitted keeps it, ``None`` removes it.
    size_pt: Optional[float]
    #: The patch applied to the marker fill. Omitted keeps it, ``None`` removes it.
    fill: Optional[ChartFillPatch]
    #: The patch applied to the marker outline. Omitted keeps it, ``None`` removes it.
    line: Optional[ChartLinePatch]


class ChartLabelsPatch(TypedDict, total=False):
    """Data-label patch."""

    #: Whether the point value is shown. Omitted keeps it; ``None`` is rejected.
    show_value: Optional[bool]
    #: Whether the category name is shown. Omitted keeps it; ``None`` is rejected.
    show_category: Optional[bool]
    #: Whether the series name is shown. Omitted keeps it; ``None`` is rejected.
    show_series: Optional[bool]
    #: Whether the percentage of the whole is shown. Omitted keeps it; ``None`` is rejected.
    show_percent: Optional[bool]
    #: Whether the legend key is shown. Omitted keeps it; ``None`` is rejected.
    show_legend_key: Optional[bool]
    #: The text placed between the label parts. Omitted keeps it, ``None`` removes it.
    separator: Optional[str]
    #: Where the label sits relative to its point. Omitted keeps it, ``None`` removes it.
    position: Optional[ChartLabelPosition]
    #: The number format code of the label. Omitted keeps it, ``None`` removes it.
    number_format: Optional[str]
    #: The label font colour, an RGB or theme colour. Omitted keeps it, ``None`` removes it.
    font_color: Optional[ColorInput]
    #: The label font size in points. Omitted keeps it, ``None`` removes it.
    font_size_pt: Optional[float]
    #: Whether the label number format follows the source cells. Omitted keeps it; ``None`` is rejected.
    source_linked: Optional[bool]
    #: ``True`` hides the labels. Omitted keeps it; ``None`` is rejected.
    deleted: Optional[bool]


class ChartSeriesPatch(TypedDict, total=False):
    """Series patch. A reference input takes one leading ``=`` or none.

    A reference made only of A1 areas is stored sheet-qualified and ``$``-absolute (``Sheet1!$B$2:$B$5``,
    ``Sheet1!$B:$B`` for a whole column), an unqualified area taking the chart's sheet and refused on a chartsheet;
    a chart reference is not anchored to a cell, so unlike a rule range it keeps no relative form. A tab or carriage
    return outside quoted text, or whitespace between a built-in's name and its ``(``, is
    ``StatusCode.IO_CHART_INVALID_REFERENCE``. Other text is stored as given.
    """

    #: The series name input, a reference or a data source; ``None`` removes it and an empty reference is rejected.
    #: Omitted keeps it.
    name: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None]
    #: The category labels input, a reference or a data source; ``None`` removes it and an empty reference is rejected.
    #: Omitted keeps it.
    categories: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None]
    #: The values input, a reference or a data source; an empty reference is rejected, and so is ``None``. Omitted keeps
    #: it.
    values: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None]
    #: The x values input, a reference or a data source; ``None`` removes it and an empty reference is rejected. Omitted
    #: keeps it.
    x: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None]
    #: The y values input, a reference or a data source; an empty reference is rejected, and so is ``None``. Omitted
    #: keeps it.
    y: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None]
    #: The bubble sizes input, a reference or a data source; an empty reference is rejected, and so is ``None``. Omitted
    #: keeps it.
    size: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None]
    #: The patch applied to the series fill. Omitted keeps it, ``None`` removes it.
    fill: Union[ChartFillPatch, ChartFill, None]
    #: The patch applied to the series outline. Omitted keeps it, ``None`` removes it.
    line: Union[ChartLinePatch, ChartLine, None]
    #: The patch applied to the series marker. Omitted keeps it, ``None`` removes it.
    marker: Union[ChartMarkerPatch, ChartMarker, None]
    #: Whether the line is drawn smoothed instead of as straight segments; line, stock and scatter series only.
    #: Omitted keeps it; ``None`` is rejected.
    smooth: Optional[bool]
    #: The patch applied to the data labels; setting it on a surface plot is rejected. Omitted keeps it, ``None``
    #: removes it.
    labels: Union[ChartLabelsPatch, ChartLabels, None]


@dataclass
class ChartSeriesInput:
    """A new series for :meth:`Chart.add_series`.

    Every field other than ``values`` and ``y`` is optional and reads as the same key of :class:`ChartSeriesPatch`.
    """

    #: The values input; required on a category plot, rejected on a scatter plot.
    values: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None] = None
    #: The series name input; omitted adds none.
    name: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None] = None
    #: The category labels input; omitted adds none.
    categories: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None] = None
    #: The x values input of a scatter series; omitted adds none.
    x: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None] = None
    #: The y values input; required on a scatter plot, rejected on a category plot.
    y: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None] = None
    #: The bubble sizes input; ``add_series`` adds no series to a bubble plot, so a given value is rejected.
    size: Union[ChartDataSourceFieldsInput, ChartDataSource, str, None] = None
    #: The series fill to set; omitted states none.
    fill: Union[ChartFillPatch, ChartFill, None] = None
    #: The series outline to set; omitted states none.
    line: Union[ChartLinePatch, ChartLine, None] = None
    #: The series marker to set; omitted states none.
    marker: Union[ChartMarkerPatch, ChartMarker, None] = None
    #: ``True`` to draw a smoothed line; omitted states none.
    smooth: Optional[bool] = None
    #: The data labels to set; omitted states none.
    labels: Union[ChartLabelsPatch, ChartLabels, None] = None


class ChartPointPatch(TypedDict, total=False):
    """Data-point patch; an omitted key is kept, so an empty patch changes nothing. ``None`` on a key removes it.

    A surface plot has no points, so a patch there is rejected unless it is empty or removes the whole override.
    """

    #: The patch applied to the point fill. Omitted keeps it, ``None`` removes it.
    fill: Union[ChartFillPatch, ChartFill, None]
    #: The patch applied to the point outline. Omitted keeps it, ``None`` removes it.
    line: Union[ChartLinePatch, ChartLine, None]
    #: The patch applied to the point marker. Omitted keeps it, ``None`` removes it.
    marker: Union[ChartMarkerPatch, ChartMarker, None]


class ChartPlotPatch(TypedDict, total=False):
    """Plot-group patch; a field the plot type does not have is rejected."""

    #: The gap between bar clusters as a percentage of the bar width. Omitted keeps it; ``None`` is rejected.
    gap_width_pct: Optional[int]
    #: The overlap between bars of a cluster as a percentage of the bar width. Omitted keeps it; ``None`` is rejected.
    overlap_pct: Optional[int]
    #: The angle in degrees of the first pie or doughnut slice. Omitted keeps it; ``None`` is rejected.
    first_slice_angle_deg: Optional[int]
    #: Whether each point of a single-series plot takes its own colour; not on a stock or surface plot. Omitted keeps
    #: it; ``None`` is rejected.
    vary_colors: Optional[bool]
    #: The doughnut hole size as a percentage of the diameter, 10 to 90; doughnut plots only. Omitted keeps it; ``None``
    #: is rejected.
    hole_size_pct: Optional[int]


class ChartAxisPatch(TypedDict, total=False):
    """Axis patch."""

    #: Whether the axis is shown. Omitted keeps it. ``None`` is rejected.
    visible: Optional[bool]
    #: The axis title, as text or a title of the automatic kind (Excel's own title). ``None`` removes the title. Omitted
    #: keeps it.
    title: Optional[Union[str, ChartTitle]]
    #: The fixed minimum of the axis scale; ``None`` makes it automatic. Omitted keeps it.
    min: Optional[float]
    #: The fixed maximum of the axis scale; ``None`` makes it automatic. Omitted keeps it.
    max: Optional[float]
    #: The fixed distance between major ticks; ``None`` makes it automatic. Omitted keeps it.
    major_unit: Optional[float]
    #: The number format code of the tick labels. ``None`` removes it. Omitted keeps it.
    number_format: Optional[str]
    #: Whether major gridlines are drawn. Omitted keeps it. ``None`` is rejected.
    major_gridlines: Optional[bool]
    #: Whether the axis runs in reverse order. Omitted keeps it. ``None`` is rejected.
    reversed: Optional[bool]
    #: The base of a logarithmic scale; ``None`` makes the axis linear. Omitted keeps it.
    log_base: Optional[float]
    #: Where this axis crosses its cross axis (automatic, minimum, maximum or at ``crosses_at``). Omitted keeps it.
    #: ``None`` is rejected.
    crosses: Optional[ChartAxisCrosses]
    #: The value on the cross axis where this axis crosses; read when ``crosses`` is the at-value kind. Omitted keeps
    #: it. ``None`` is rejected.
    crosses_at: Optional[float]
    #: Where the tick labels sit relative to the axis; ``None`` restores the default. Omitted keeps it.
    tick_label_position: Optional[ChartTickLabelPosition]
    #: The fixed distance between minor ticks; ``None`` makes it automatic. Omitted keeps it.
    minor_unit: Optional[float]
    #: Whether minor gridlines are drawn. Omitted keeps it. ``None`` is rejected.
    minor_gridlines: Optional[bool]
    #: The side of the plot area the axis sits on. Omitted keeps it. ``None`` is rejected.
    position: Optional[ChartAxisPosition]
    #: Whether the tick label number format follows the source cells. Omitted keeps it. ``None`` is rejected.
    source_linked: Optional[bool]


class ChartDisplayPatch(TypedDict, total=False):
    """Display patch for :meth:`Chart.update_display`; an omitted key is kept, ``None`` removes the element."""

    #: How empty cells are plotted: as gaps, as zero or by spanning them. Omitted keeps it, ``None`` removes it.
    blanks_as: Optional[BlanksAs]
    #: Whether only visible cells are plotted. Omitted keeps it, ``None`` removes it.
    plot_visible_only: Optional[bool]
    #: Whether ``#N/A`` points are drawn as blank cells; ``False`` and ``None`` both remove the setting, as Excel does.
    #: Omitted keeps it.
    na_as_blank: Optional[bool]
    #: The chart style number, 1 to 48. Omitted keeps it, ``None`` removes it.
    style: Optional[int]
    #: The patch applied to the chart area's paint. Omitted keeps it; ``None`` is rejected.
    chart_area: ChartAreaPaintPatch
    #: The patch applied to the plot area's paint. Omitted keeps it; ``None`` is rejected.
    plot_area: ChartAreaPaintPatch
