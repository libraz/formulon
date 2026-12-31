/** Kind of a {@link ChartDataSource}. */
export const ChartSourceKind: Readonly<{
  None: 0;
  Ref: 1;
  Literal: 2;
}>;
/** Union of the {@link ChartSourceKind} ordinals. */
export type ChartSourceKind = 0 | 1 | 2;

/** Which input of a chart a source or an unresolved entry belongs to. The six series roles (`Name` .. `Size`)
 *  name the series inputs; `Title` (the chart title) and `AxisTitle` occur only in `ChartData.unresolved`. */
export const ChartRole: Readonly<{
  Name: 0;
  Categories: 1;
  Values: 2;
  X: 3;
  Y: 4;
  Size: 5;
  Title: 6;
  AxisTitle: 7;
}>;
/** Union of the {@link ChartRole} ordinals. */
export type ChartRole = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** One series input: nothing, a range reference, or literal points. */
export interface ChartDataSource {
  /** Whether the input is empty, a range reference or literal points. */
  readonly kind: ChartSourceKind;
  /** The reference text of a range-reference input, leading `=` included; empty for another kind. */
  readonly formula: string;
  /** The literal points of a literal input, numbers or strings in order; empty for another kind. */
  readonly literal: readonly (number | string)[];
}

/** The record form of a {@link ChartDataSourceInput}: a {@link ChartDataSource} whose `formula` and `literal` may be
 *  left out. A {@link ChartDataSource} read back passes as is. */
export interface ChartDataSourceFieldsInput {
  /** Whether the input is empty, a range reference or literal points. */
  kind: ChartSourceKind;
  /** The reference text of a range-reference input, leading `=` optional; required of a `ChartSourceKind.Ref`
   *  source, omitted or `null` for another kind. */
  formula?: string | null;
  /** The literal points of a literal input, numbers or strings in order; required of a `ChartSourceKind.Literal`
   *  source, omitted or `null` for another kind. */
  literal?: readonly (number | string)[] | null;
}

/** A series input as text, or a {@link ChartDataSourceFieldsInput} record (a `ChartSourceKind.Ref` source sets its
 *  `formula`, a `None` source sets no input, a `Literal` source writes its points). Reference text takes one leading
 *  `=` or none. A reference made only of A1 areas is stored sheet-qualified and `$`-absolute
 *  (`Sheet1!$B$2:$B$5`, `Sheet1!$B:$B` for a whole column), an unqualified area taking the chart's sheet and
 *  refused on a chartsheet; a chart reference is not anchored to a cell, so unlike a rule range it keeps no relative
 *  form. A tab or carriage return outside quoted text, or whitespace between a built-in's name and its `(`, is
 *  `StatusCode.IoChartInvalidReference`. Other text is stored as given. An empty string is
 *  `StatusCode.InvalidArgument`. */
export type ChartDataSourceInput = ChartDataSourceFieldsInput | string;

/** One transform child of a DrawingML colour (`a:lumMod`, `a:shade`, `a:alpha`, ...). */
export interface ColorTransform {
  /** The transform element's local name, such as "lumMod" or "alpha". */
  readonly name: string;
  /** The `val` attribute in the element's DrawingML unit (thousandths of a percent for most); `null` for an element
   *  without one. */
  readonly value: number | null;
}

/** A DrawingML colour as the file states it, with the colour and opacity Excel renders for it. */
export interface DrawingColor {
  /** The base colour: `ColorKind.Rgb` or `ColorKind.Theme`. */
  readonly base: Color;
  /** The transforms in document order, `alpha` included. */
  readonly transforms: readonly ColorTransform[];
  /** The colour Excel renders, opaque; `null` when a transform is one the engine does not model. */
  readonly resolved: ResolvedColor | null;
  /** The transparency Excel renders as a percentage (0..100) after the "alpha", "alphaMod" and "alphaOff"
   *  transforms in their written order, 0 without one; `null` when `resolved` is `null`. */
  readonly resolvedTransparencyPct: number | null;
}

/** A fill, as a chart element or a shape reads it. */
export interface ChartFill {
  /** The solid fill colour with its transforms; `null` when the element states none. */
  readonly color: DrawingColor | null;
  /** The fill transparency as a percentage (0..100); `null` when the colour has no alpha. */
  readonly transparencyPct: number | null;
  /** `true` for an explicit no-fill. */
  readonly none: boolean;
  /** `true` on a read when the stored paint cannot be stated by this record (a gradient, pattern, picture or a solid
   *  colour element it cannot hold); read only. */
  readonly other: boolean;
}

/** One end of a line (`a:headEnd` / `a:tailEnd`). Excel draws it on open geometry (lines, connectors, arcs) only. */
export interface ChartLineEnd {
  /** The decoration. */
  readonly type: ChartLineEndType;
  /** The decoration's width; `null` when the end states none (drawn medium). */
  readonly width: ChartLineEndSize | null;
  /** The decoration's length; `null` when the end states none (drawn medium). */
  readonly length: ChartLineEndSize | null;
}

/** A line, read as a {@link ChartFill} is. */
export interface ChartLine {
  /** The outline colour with its transforms; `null` when the element states none. */
  readonly color: DrawingColor | null;
  /** The outline transparency as a percentage (0..100); `null` when the colour has no alpha. */
  readonly transparencyPct: number | null;
  /** The outline width in points; `null` when the element states none. */
  readonly widthPt: number | null;
  /** The dash style of the outline; `null` when the element states none. */
  readonly dash: ChartLineDash | null;
  /** `true` for an explicit no-line. */
  readonly none: boolean;
  /** `true` on a read when the outline fill cannot be stated by this record (a gradient, pattern or a colour element it
   *  cannot hold); read only. */
  readonly other: boolean;
  /** The decoration at the line's start; `null` when the outline states none. */
  readonly headEnd: ChartLineEnd | null;
  /** The decoration at the line's end; `null` when the outline states none. */
  readonly tailEnd: ChartLineEnd | null;
}

/** The paint of the chart area or the plot area as the file states it; the chart style supplies what is `null`. */
export interface ChartAreaPaint {
  /** The area's fill; `null` when it states none. */
  readonly fill: ChartFill | null;
  /** The area's outline; `null` when it states none. */
  readonly line: ChartLine | null;
}

/** A series or point marker. */
export interface ChartMarker {
  /** The marker symbol. */
  readonly symbol: ChartMarkerSymbol;
  /** The marker size in points; `null` when the marker states none. */
  readonly sizePt: number | null;
  /** The marker fill; `null` when the marker states none of its own. */
  readonly fill: ChartFill | null;
  /** The marker outline; `null` when the marker states none of its own. */
  readonly line: ChartLine | null;
}

/** Data labels of a series, as `Chart.getData` returns them; `null` where the series has none. Written through
 *  `ChartLabelsPatch`. */
export interface ChartLabels {
  /** `true` when the label shows the point value. */
  readonly showValue: boolean;
  /** `true` when the label shows the category name. */
  readonly showCategory: boolean;
  /** `true` when the label shows the series name. */
  readonly showSeries: boolean;
  /** `true` when the label shows the percentage of the whole (pie-type plots). */
  readonly showPercent: boolean;
  /** `true` when the label shows the legend key. */
  readonly showLegendKey: boolean;
  /** The text placed between the label parts; `null` when the chart states none. */
  readonly separator: string | null;
  /** Where the label sits relative to its point; `null` when the chart states none. */
  readonly position: ChartLabelPosition | null;
  /** The number format code of the label; `null` when the chart states none. */
  readonly numberFormat: string | null;
  /** `true` when the label number format follows the source cells. */
  readonly sourceLinked: boolean;
  /** The label font colour; `null` when the chart states none. */
  readonly fontColor: Color | null;
  /** The label font size in points; `null` when the chart states none. */
  readonly fontSizePt: number | null;
  /** `true` when the labels are deleted (c:delete) for the series. */
  readonly deleted: boolean;
}

/** A formatted data point (`c:dPt`). */
export interface ChartPoint {
  /** The 0-based index of the data point within its series. */
  readonly index: number;
  /** The point fill; `null` when the point states none of its own. */
  readonly fill: ChartFill | null;
  /** The point outline; `null` when the point states none of its own. */
  readonly line: ChartLine | null;
  /** The point marker; `null` when the point states none of its own. */
  readonly marker: ChartMarker | null;
}

/** One series of a plot group. `fill` / `line` are `null` when the series states no element of its own. */
export interface ChartSeries {
  /** The series' `c:idx`, the key the series update and remove operations take. */
  readonly seriesId: number;
  /** The plotting order of the series within the chart (`c:order`). */
  readonly order: number;
  /** `true` when the chart filter hides the series. */
  readonly filtered: boolean;
  /** The input that supplies the series name. */
  readonly name: ChartDataSource;
  /** The input that supplies the category labels. */
  readonly categories: ChartDataSource;
  /** The input that supplies the values of a category plot. */
  readonly values: ChartDataSource;
  /** The input that supplies the x values of a scatter or bubble series. */
  readonly x: ChartDataSource;
  /** The input that supplies the y values of a scatter or bubble series. */
  readonly y: ChartDataSource;
  /** The input that supplies the bubble sizes of a bubble series. */
  readonly size: ChartDataSource;
  /** The series fill; `null` when the series states none of its own. */
  readonly fill: ChartFill | null;
  /** The series outline; `null` when the series states none of its own. */
  readonly line: ChartLine | null;
  /** The series marker; `null` when the series has none. */
  readonly marker: ChartMarker | null;
  /** `true` when a line or scatter series draws a smoothed line; `null` when the series states none. */
  readonly smooth: boolean | null;
  /** The formatted data points of the series. */
  readonly points: readonly ChartPoint[];
  /** The data labels of the series; `null` when the series has none. */
  readonly labels: ChartLabels | null;
}

/** One plot group. */
export interface ChartPlot {
  /** The plot type of the group. */
  readonly type: ChartPlotType;
  /** The series layout of an extended plot; `null` for any other plot type. */
  readonly extendedLayout: ChartExtendedLayout | null;
  /** Whether bars run vertically (column) or horizontally; `null` outside the bar family or when the file omits it. */
  readonly barDirection: ChartBarDirection | null;
  /** How the series are stacked or grouped (standard, stacked, percent-stacked); `null` when the plot type has none. */
  readonly grouping: ChartGrouping | null;
  /** `true` when each point of a single-series plot takes its own colour. */
  readonly varyColors: boolean;
  /** The gap between bar clusters as a percentage of the bar width; `null` when the plot type has none. */
  readonly gapWidthPct: number | null;
  /** The overlap between bars of a cluster as a percentage of the bar width; `null` when the plot type has none. */
  readonly overlapPct: number | null;
  /** The doughnut hole size as a percentage of the doughnut diameter; `null` when the plot type has none. */
  readonly holeSizePct: number | null;
  /** The angle in degrees of the first pie or doughnut slice; `null` when the plot type has none. */
  readonly firstSliceAngleDeg: number | null;
  /** The ids of the axes the plot group uses. */
  readonly axisIds: readonly number[];
  /** The series of the plot group, in order. */
  readonly series: readonly ChartSeries[];
}

/** A chart or axis title: `text` for `Text`, `formula` for `Ref`, each `null` for another kind. For `Text`, a missing
 *  and an empty `text` are one state. */
export interface ChartTitle {
  /** Whether the title is absent, automatic, literal text or a cell reference. */
  readonly kind: ChartTitleKind;
  /** The flattened rich text of a text title; `null` for another kind. */
  readonly text: string | null;
  /** The reference of a reference title, leading `=` included on read and optional on input; `null` for another
   *  kind. On input every A1 area names its sheet (an area without one is refused with
   *  `StatusCode.IoChartInvalidReference`), and is stored `$`-absolute as a series reference is; the whitespace a
   *  series reference refuses is refused here too. */
  readonly formula: string | null;
}

/** The record form of a {@link ChartTitleInput}: a {@link ChartTitle} whose `text` and `formula` may be left out.
 *  An omitted `text` or `formula` is `null`. The {@link ChartTitle} a chart or axis reads back passes as is. */
export interface ChartTitleFieldsInput {
  /** Whether the title is absent, automatic, literal text or a cell reference. */
  kind: ChartTitleKind;
  /** The text of a text title; omitted or `null` for another kind. */
  text?: string | null;
  /** The reference of a reference title, as {@link ChartTitle.formula} describes; omitted or `null` for another
   *  kind. */
  formula?: string | null;
}

/** A title as its text, or a {@link ChartTitleFieldsInput}. */
export type ChartTitleInput = ChartTitleFieldsInput | string;

/** A chart's legend: where it sits, whether it overlays the plot, and the legend entries it hides (the `c:idx`
 *  values of the entries, which are independent of the series {@link ChartFilter} hides). */
export interface ChartLegend {
  /** Where the legend sits relative to the plot. */
  readonly position: ChartLegendPosition;
  /** `true` when the legend overlays the plot area. */
  readonly overlay: boolean;
  /** The `c:idx` values of the series whose legend entry is hidden. */
  readonly hiddenEntries: readonly number[];
}

/** The input form of a {@link ChartLegend}: the same record, its `hiddenEntries` optional. The {@link ChartLegend}
 *  `getProperties().legend` returns passes as is. */
export interface ChartLegendFieldsInput {
  /** Where the legend sits relative to the plot. */
  position: ChartLegendPosition;
  /** `true` when the legend overlays the plot area. */
  overlay: boolean;
  /** The `c:idx` values of the series whose legend entry is hidden; omitted hides none. */
  hiddenEntries?: readonly number[];
}

/** Argument of `Chart.updateLegend`. An omitted key keeps the legend's value, or takes Excel's default (`Right`,
 *  `false`, `[]`) when the chart has no legend. No key has a cleared form; `hiddenEntries: []` shows every entry. */
export type ChartLegendPatch = Patch<ChartLegend>;

/** Where an axis draws its tick labels, in `ST_TickLblPos` order with the OOXML default `NextTo` at zero. `None`
 *  is a value (no labels drawn), not absence. */
export const ChartTickLabelPosition: Readonly<{
  NextTo: 0;
  High: 1;
  Low: 2;
  None: 3;
}>;
/** Union of the {@link ChartTickLabelPosition} ordinals. */
export type ChartTickLabelPosition = 0 | 1 | 2 | 3;

/** Coordinate system of a chart's data: categories on one axis, or x/y values on both. */
export const ChartDomain: Readonly<{
  Category: 0;
  Xy: 1;
}>;
/** Union of the {@link ChartDomain} ordinals. */
export type ChartDomain = 0 | 1;

/** One chart axis. */
export interface ChartAxis {
  /** The axis id (c:axId) that `crossAxis` and a plot group's axis ids refer to. */
  readonly id: number;
  /** The kind of the axis (category, value, date or series). */
  readonly kind: ChartAxisKind;
  /** The side of the plot area the axis sits on. */
  readonly position: ChartAxisPosition;
  /** `true` when the axis is shown; `false` for a deleted axis (`c:delete`). */
  readonly visible: boolean;
  /** The id of the axis this axis crosses. */
  readonly crossAxis: number;
  /** Where this axis crosses its cross axis (automatic, minimum, maximum or at `crossesAt`); `null` when the file omits
   *  it. */
  readonly crosses: ChartAxisCrosses | null;
  /** The value on the cross axis where this axis crosses; `null` unless `crosses` is the at-value kind. */
  readonly crossesAt: number | null;
  /** The fixed minimum of the axis scale; `null` when it is automatic. */
  readonly min: number | null;
  /** The fixed maximum of the axis scale; `null` when it is automatic. */
  readonly max: number | null;
  /** The fixed distance between major ticks; `null` when it is automatic. */
  readonly majorUnit: number | null;
  /** The fixed distance between minor ticks; `null` when it is automatic. */
  readonly minorUnit: number | null;
  /** The base of a logarithmic scale; `null` for a linear axis. */
  readonly logBase: number | null;
  /** `true` when the axis runs in reverse order. */
  readonly reversed: boolean;
  /** The number format code of the tick labels; `null` when the axis states none. A value axis over a category plot
   *  whose format follows the source cells reads the code of the first cell of its first series' values, `General`
   *  when that cell has none, as it draws and saves. */
  readonly numberFormat: string | null;
  /** `true` when the tick label number format follows the source cells. */
  readonly sourceLinked: boolean;
  /** The axis title; `null` when the axis has none. */
  readonly title: ChartTitle | null;
  /** `true` when major gridlines are drawn. */
  readonly majorGridlines: boolean;
  /** `true` when minor gridlines are drawn. */
  readonly minorGridlines: boolean;
  /** Where the tick labels sit relative to the axis; `null` when the axis element is absent. */
  readonly tickLabelPosition: ChartTickLabelPosition | null;
}

/** Names the axis of a given kind of a plot group. The axis is found through `ChartPlot.axisIds` and
 *  {@link ChartAxis.kind}; a chart without an axis of that kind fails with `StatusCode.NotFound`. */
export interface ChartAxisKey {
  /** The kind of axis to address. */
  kind: ChartAxisKind;
  /** The 0-based position of the plot group; 0 when omitted. */
  plot?: number | null;
}

/** An axis of a chart: its id (`ChartAxis.id`) or a {@link ChartAxisKey}. */
export type ChartAxisRef = number | ChartAxisKey;

/** The range every series of a chart was split from, as `Chart.getProperties()` returns it in `source`. */
export interface ChartSource {
  /** The rectangle every series was split from. */
  readonly range: SheetRect;
  /** Whether the series run along rows or columns of `range`. */
  readonly direction: ChartSeriesDirection;
  /** `true` when the first row of `range` holds series or category names rather than data. */
  readonly headerRow: boolean;
  /** `true` when the first column of `range` holds series or category names rather than data. */
  readonly headerColumn: boolean;
}

/** The series and categories a chart filter hides, as `Chart.getProperties()` returns it in `filter`. An unfiltered
 *  chart reads two zero-length lists. */
export interface ChartFilter {
  /** The `c:idx` values of the series the filter hides. */
  readonly hiddenSeries: readonly number[];
  /** The 0-based indexes of the categories the filter hides. */
  readonly hiddenCategories: readonly number[];
}

/** Argument of `Chart.setFilter`: an omitted list hides nothing. The {@link ChartFilter} a read returns passes
 *  as is. */
export interface ChartFilterInput {
  /** The `c:idx` values of the series to hide; omitted hides none. */
  hiddenSeries?: readonly number[];
  /** The 0-based indexes of the categories to hide; omitted hides none. */
  hiddenCategories?: readonly number[];
}

/** Return type of `Chart.getProperties()`: the typed view of a chart. `source` is the range every series was
 *  split from, `null` when they share none. */
export interface ChartProperties {
  /** The id of the chart's drawing object on its sheet. */
  readonly objectId: number;
  /** `true` for an extended (`cx:`) chart. */
  readonly isExtended: boolean;
  /** `true` when the chart is bound to a pivot table. */
  readonly isPivotChart: boolean;
  /** `true` when the chart lives on a chartsheet rather than as an embedded object. */
  readonly onChartsheet: boolean;
  /** The chart title; `null` when the chart has none. */
  readonly title: ChartTitle | null;
  /** `true` when the automatic title is deleted; `null` when the chart states none. */
  readonly autoTitleDeleted: boolean | null;
  /** The chart legend; `null` when the chart has none. */
  readonly legend: ChartLegend | null;
  /** How empty cells are plotted (gap, zero or span); `null` when the file omits it. */
  readonly blanksAs: BlanksAs | null;
  /** `true` when only visible cells are plotted; `null` when the chart states none. */
  readonly plotVisibleOnly: boolean | null;
  /** `true` when `#N/A` points draw as blank cells; `null` when the chart carries no setting. */
  readonly naAsBlank: boolean | null;
  /** The chart style number (1..48); `null` when the chart states none. */
  readonly style: number | null;
  /** The paint of the chart area. */
  readonly chartArea: ChartAreaPaint;
  /** The paint of the plot area. */
  readonly plotArea: ChartAreaPaint;
  /** The plot groups of the chart. */
  readonly plots: readonly ChartPlot[];
  /** The axes of the chart. */
  readonly axes: readonly ChartAxis[];
  /** The series and categories the chart filter hides. */
  readonly filter: ChartFilter;
  /** The range every series was split from; `null` when the series share no such rectangle. */
  readonly source: ChartSource | null;
}

/** One resolved series; `values`, `states` (a {@link ChartPointState} each) and the optional `x` / `sizes` have
 *  `pointCount` entries. */
export interface ChartDataSeries {
  /** The 0-based position of the series' plot group. */
  readonly plotIndex: number;
  /** The series' `c:idx`. */
  readonly seriesId: number;
  /** The resolved series name; `null` when the series has no name reference. */
  readonly name: string | null;
  /** The number format code of the values (the y values in the XY domain). A code read from a cell is the one
   *  `getNumberFormat` returns for the cell's id; one from a literal or the chart cache is as the chart spells it. */
  readonly numberFormat: string;
  /** The number format code of the x values; `null` outside the XY domain. A code read from a cell is the one
   *  `getNumberFormat` returns for the cell's id; one from a literal or the chart cache is as the chart spells it. */
  readonly xNumberFormat: string | null;
  /** `true` when the chart filter hides the series. */
  readonly filtered: boolean;
  /** The resolved values, one per point (the y values in the XY domain). */
  readonly values: Float64Array;
  /** The state of each point, parallel to `values`. */
  readonly states: Uint8Array;
  /** The resolved x values, one per point; `null` outside the XY domain. */
  readonly x: Float64Array | null;
  /** The resolved bubble sizes, one per point; `null` unless the series is a bubble series. */
  readonly sizes: Float64Array | null;
  /** The cell ranges each input of the series reads. */
  readonly ranges: ChartSeriesRanges;
}

/** The cell ranges a resolved series reads; an empty list is a literal or absent source. */
export interface ChartSeriesRanges {
  /** The rectangles the series name reads. */
  readonly name: readonly SheetRect[];
  /** The rectangles the category labels read. */
  readonly categories: readonly SheetRect[];
  /** The rectangles the values read. */
  readonly values: readonly SheetRect[];
  /** The rectangles the x values read. */
  readonly x: readonly SheetRect[];
  /** The rectangles the y values read. */
  readonly y: readonly SheetRect[];
  /** The rectangles the bubble sizes read. */
  readonly size: readonly SheetRect[];
}

/** The resolved category axis labels of a chart. */
export interface ChartCategories {
  /** The category labels, one per category. */
  readonly labels: readonly string[];
  /** The labels of the upper levels of a multi-level category axis, outermost first; the lowest level is `labels`. A
   *  group label sits at the points where it is not blank and is empty elsewhere. */
  readonly levels: readonly (readonly string[])[];
  /** The numeric (date) category values; `null` when the categories are not numeric. */
  readonly values: Float64Array | null;
  /** The number format code of the numeric category values; `null` when not numeric. A code read from a cell is the one
   *  `getNumberFormat` returns for the cell's id; one from a literal or the chart cache is as the chart spells it. */
  readonly numberFormat: string | null;
  /** `true` when the chart has no category reference and the labels are generated as 1..n. */
  readonly generated: boolean;
}

/** The resolved text of an axis title. */
export interface ChartAxisTitleText {
  /** The id of the axis the title belongs to. */
  readonly axisId: number;
  /** The resolved title text. */
  readonly text: string;
}

/** A chart input that did not resolve: `role` is the input's {@link ChartRole}, `seriesId` the series' `c:idx`
 *  (0 for a title) and `axisId` the axis of a `ChartRole.AxisTitle` entry. An A1 area stored without its sheet is
 *  one, as Excel leaves it unresolved; its points read from the part's cached values, a gap where the cache has
 *  none. */
export interface ChartUnresolved {
  /** The `c:idx` of the series the input belongs to; 0 for a title. */
  readonly seriesId: number;
  /** The role of the input that did not resolve. */
  readonly role: ChartRole;
  /** The id of the axis when the role is an axis title. */
  readonly axisId: number;
}

/** Series resolved against the current cell values by Excel's rules. `unresolved` lists the inputs that did not
 *  resolve. */
export interface ChartData {
  /** Whether the data is in the category domain or the XY domain. */
  readonly domain: ChartDomain;
  /** The number of points per series. */
  readonly pointCount: number;
  /** The resolved category labels. */
  readonly categories: ChartCategories;
  /** The resolved series. */
  readonly series: readonly ChartDataSeries[];
  /** The resolved chart title text; `null` when the chart has none. */
  readonly titleText: string | null;
  /** The resolved title text of each axis that has one. */
  readonly axisTitleTexts: readonly ChartAxisTitleText[];
  /** The inputs that did not resolve; their points read as gaps. */
  readonly unresolved: readonly ChartUnresolved[];
}

/** Options of `Sheet.addChart`. The {@link DrawingPlacementInput} keys name the frame, set its description and
 *  visibility, and place it; the anchor defaults to a two-cell anchor, and a zero `widthEmu` / `heightEmu` means
 *  Excel's default frame. */
export interface ChartInput extends DrawingPlacementInput {
  /** The plot type of the new chart: `Bar`, `Line`, `Area`, `Pie`, `Doughnut` or `Scatter`; any other
   *  {@link ChartPlotType} fails with `StatusCode.InvalidArgument`. */
  type: ChartPlotType;
  /** Whether bars run vertically (column) or horizontally; applies to bar plots only, column when omitted. */
  barDirection?: ChartBarDirection;
  /** How the series are stacked or grouped; applies to bar, line and area plots. */
  grouping?: ChartGrouping;
  /** The source range, a rectangle or an A1 range (an unqualified one resolves on the receiving sheet). Whitespace
   *  beside its `:` or at its end is dropped; a tab or carriage return is `StatusCode.IoChartInvalidReference`. */
  range: SheetRect | string;
  /** Whether the series run along rows or columns of the source range; automatic when omitted. */
  direction?: ChartSeriesDirection;
  /** `true` when the first row of the source holds names; `null` or omitted follows Excel's detection. */
  headerRow?: boolean | null;
  /** `true` when the first column of the source holds names; `null` or omitted follows Excel's detection. */
  headerColumn?: boolean | null;
  /** The chart title; omitted is Excel's automatic title, `null` is no title, a {@link ChartTitleInput} sets that
   *  title, and empty text is rejected with `StatusCode.InvalidArgument`. */
  title?: ChartTitleInput | null;
  /** The legend position; omitted is the bottom (Excel's default for a new chart), `null` is no legend. */
  legend?: ChartLegendPosition | null;
}

/** Argument of `Chart.setSource`. The {@link ChartSource} a read returns passes as is. */
export interface ChartSourceInput {
  /** The source range, a rectangle or an A1 range (an unqualified one resolves on the chart's sheet), whose text is
   *  taken as in {@link ChartInput}. */
  range: SheetRect | string;
  /** Whether the series run along rows or columns of the range; automatic when omitted. */
  direction?: ChartSeriesDirection | null;
  /** `true` when the first row holds names; `null` or omitted follows Excel's detection. */
  headerRow?: boolean | null;
  /** `true` when the first column holds names; `null` or omitted follows Excel's detection. */
  headerColumn?: boolean | null;
}

/** A paint colour with transforms, taken where a patch accepts a colour beside a plain {@link ColorInput}. The
 *  {@link DrawingColor} a read returns passes as is, its `resolved` keys ignored. A transform's `name` is
 *  `[A-Za-z][A-Za-z0-9]*`, at most 32 characters, and a `value` left out or `null` writes an element without `val`. A
 *  `ColorKind.Theme` base with a non-zero `tint` is the shorthand for its luminance modulation and offset transforms
 *  and cannot sit beside transforms; more than 64 transforms fail with `StatusCode.SecurityResourceLimit`. An `alpha`
 *  transform written beside `transparencyPct` must state the same opacity, else `StatusCode.InvalidArgument`. */
export interface DrawingColorInput {
  /** The base colour: a `ColorKind.Rgb` or `ColorKind.Theme` colour. */
  base: ColorInput;
  /** The transforms in document order; omitted or `null` writes none. */
  transforms?: readonly { name: string; value?: number | null }[] | null;
}

/** The fill of a new shape, read whole: an omitted or `null` member states none. A colour takes the forms of
 *  {@link ChartFillPatch}. A read {@link ChartFill} is accepted in its place; its `other` is ignored, so a fill read
 *  with `other` set and passed back draws the shape style's fill. */
export interface ChartFillInput {
  /** The solid fill colour, an RGB or theme colour, with optional transforms; omitted or `null` states none. */
  color?: ColorInput | DrawingColorInput | null;
  /** The fill transparency as a percentage, 0 to 100; omitted or `null` states none. */
  transparencyPct?: number | null;
  /** `true` writes an explicit no-fill; omitted or `null` is `false`. */
  none?: boolean | null;
}

/** The outline of a new shape, read as a {@link ChartFillInput} is. A read {@link ChartLine} is accepted in its place;
 *  its `other` is ignored, so an outline read with `other` set and passed back draws the shape style's outline. */
export interface ChartLineInput {
  /** The outline colour, an RGB or theme colour, with optional transforms; omitted or `null` states none. */
  color?: ColorInput | DrawingColorInput | null;
  /** The outline transparency as a percentage, 0 to 100; omitted or `null` states none. */
  transparencyPct?: number | null;
  /** The outline width in points; omitted or `null` states none. */
  widthPt?: number | null;
  /** The dash style of the outline; omitted or `null` states none. */
  dash?: ChartLineDash | null;
  /** `true` writes an explicit no-line; omitted or `null` is `false`. */
  none?: boolean | null;
  /** The decoration at the line's start; omitted or `null` states none. */
  headEnd?: ChartLineEndInput | null;
  /** The decoration at the line's end; omitted or `null` states none. */
  tailEnd?: ChartLineEndInput | null;
}

/** A patch leaves an omitted field unchanged; `null` removes the element of a key that accepts it, and `none: true`
 *  writes an explicit no-fill (no-line on a {@link ChartLinePatch}). A colour is `"#RRGGBB"`,
 *  `"#AARRGGBB"`, a `ColorKind.Rgb` {@link Color} or a `ColorKind.Theme` {@link Color} (`theme` 0..11 as in a
 *  cell colour, `tint` in -1..1 quantised to 1e-5), or a {@link DrawingColorInput} with transforms; indexed and
 *  automatic colours are rejected. */
export type ChartFillPatch = Patch<
  {
    /** The solid fill colour, an RGB or theme colour, with optional transforms. Omitted keeps it, `null` removes it. */
    color: ColorInput | DrawingColorInput;
    /** The fill transparency as a percentage, 0 to 100. Omitted keeps it, `null` removes it. */
    transparencyPct: number;
    /** `true` writes an explicit no-fill and `false` removes it; omitted keeps it, `null` is rejected. */
    none: boolean;
  },
  'color' | 'transparencyPct'
>;

/** A line end for {@link ChartLinePatch} and {@link ChartLineInput}: `type`, and a `width` and `length` left out or
 *  `null` for none. */
export interface ChartLineEndInput {
  /** The decoration drawn at the end. */
  type: ChartLineEndType;
  /** The decoration's width; omitted or `null` states none (drawn medium). */
  width?: ChartLineEndSize | null;
  /** The decoration's length; omitted or `null` states none (drawn medium). */
  length?: ChartLineEndSize | null;
}

/** Line paint of a series, point, marker or shape in `Chart.updateSeries` / `Chart.addSeries` /
 *  `Chart.updatePoint` and a shape's `line`; `null` for `color`, `transparencyPct`, `widthPt`, `dash`, `headEnd` or
 *  `tailEnd` removes that element, and `none: true` writes an explicit no-line. */
export type ChartLinePatch = Patch<
  {
    /** The outline colour, an RGB or theme colour, with optional transforms. Omitted keeps it, `null` removes it. */
    color: ColorInput | DrawingColorInput;
    /** The outline transparency as a percentage, 0 to 100. Omitted keeps it, `null` removes it. */
    transparencyPct: number;
    /** The outline width in points. Omitted keeps it, `null` removes it. */
    widthPt: number;
    /** The dash style of the outline. Omitted keeps it, `null` removes it. */
    dash: ChartLineDash;
    /** `true` writes an explicit no-line and `false` removes it. Omitted keeps it; `null` is rejected. */
    none: boolean;
    /** The decoration at the line's start; it replaces the stored one whole, so a size it leaves out is dropped.
     *  Omitted keeps it, `null` removes it. */
    headEnd: ChartLineEndInput;
    /** The decoration at the line's end, as `headEnd`. */
    tailEnd: ChartLineEndInput;
  },
  'color' | 'transparencyPct' | 'widthPt' | 'dash' | 'headEnd' | 'tailEnd'
>;

/** Paint of the chart area or the plot area in {@link ChartDisplayPatch}; `null` for `fill` or `line` removes the
 *  paint the file states. */
export type ChartAreaPaintPatch = Patch<
  {
    /** The patch applied to the area's fill. Omitted keeps it, `null` removes it. */
    fill: ChartFillPatch;
    /** The patch applied to the area's outline. Omitted keeps it, `null` removes it. */
    line: ChartLinePatch;
  },
  'fill' | 'line'
>;

/** Marker of a series or point in `Chart.updateSeries` / `Chart.addSeries` / `Chart.updatePoint`; `null` for
 *  `sizePt`, `fill` or `line` removes that element. */
export type ChartMarkerPatch = Patch<
  {
    /** The marker symbol; the picture symbol is accepted only on a picture marker, which keeps it. Omitted keeps it;
     *  `null` is rejected. */
    symbol: ChartMarkerSymbol;
    /** The marker size in points. Omitted keeps it, `null` removes it. */
    sizePt: number;
    /** The patch applied to the marker fill. Omitted keeps it, `null` removes it. */
    fill: ChartFillPatch;
    /** The patch applied to the marker outline. Omitted keeps it, `null` removes it. */
    line: ChartLinePatch;
  },
  'sizePt' | 'fill' | 'line'
>;

/** Data labels of a series in `Chart.updateSeries` / `Chart.addSeries`; `null` for `separator`, `position`,
 *  `numberFormat`, `fontColor` or `fontSizePt` removes that element, and `deleted: true` hides the labels. */
export type ChartLabelsPatch = Patch<
  {
    /** Whether the point value is shown. Omitted keeps it; `null` is rejected. */
    showValue: boolean;
    /** Whether the category name is shown. Omitted keeps it; `null` is rejected. */
    showCategory: boolean;
    /** Whether the series name is shown. Omitted keeps it; `null` is rejected. */
    showSeries: boolean;
    /** Whether the percentage of the whole is shown. Omitted keeps it; `null` is rejected. */
    showPercent: boolean;
    /** Whether the legend key is shown. Omitted keeps it; `null` is rejected. */
    showLegendKey: boolean;
    /** The text placed between the label parts. Omitted keeps it, `null` removes it. */
    separator: string;
    /** Where the label sits relative to its point. Omitted keeps it, `null` removes it. */
    position: ChartLabelPosition;
    /** The number format code of the label. Omitted keeps it, `null` removes it. */
    numberFormat: string;
    /** Whether the label number format follows the source cells. Omitted keeps it; `null` is rejected. */
    sourceLinked: boolean;
    /** The label font colour, an RGB or theme colour. Omitted keeps it, `null` removes it. */
    fontColor: ColorInput;
    /** The label font size in points. Omitted keeps it, `null` removes it. */
    fontSizePt: number;
    /** `true` hides the labels. Omitted keeps it; `null` is rejected. */
    deleted: boolean;
  },
  'separator' | 'position' | 'numberFormat' | 'fontColor' | 'fontSizePt'
>;

/** An empty string is rejected for every input; `null` removes the reference of `name`, `categories` or `x`.
 *  `null` removes `name`, `categories`, `x`, `fill`, `line`, `marker` or `labels`. */
export type ChartSeriesPatch = Patch<
  {
    /** The series name input, a reference or a data source; `null` removes it. Omitted keeps it. */
    name: ChartDataSourceInput;
    /** The category labels input, a reference or a data source; `null` removes it. Omitted keeps it. */
    categories: ChartDataSourceInput;
    /** The values input, a reference or a data source; an empty reference is rejected, and so is `null`. Omitted keeps
     *  it. */
    values: ChartDataSourceInput;
    /** The x values input, a reference or a data source; `null` removes it. Omitted keeps it. */
    x: ChartDataSourceInput;
    /** The y values input, a reference or a data source; an empty reference is rejected, and so is `null`. Omitted
     *  keeps it. */
    y: ChartDataSourceInput;
    /** The bubble sizes input, a reference or a data source; an empty reference is rejected, and so is `null`. Omitted
     *  keeps it. */
    size: ChartDataSourceInput;
    /** The patch applied to the series fill. Omitted keeps it, `null` removes it. */
    fill: ChartFillPatch;
    /** The patch applied to the series outline. Omitted keeps it, `null` removes it. */
    line: ChartLinePatch;
    /** The patch applied to the series marker. Omitted keeps it, `null` removes it. */
    marker: ChartMarkerPatch;
    /** Whether the line is drawn smoothed instead of as straight segments; line, stock and scatter series only.
     *  Omitted keeps it; `null` is rejected. */
    smooth: boolean;
    /** The patch applied to the data labels; setting it on a surface plot is rejected. Omitted keeps it, `null`
     *  removes it. */
    labels: ChartLabelsPatch;
  },
  'name' | 'categories' | 'x' | 'fill' | 'line' | 'marker' | 'labels'
>;

/** Argument of `Chart.addSeries`: the {@link ChartSeriesPatch} keys with the value reference required, `values`
 *  on a category plot or `y` on a scatter plot (the other is rejected when absent). */
export interface ChartSeriesInput
  extends Omit<ChartSeriesPatch, 'name' | 'categories' | 'values' | 'x' | 'y' | 'size' | 'smooth'> {
  /** The series name input, a reference or a data source. Omitted or `null` adds none; a
   *  {@link ChartDataSourceFieldsInput} needs its `kind`. */
  name?: ChartDataSourceInput | null;
  /** The category labels input, a reference or a data source. Omitted or `null` adds none; a
   *  {@link ChartDataSourceFieldsInput} needs its `kind`. */
  categories?: ChartDataSourceInput | null;
  /** The values input; required on a category plot, rejected on a scatter plot. A
   *  {@link ChartDataSourceFieldsInput} needs its `kind`. */
  values?: ChartDataSourceInput;
  /** The x values input, a reference or a data source. Omitted or `null` adds none; a
   *  {@link ChartDataSourceFieldsInput} needs its `kind`. */
  x?: ChartDataSourceInput | null;
  /** The y values input; required on a scatter plot, rejected on a category plot. A
   *  {@link ChartDataSourceFieldsInput} needs its `kind`. */
  y?: ChartDataSourceInput;
  /** The bubble sizes input, a reference or a data source. `addSeries` adds no series to a bubble plot, so a given
   *  value is rejected; a {@link ChartDataSourceFieldsInput} needs its `kind`. */
  size?: ChartDataSourceInput;
  /** Whether the line is drawn smoothed instead of as straight segments; line, stock and scatter series only. */
  smooth?: boolean;
}

/** An empty patch changes nothing; `null` removes the fill, line or marker. A point whose override ends up empty
 *  (no fill, no line, no marker) loses its `c:dPt`; `Chart.setPoint(..., null)` removes the override. A surface plot
 *  has no points, so a patch there is rejected unless it is empty or removes the whole override. */
export type ChartPointPatch = Patch<
  {
    /** The patch applied to the point fill. Omitted keeps it, `null` removes it. */
    fill: ChartFillPatch;
    /** The patch applied to the point outline. Omitted keeps it, `null` removes it. */
    line: ChartLinePatch;
    /** The patch applied to the point marker. Omitted keeps it, `null` removes it. */
    marker: ChartMarkerPatch;
  },
  'fill' | 'line' | 'marker'
>;

/** A field the plot type does not have is rejected; `holeSizePct` is 10..90 and doughnut only. `gapWidthPct` and
 *  `overlapPct` are percentages of the bar width, `firstSliceAngleDeg` an angle in degrees. */
export type ChartPlotPatch = Patch<{
  /** The gap between bar clusters as a percentage of the bar width. Omitted keeps it; `null` is rejected. */
  gapWidthPct: number;
  /** The overlap between bars of a cluster as a percentage of the bar width. Omitted keeps it; `null` is rejected. */
  overlapPct: number;
  /** The angle in degrees of the first pie or doughnut slice. Omitted keeps it; `null` is rejected. */
  firstSliceAngleDeg: number;
  /** Whether each point of a single-series plot takes its own colour; not on a stock or surface plot. Omitted keeps
   *  it; `null` is rejected. */
  varyColors: boolean;
  /** The doughnut hole size as a percentage of the diameter, 10 to 90; doughnut plots only. Omitted keeps it; `null` is
   *  rejected. */
  holeSizePct: number;
}>;

/** `crossesAt` is read when `crosses` is `At`. `title` takes the forms of `Chart.setTitle`, so
 *  a title of kind `ChartTitleKind.Auto` gives the axis Excel's automatic title; `null` removes it. `null` on
 *  `min`, `max`, `majorUnit` or `minorUnit` makes the bound automatic, on `logBase` makes the axis linear and on
 *  `tickLabelPosition` restores the default. `position`, `minorGridlines` and `sourceLinked` have no cleared
 *  form. */
export type ChartAxisPatch = Patch<
  {
    /** Whether the axis is shown. Omitted keeps it. `null` is rejected. */
    visible: boolean;
    /** The axis title, as text or a title of the automatic kind (Excel's own title). `null` removes the title. Omitted
     *  keeps it. */
    title: ChartTitleInput;
    /** The fixed minimum of the axis scale; `null` makes it automatic. Omitted keeps it. */
    min: number;
    /** The fixed maximum of the axis scale; `null` makes it automatic. Omitted keeps it. */
    max: number;
    /** The fixed distance between major ticks; `null` makes it automatic. Omitted keeps it. */
    majorUnit: number;
    /** The fixed distance between minor ticks; `null` makes it automatic. Omitted keeps it. */
    minorUnit: number;
    /** The number format code of the tick labels. `null` removes it. Omitted keeps it. */
    numberFormat: string;
    /** Whether the tick label number format follows the source cells. Omitted keeps it. `null` is rejected. */
    sourceLinked: boolean;
    /** Whether major gridlines are drawn. Omitted keeps it. `null` is rejected. */
    majorGridlines: boolean;
    /** Whether minor gridlines are drawn. Omitted keeps it. `null` is rejected. */
    minorGridlines: boolean;
    /** The side of the plot area the axis sits on. Omitted keeps it. `null` is rejected. */
    position: ChartAxisPosition;
    /** Whether the axis runs in reverse order. Omitted keeps it. `null` is rejected. */
    reversed: boolean;
    /** The base of a logarithmic scale; `null` makes the axis linear. Omitted keeps it. */
    logBase: number;
    /** Where this axis crosses its cross axis (automatic, minimum, maximum or at `crossesAt`). Omitted keeps it. `null`
     *  is rejected. */
    crosses: ChartAxisCrosses;
    /** The value on the cross axis where this axis crosses; read when `crosses` is the at-value kind. Omitted keeps it.
     *  `null` is rejected. */
    crossesAt: number;
    /** Where the tick labels sit relative to the axis; `null` restores the default. Omitted keeps it. */
    tickLabelPosition: ChartTickLabelPosition;
  },
  'title' | 'min' | 'max' | 'majorUnit' | 'minorUnit' | 'numberFormat' | 'logBase' | 'tickLabelPosition'
>;

/** Patch for `Chart.updateDisplay`. An omitted key keeps the element, `null` removes it, a value sets it.
 *  `naAsBlank: true` writes `c16r3:dispNaAsBlank`; `false` and `null` both remove it, as Excel does, so a
 *  read-back is `null`. `blanksAs` takes a {@link BlanksAs}; use `null` to remove it. `style` is the chart style
 *  1..48 (`c:style`); `null` removes it. */
export type ChartDisplayPatch = Patch<
  {
    /** How empty cells are plotted: as gaps, as zero or by spanning them. Omitted keeps it, `null` removes it. */
    blanksAs: BlanksAs;
    /** Whether only visible cells are plotted. Omitted keeps it, `null` removes it. */
    plotVisibleOnly: boolean;
    /** Whether `#N/A` points are drawn as blank cells; `false` and `null` both remove the setting, as Excel does.
     *  Omitted keeps it. */
    naAsBlank: boolean;
    /** The chart style number, 1 to 48. Omitted keeps it, `null` removes it. */
    style: number;
    /** Update merged into the chart area's paint. Omitted keeps it; `null` is rejected. */
    chartArea: ChartAreaPaintPatch;
    /** Update merged into the plot area's paint. Omitted keeps it; `null` is rejected. */
    plotArea: ChartAreaPaintPatch;
  },
  'blanksAs' | 'plotVisibleOnly' | 'naAsBlank' | 'style'
>;

/** Overrides `Chart.getPreview` applies to a copy of the chart; an omitted field keeps the chart's own value.
 *  `range` is a {@link SheetRect} or an A1 range on the chart's sheet. */
export interface ChartPreviewOverridesInput {
  /** The source range to preview, a rectangle or an A1 range on the chart's sheet, whose text is taken as in
   *  {@link ChartInput}; omitted keeps the chart's own. */
  range?: SheetRect | string;
  /** Whether the series run along rows or columns; omitted keeps the chart's own. */
  direction?: ChartSeriesDirection;
  /** `true` when the first row holds names; omitted keeps the chart's own. */
  headerRow?: boolean;
  /** `true` when the first column holds names; omitted keeps the chart's own. */
  headerColumn?: boolean;
  /** How empty cells are plotted; omitted keeps the chart's own. */
  blanksAs?: BlanksAs;
  /** `true` to plot only visible cells; omitted keeps the chart's own. */
  plotVisibleOnly?: boolean;
  /** `true` to draw `#N/A` points as blank cells; omitted keeps the chart's own. */
  naAsBlank?: boolean;
}

/** Options of `Sheet.restoreDrawing`. With `assignNewId` the capture is added on top as a
 *  copy with a fresh id; otherwise the object with the same id is replaced. */
export interface RestoreDrawingOptions {
  /** `true` to add the capture as a copy with a fresh id; otherwise the object with the same id is replaced. */
  assignNewId?: boolean;
}
