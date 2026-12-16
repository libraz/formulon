/** Criterion of an AutoFilter column. */
export const FilterKind: Readonly<{
  None: 0;
  Values: 1;
  Custom: 2;
  Top10: 3;
  Dynamic: 4;
  Color: 5;
  Icon: 6;
}>;
/** Union of the {@link FilterKind} ordinals. */
export type FilterKind = 0 | 1 | 2 | 3 | 4 | 5 | 6;

/** Dynamic AutoFilter type, in `ST_DynamicFilterType` schema order. */
export const DynamicFilterType: Readonly<{
  Null: 0;
  AboveAverage: 1;
  BelowAverage: 2;
  Tomorrow: 3;
  Today: 4;
  Yesterday: 5;
  NextWeek: 6;
  ThisWeek: 7;
  LastWeek: 8;
  NextMonth: 9;
  ThisMonth: 10;
  LastMonth: 11;
  NextQuarter: 12;
  ThisQuarter: 13;
  LastQuarter: 14;
  NextYear: 15;
  ThisYear: 16;
  LastYear: 17;
  YearToDate: 18;
  Q1: 19;
  Q2: 20;
  Q3: 21;
  Q4: 22;
  M1: 23;
  M2: 24;
  M3: 25;
  M4: 26;
  M5: 27;
  M6: 28;
  M7: 29;
  M8: 30;
  M9: 31;
  M10: 32;
  M11: 33;
  M12: 34;
}>;
/** Union of the {@link DynamicFilterType} ordinals. */
export type DynamicFilterType =
  | 0
  | 1
  | 2
  | 3
  | 4
  | 5
  | 6
  | 7
  | 8
  | 9
  | 10
  | 11
  | 12
  | 13
  | 14
  | 15
  | 16
  | 17
  | 18
  | 19
  | 20
  | 21
  | 22
  | 23
  | 24
  | 25
  | 26
  | 27
  | 28
  | 29
  | 30
  | 31
  | 32
  | 33
  | 34;

/** What a sort condition sorts by. */
export const SortBy: Readonly<{
  Value: 0;
  CellColor: 1;
  FontColor: 2;
  Icon: 3;
}>;
/** Union of the {@link SortBy} ordinals. */
export type SortBy = 0 | 1 | 2 | 3;

/** Sort method of an AutoFilter sort state. */
export const SortMethod: Readonly<{
  None: 0;
  PinYin: 1;
  Stroke: 2;
}>;
/** Union of the {@link SortMethod} ordinals. */
export type SortMethod = 0 | 1 | 2;

/** Granularity of an AutoFilter date-group item. */
export const DateTimeGrouping: Readonly<{
  Year: 0;
  Month: 1;
  Day: 2;
  Hour: 3;
  Minute: 4;
  Second: 5;
}>;
/** Union of the {@link DateTimeGrouping} ordinals. */
export type DateTimeGrouping = 0 | 1 | 2 | 3 | 4 | 5;

/** Data-validation error style. */
export const ValidationErrorStyle: Readonly<{
  Stop: 0;
  Warning: 1;
  Information: 2;
}>;
/** Union of the {@link ValidationErrorStyle} ordinals. */
export type ValidationErrorStyle = 0 | 1 | 2;

/** Where a colour is used; decides what an automatic colour means. */
export const ColorContext: Readonly<{
  Font: 0;
  FillForeground: 1;
  FillBackground: 2;
  Border: 3;
}>;
/** Union of the {@link ColorContext} ordinals. */
export type ColorContext = 0 | 1 | 2 | 3;

/** Raster format of an image; `Unknown` marks "no image bytes found". */
export const ImageFormat: Readonly<{
  Unknown: 0;
  Png: 1;
  Jpeg: 2;
  Gif: 3;
  Bmp: 4;
}>;
/** Union of the {@link ImageFormat} ordinals. */
export type ImageFormat = 0 | 1 | 2 | 3 | 4;

/** What a drawing anchor holds. */
export const DrawingObjectKind: Readonly<{
  Picture: 0;
  Shape: 1;
  Chart: 2;
  Group: 3;
  Connector: 4;
  GraphicFrame: 5;
  Other: 6;
}>;
/** Union of the {@link DrawingObjectKind} ordinals. */
export type DrawingObjectKind = 0 | 1 | 2 | 3 | 4 | 5 | 6;

/** The text direction of a shape (`a:bodyPr/@vert`). */
export const ShapeTextVert: Readonly<{
  Horz: 0;
  Vert: 1;
  Vert270: 2;
  EaVert: 3;
  WordArtVert: 4;
  WordArtVertRtl: 5;
  MongolianVert: 6;
}>;
/** Union of the {@link ShapeTextVert} ordinals. */
export type ShapeTextVert = 0 | 1 | 2 | 3 | 4 | 5 | 6;

/** The vertical position of a shape's text in its frame (`a:bodyPr/@anchor`). */
export const ShapeTextAnchor: Readonly<{
  Top: 0;
  Center: 1;
  Bottom: 2;
  Justify: 3;
  Distributed: 4;
}>;
/** Union of the {@link ShapeTextAnchor} ordinals. */
export type ShapeTextAnchor = 0 | 1 | 2 | 3 | 4;

/** The horizontal alignment of a shape's paragraphs (`a:pPr/@algn`). */
export const ShapeTextAlign: Readonly<{
  Left: 0;
  Center: 1;
  Right: 2;
  Justify: 3;
  Distributed: 4;
  JustifyLow: 5;
  ThaiDistributed: 6;
}>;
/** Union of the {@link ShapeTextAlign} ordinals. */
export type ShapeTextAlign = 0 | 1 | 2 | 3 | 4 | 5 | 6;

/** The anchor element type of a drawing object. `Default` is input only: the operation's default kind (`OneCell`
 *  for a picture, `TwoCell` for a chart, shape or slicer; an update keeps the object's kind). A read never
 *  returns it. */
export const AnchorKind: Readonly<{
  Default: 0;
  OneCell: 1;
  TwoCell: 2;
  Absolute: 3;
}>;
/** Union of the {@link AnchorKind} ordinals. */
export type AnchorKind = 0 | 1 | 2 | 3;

/** How a drawing object follows row and column edits. `Default` is input only: the anchor's own kind. A read
 *  reports the stored value, never `Default`. */
export const AnchorEditAs: Readonly<{
  Default: 0;
  OneCell: 1;
  TwoCell: 2;
  Absolute: 3;
}>;
/** Union of the {@link AnchorEditAs} ordinals. */
export type AnchorEditAs = 0 | 1 | 2 | 3;

/** Table slicer item order. */
export const SlicerSortOrder: Readonly<{
  Ascending: 0;
  Descending: 1;
}>;
/** Union of the {@link SlicerSortOrder} ordinals. */
export type SlicerSortOrder = 0 | 1;

/** How a table slicer shows items other filters exclude. */
export const SlicerCrossFilter: Readonly<{
  ShowItemsWithDataAtTop: 0;
  ShowItemsWithNoData: 1;
  None: 2;
}>;
/** Union of the {@link SlicerCrossFilter} ordinals. */
export type SlicerCrossFilter = 0 | 1 | 2;

/** Sparkline group type. */
export const SparklineType: Readonly<{
  Line: 0;
  Column: 1;
  Stacked: 2;
}>;
/** Union of the {@link SparklineType} ordinals. */
export type SparklineType = 0 | 1 | 2;

/** Sparkline axis scaling. */
export const SparklineAxisType: Readonly<{
  Individual: 0;
  Group: 1;
  Custom: 2;
}>;
/** Union of the {@link SparklineAxisType} ordinals. */
export type SparklineAxisType = 0 | 1 | 2;

/** Plot group type. */
export const ChartPlotType: Readonly<{
  Bar: 0;
  Bar3D: 1;
  Line: 2;
  Line3D: 3;
  Area: 4;
  Area3D: 5;
  Pie: 6;
  Pie3D: 7;
  Doughnut: 8;
  OfPie: 9;
  Scatter: 10;
  Bubble: 11;
  Radar: 12;
  Stock: 13;
  Surface: 14;
  Surface3D: 15;
  Extended: 16;
}>;
/** Union of the {@link ChartPlotType} ordinals. */
export type ChartPlotType = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16;

/** Series layout of an extended (`cx:`) chart plot, `ChartPlot.extendedLayout` (`ST_SeriesLayout`). */
export const ChartExtendedLayout: Readonly<{
  BoxWhisker: 0;
  ClusteredColumn: 1;
  Funnel: 2;
  ParetoLine: 3;
  RegionMap: 4;
  Sunburst: 5;
  Treemap: 6;
  Waterfall: 7;
}>;
/** Union of the {@link ChartExtendedLayout} ordinals. */
export type ChartExtendedLayout = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** Series grouping of a column, bar, line or area plot. */
export const ChartGrouping: Readonly<{
  Clustered: 0;
  Stacked: 1;
  PercentStacked: 2;
  Standard: 3;
}>;
/** Union of the {@link ChartGrouping} ordinals. */
export type ChartGrouping = 0 | 1 | 2 | 3;

/** How blank cells are plotted, by charts and sparklines; a chart without the element reads `null`. */
export const BlanksAs: Readonly<{
  Zero: 0;
  Gap: 1;
  Span: 2;
}>;
/** Union of the {@link BlanksAs} ordinals. */
export type BlanksAs = 0 | 1 | 2;

/** How a resolved point is drawn. */
export const ChartPointState: Readonly<{
  Value: 0;
  Gap: 1;
  Connect: 2;
}>;
/** Union of the {@link ChartPointState} ordinals. */
export type ChartPointState = 0 | 1 | 2;

/** Axis kind. */
export const ChartAxisKind: Readonly<{
  Category: 0;
  Value: 1;
  Date: 2;
  Series: 3;
}>;
/** Union of the {@link ChartAxisKind} ordinals. */
export type ChartAxisKind = 0 | 1 | 2 | 3;

/** The side of the plot area an axis sits on. */
export const ChartAxisPosition: Readonly<{
  Bottom: 0;
  Top: 1;
  Left: 2;
  Right: 3;
}>;
/** Union of the {@link ChartAxisPosition} ordinals. */
export type ChartAxisPosition = 0 | 1 | 2 | 3;

/** Bar direction of a bar-family plot: vertical columns or horizontal bars. */
export const ChartBarDirection: Readonly<{
  Column: 0;
  Bar: 1;
}>;
/** Union of the {@link ChartBarDirection} ordinals. */
export type ChartBarDirection = 0 | 1;

/** Where an axis crosses its cross axis; `At` uses `crossesAt`. */
export const ChartAxisCrosses: Readonly<{
  AutoZero: 0;
  Min: 1;
  Max: 2;
  At: 3;
}>;
/** Union of the {@link ChartAxisCrosses} ordinals. */
export type ChartAxisCrosses = 0 | 1 | 2 | 3;

/** Title kind; `Auto` is a title element without text, left to the viewer. A chart or axis without a title reads
 *  `null` for the whole title. */
export const ChartTitleKind: Readonly<{
  Text: 1;
  Ref: 2;
  Auto: 3;
}>;
/** Union of the {@link ChartTitleKind} ordinals. */
export type ChartTitleKind = 1 | 2 | 3;

/** Whether series run down columns or across rows; `Auto` follows Excel. */
export const ChartSeriesDirection: Readonly<{
  Auto: 0;
  Columns: 1;
  Rows: 2;
}>;
/** Union of the {@link ChartSeriesDirection} ordinals. */
export type ChartSeriesDirection = 0 | 1 | 2;

/** Legend position, in `ST_LegendPos` order with the OOXML default `Right` at zero. A chart without a legend
 *  reads `null` for the whole legend. */
export const ChartLegendPosition: Readonly<{
  Right: 0;
  Bottom: 1;
  TopRight: 2;
  Left: 3;
  Top: 4;
}>;
/** Union of the {@link ChartLegendPosition} ordinals. */
export type ChartLegendPosition = 0 | 1 | 2 | 3 | 4;

/** Outline dash style. */
export const ChartLineDash: Readonly<{
  Solid: 0;
  Dash: 1;
  Dot: 2;
  DashDot: 3;
  Other: 4;
  SysDot: 5;
  SysDash: 6;
  LgDash: 7;
  LgDashDot: 8;
  LgDashDotDot: 9;
  SysDashDot: 10;
  SysDashDotDot: 11;
}>;
/** Union of the {@link ChartLineDash} ordinals. */
export type ChartLineDash = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11;

/** The decoration at one end of a line (`a:headEnd` / `a:tailEnd`). */
export const ChartLineEndType: Readonly<{
  None: 0;
  Triangle: 1;
  Stealth: 2;
  Diamond: 3;
  Oval: 4;
  Arrow: 5;
}>;
/** Union of the {@link ChartLineEndType} ordinals. */
export type ChartLineEndType = 0 | 1 | 2 | 3 | 4 | 5;

/** The width or length of a line end; `Medium` is the OOXML default. */
export const ChartLineEndSize: Readonly<{
  Medium: 0;
  Small: 1;
  Large: 2;
}>;
/** Union of the {@link ChartLineEndSize} ordinals. */
export type ChartLineEndSize = 0 | 1 | 2;

/** Marker symbol. `Picture` is read-only: a patch carrying it is rejected. */
export const ChartMarkerSymbol: Readonly<{
  None: 0;
  Auto: 1;
  Circle: 2;
  Square: 3;
  Diamond: 4;
  Triangle: 5;
  X: 6;
  Star: 7;
  Plus: 8;
  Dot: 9;
  Dash: 10;
  Picture: 11;
}>;
/** Union of the {@link ChartMarkerSymbol} ordinals. */
export type ChartMarkerSymbol = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11;

/** Data label position. */
export const ChartLabelPosition: Readonly<{
  BestFit: 0;
  Center: 1;
  InsideBase: 2;
  InsideEnd: 3;
  OutsideEnd: 4;
  Above: 5;
  Below: 6;
  Left: 7;
  Right: 8;
}>;
/** Union of the {@link ChartLabelPosition} ordinals. */
export type ChartLabelPosition = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8;

/** How a colour was resolved. `Exact` is a literal or workbook-supplied
 *  colour; `DefaultTheme` / `ThemeUnparseable` mean the current Excel Office (Aptos) theme was used because
 *  the theme part is absent / unparseable; `IndexOutOfRange` is black; `AutoContext` is an automatic colour
 *  (black for font and border, white for fills). */
export const ColorResolution: Readonly<{
  Exact: 0;
  DefaultTheme: 1;
  IndexOutOfRange: 2;
  ThemeUnparseable: 3;
  AutoContext: 4;
}>;
/** Union of the {@link ColorResolution} ordinals. */
export type ColorResolution = 0 | 1 | 2 | 3 | 4;

/** Where `getThemeFonts` read the theme from. */
export const ThemeSource: Readonly<{
  Part: 0;
  Default: 1;
  Unparseable: 2;
}>;
/** Union of the {@link ThemeSource} ordinals. */
export type ThemeSource = 0 | 1 | 2;

/** Where `getEffectiveStyle` took its xf from. */
export const EffectiveStyleSource: Readonly<{
  Cell: 0;
  Row: 1;
  Column: 2;
  Default: 3;
}>;
/** Union of the {@link EffectiveStyleSource} ordinals. */
export type EffectiveStyleSource = 0 | 1 | 2 | 3;
