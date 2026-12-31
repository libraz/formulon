/** One sparkline: the data `source` range and the `location` cell that shows it. */
export interface Sparkline {
  /** The data range the sparkline plots, stored text without a sheet name on the group's sheet; `null` when the source
   *  was deleted or the stored range text does not resolve, in which case that text is kept so the sparkline is
   *  written back unchanged. */
  readonly source: SheetRect | null;
  /** The single cell that shows the sparkline. */
  readonly location: CellAddress;
}

/** One sparkline of an input. The {@link Sparkline} a read returns passes as is. */
export interface SparklineInput {
  /** The data range, as a range record or sheet-qualified A1 text; unqualified text resolves on the receiving sheet.
   *  Text may also be a 3-D span, another workbook's range, a defined name or `#REF!`; a union, structured
   *  reference, expression or text with a tab or carriage return fails with `StatusCode.InvalidArgument`. `null`
   *  stores a sparkline whose source was deleted, as `#REF!` does, and `''` is `StatusCode.InvalidArgument`. */
  source: SheetRect | string | null;
  /** The cell that shows the sparkline, as an address record or A1 text. */
  location: CellAddress | string;
}

/** A sparkline group of the sheet's worksheet extension list. */
export interface SparklineGroup {
  /** The group's id: an opaque string, unique on its sheet, stable while the workbook is open and not saved; a read
   *  always carries one. A session handle valid only in its workbook, it is ignored on add. */
  readonly id: SparklineGroupId;
  /** The sparkline type: line, column or stacked (win/loss). */
  readonly type: SparklineType;
  /** Colour of the line or columns; `null` when the group states none. */
  readonly colorSeries: Color | null;
  /** Colour of negative points; `null` when the group states none. */
  readonly colorNegative: Color | null;
  /** Colour of the horizontal axis; `null` when the group states none. */
  readonly colorAxis: Color | null;
  /** Colour of the markers; `null` when the group states none. */
  readonly colorMarkers: Color | null;
  /** Colour of the first point; `null` when the group states none. */
  readonly colorFirst: Color | null;
  /** Colour of the last point; `null` when the group states none. */
  readonly colorLast: Color | null;
  /** Colour of the highest point; `null` when the group states none. */
  readonly colorHigh: Color | null;
  /** Colour of the lowest point; `null` when the group states none. */
  readonly colorLow: Color | null;
  /** `true` to show a marker at every point of a line sparkline. */
  readonly markers: boolean;
  /** `true` to highlight the highest point. */
  readonly high: boolean;
  /** `true` to highlight the lowest point. */
  readonly low: boolean;
  /** `true` to highlight the first point. */
  readonly first: boolean;
  /** `true` to highlight the last point. */
  readonly last: boolean;
  /** `true` to highlight negative points. */
  readonly negative: boolean;
  /** `true` to show the horizontal axis. */
  readonly displayXAxis: boolean;
  /** `true` to plot data in hidden rows and columns. */
  readonly displayHidden: boolean;
  /** `true` to plot the group right to left; the default is `false`. */
  readonly rightToLeft: boolean;
  /** How the vertical axis minimum is chosen: per sparkline, shared by the group, or the custom value. */
  readonly minAxisType: SparklineAxisType;
  /** How the vertical axis maximum is chosen: per sparkline, shared by the group, or the custom value. */
  readonly maxAxisType: SparklineAxisType;
  /** The custom vertical axis minimum; `null` when not set. */
  readonly manualMin: number | null;
  /** The custom vertical axis maximum; `null` when not set. */
  readonly manualMax: number | null;
  /** `true` to space points by a date axis. */
  readonly dateAxis: boolean;
  /** The group's date range, stored text without a sheet name on the group's sheet; `null` when absent or when its
   *  stored text does not resolve. */
  readonly dateAxisRange: SheetRect | null;
  /** Line width in points; 0.75 for a new group. */
  readonly lineWidthPt: number;
  /** How empty cells are plotted: as a gap, as zero, or by connecting the neighbours. */
  readonly emptyCellsAs: BlanksAs;
  /** The sparklines of the group. */
  readonly sparklines: readonly Sparkline[];
}

/** Input of `addSparklineGroup`: every modelled field, each defaulting as a new line group does when left out; a colour
 *  of `null` is no colour. `sparklines` is required by an add. A `SparklineGroup` read back passes as is; its `id`,
 *  a session handle valid only in its workbook, is ignored on add. */
export interface SparklineGroupInput {
  /** The sparkline type: line, column or stacked (win/loss). */
  type?: SparklineType;
  /** Colour of the line or columns; `null` for no colour. */
  colorSeries?: ColorInput | null;
  /** Colour of negative points; `null` for no colour. */
  colorNegative?: ColorInput | null;
  /** Colour of the horizontal axis; `null` for no colour. */
  colorAxis?: ColorInput | null;
  /** Colour of the markers; `null` for no colour. */
  colorMarkers?: ColorInput | null;
  /** Colour of the first point; `null` for no colour. */
  colorFirst?: ColorInput | null;
  /** Colour of the last point; `null` for no colour. */
  colorLast?: ColorInput | null;
  /** Colour of the highest point; `null` for no colour. */
  colorHigh?: ColorInput | null;
  /** Colour of the lowest point; `null` for no colour. */
  colorLow?: ColorInput | null;
  /** `true` to show a marker at every point of a line sparkline. */
  markers?: boolean;
  /** `true` to highlight the highest point. */
  high?: boolean;
  /** `true` to highlight the lowest point. */
  low?: boolean;
  /** `true` to highlight the first point. */
  first?: boolean;
  /** `true` to highlight the last point. */
  last?: boolean;
  /** `true` to highlight negative points. */
  negative?: boolean;
  /** `true` to show the horizontal axis. */
  displayXAxis?: boolean;
  /** `true` to plot data in hidden rows and columns. */
  displayHidden?: boolean;
  /** `true` to plot the group right to left; the default is `false`. */
  rightToLeft?: boolean;
  /** How the vertical axis minimum is chosen: per sparkline, shared by the group, or the custom value. */
  minAxisType?: SparklineAxisType;
  /** How the vertical axis maximum is chosen: per sparkline, shared by the group, or the custom value. */
  maxAxisType?: SparklineAxisType;
  /** The custom vertical axis minimum; `null` when not set. */
  manualMin?: number | null;
  /** The custom vertical axis maximum; `null` when not set. */
  manualMax?: number | null;
  /** `true` to space points by a date axis. */
  dateAxis?: boolean;
  /** The group's date range, as a range record or sheet-qualified A1 text; `null` for none. `''` and text with a tab
   *  or carriage return are `StatusCode.InvalidArgument`. */
  dateAxisRange?: SheetRect | string | null;
  /** Line width in points; 0.75 for a new group. */
  lineWidthPt?: number;
  /** How empty cells are plotted: as a gap, as zero, or by connecting the neighbours. */
  emptyCellsAs?: BlanksAs;
  /** The sparklines of the group; an add needs at least one. */
  sparklines?: readonly SparklineInput[];
}

/** Argument of `updateSparklineGroup`: every {@link SparklineGroupInput} key, each optional. A key left out is
 *  unchanged; `manualMin`, `manualMax`, `dateAxisRange` and the eight colours accept `null` to clear them and no other
 *  key does (a `TypeError`). `sparklines` replaces the group's sparklines when present, keeps them when absent and must
 *  not be empty (`StatusCode.InvalidArgument`). A `SparklineGroup` read back passes as is; any unknown key fails with a
 *  `TypeError`. */
export type SparklineGroupPatch = Patch<
  SparklineGroupInput,
  | 'manualMin'
  | 'manualMax'
  | 'dateAxisRange'
  | 'colorSeries'
  | 'colorNegative'
  | 'colorAxis'
  | 'colorMarkers'
  | 'colorFirst'
  | 'colorLast'
  | 'colorHigh'
  | 'colorLow'
>;
