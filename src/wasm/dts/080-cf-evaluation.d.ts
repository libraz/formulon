/** The kind of a conditional-format rule (`<cfRule type>`). */
export const CfRuleType: Readonly<{
  Expression: 0;
  CellIs: 1;
  ColorScale: 2;
  DataBar: 3;
  IconSet: 4;
  Top10: 5;
  AboveAverage: 6;
  ContainsText: 7;
  NotContainsText: 8;
  BeginsWith: 9;
  EndsWith: 10;
  ContainsBlanks: 11;
  NotContainsBlanks: 12;
  ContainsErrors: 13;
  NotContainsErrors: 14;
  TimePeriod: 15;
  DuplicateValues: 16;
  UniqueValues: 17;
}>;
/** Union of the {@link CfRuleType} ordinals. */
export type CfRuleType = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17;

/** Comparison operator shared by `CellIs` conditional-format rules, data validation and custom AutoFilter
 *  conditions, in `ST_DataValidationOperator` order. A custom AutoFilter condition always states its operator and
 *  accepts only the six non-range members: `Between` and `NotBetween` there are `StatusCode.InvalidArgument`. */
export const ComparisonOperator: Readonly<{
  Between: 0;
  NotBetween: 1;
  Equal: 2;
  NotEqual: 3;
  LessThan: 4;
  LessThanOrEqual: 5;
  GreaterThan: 6;
  GreaterThanOrEqual: 7;
}>;
/** Union of the {@link ComparisonOperator} ordinals. */
export type ComparisonOperator = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** The period of a `TimePeriod` conditional-format rule, in `ST_TimePeriod` order. `DynamicFilterType` and
 *  `PivotFilterKind` spell their shared periods the same way. */
export const DatePeriod: Readonly<{
  Today: 0;
  Yesterday: 1;
  Tomorrow: 2;
  Last7Days: 3;
  ThisMonth: 4;
  LastMonth: 5;
  NextMonth: 6;
  ThisWeek: 7;
  LastWeek: 8;
  NextWeek: 9;
}>;
/** Union of the {@link DatePeriod} ordinals. */
export type DatePeriod = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9;

/** How a conditional-format threshold reads its value (`<cfvo type>`). */
export const CfValueObjectType: Readonly<{
  Number: 0;
  Percent: 1;
  Percentile: 2;
  Min: 3;
  Max: 4;
  Formula: 5;
  /** A data-bar type: a colour-scale threshold carrying it is `InvalidArgument`. */
  AutoMin: 6;
  /** A data-bar type: a colour-scale threshold carrying it is `InvalidArgument`. */
  AutoMax: 7;
}>;
/** Union of the {@link CfValueObjectType} ordinals. */
export type CfValueObjectType = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** An icon set (`ST_IconSetType`); the leading word is the level count. The first 20 are the sets a rule draws, the
 *  last three of them x14-only; `NoIcons` is only a custom level's icon ({@link CfIconInput}). */
export const IconSetName: Readonly<{
  ThreeArrows: 0;
  ThreeArrowsGray: 1;
  ThreeFlags: 2;
  ThreeTrafficLights1: 3;
  ThreeTrafficLights2: 4;
  ThreeSigns: 5;
  ThreeSymbols: 6;
  ThreeSymbols2: 7;
  FourArrows: 8;
  FourArrowsGray: 9;
  FourRedToBlack: 10;
  FourRating: 11;
  FourTrafficLights: 12;
  FiveArrows: 13;
  FiveArrowsGray: 14;
  FiveRating: 15;
  FiveQuarters: 16;
  ThreeStars: 17;
  ThreeTriangles: 18;
  FiveBoxes: 19;
  NoIcons: 20;
}>;
/** Union of the {@link IconSetName} ordinals. */
export type IconSetName = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20;

/** A conditional-format threshold (`<cfvo>`). */
export interface CfValueObjectInput {
  /** The kind of threshold, which decides how `value` is read (a number, a percentage, a percentile, a formula, or the
   *  minimum or maximum of the data). */
  type: CfValueObjectType;
  /** The number, percentage or formula the `type` reads, with or without a leading `=` for a formula; `null` or omitted
   *  for a type that reads none (minimum, maximum). An empty string fails with `StatusCode.InvalidArgument`
   *  (api-conventions §5 rule 30). */
  value?: string | null;
  /** Whether the threshold is inclusive: `true` (the default) compares with `>=`, `false` with `>`. */
  gte?: boolean;
}

/** A conditional-format threshold (`<cfvo>`), as a read returns it. The record passes back to a rule input as is. */
export interface CfValueObject {
  /** The kind of threshold, which decides how `value` is read (a number, a percentage, a percentile, a formula, or the
   *  minimum or maximum of the data). */
  readonly type: CfValueObjectType;
  /** The number, percentage or formula the `type` reads, with a leading `=` on a formula; `null` for a type that reads
   *  none (minimum, maximum). */
  readonly value: string | null;
  /** Whether the threshold is inclusive: `true` compares with `>=`, `false` with `>`. */
  readonly gte: boolean;
}

/** The edge a data bar grows from; `Context` follows the sheet's reading direction. */
export const CfDataBarDirection: Readonly<{
  Context: 0;
  LeftToRight: 1;
  RightToLeft: 2;
}>;
/** Union of the {@link CfDataBarDirection} ordinals. */
export type CfDataBarDirection = 0 | 1 | 2;

/** Where a data bar's axis sits. */
export const CfDataBarAxisPosition: Readonly<{
  Automatic: 0;
  Middle: 1;
  None: 2;
}>;
/** Union of the {@link CfDataBarAxisPosition} ordinals. */
export type CfDataBarAxisPosition = 0 | 1 | 2;

/** The data bar of a {@link CfDataBarMatch}. The geometry is stated from the left edge. */
export interface CfMatchBar {
  /** Length of the bar as a percentage (0 to 100) of the bar area, which is the cell width less a fixed padding. */
  readonly lengthPct: number;
  /** Position of the axis as a percentage of the cell width, measured from the left edge: 0 for an axis at the left
   *  edge, 50 for a centred axis. */
  readonly axisPositionPct: number;
  /** `true` when the bar draws in the negative direction. */
  readonly isNegative: boolean;
  /** The fill colour of the bar, resolved to RGB. */
  readonly fill: Color;
  /** The border colour, resolved to RGB; `null` when the bar draws no border. */
  readonly border: Color | null;
  /** `true` when the bar is filled with a gradient. */
  readonly gradient: boolean;
  /** The direction of the rule; the geometry is stated from the left edge and a host mirrors a right-to-left bar. */
  readonly direction: CfDataBarDirection;
}

/** The icon of a {@link CfIconSetMatch}. */
export interface CfMatchIcon {
  /** The icon set the icon comes from, `ThreeArrows` .. `FiveBoxes`. */
  readonly iconSet: IconSetName;
  /** The 0-based index of the icon within the set, after the rule's reverse setting has been applied. */
  readonly iconIndex: number;
}

/** A differential-format match. `dxfIndex` is `null` when the rule applies no format. */
export interface CfFormatMatch {
  /** The kind of match; always the differential-format kind. */
  readonly kind: typeof CfMatchKind.DifferentialFormat;
  /** The workbook-global priority of the matching rule; a smaller number ranks higher. */
  readonly priority: number;
  /** The 0-based index of the differential format the rule applies; `null` when the rule applies no format. */
  readonly dxfIndex: number | null;
}

/** A colour-scale match. */
export interface CfColorScaleMatch {
  /** The kind of match; always the colour-scale kind. */
  readonly kind: typeof CfMatchKind.ColorScale;
  /** The workbook-global priority of the matching rule; a smaller number ranks higher. */
  readonly priority: number;
  /** The interpolated fill colour for the cell, resolved against the theme and palette so its `kind` is
   *  `ColorKind.Rgb`. */
  readonly color: Color;
}

/** A data-bar match. */
export interface CfDataBarMatch {
  /** The kind of match; always the data-bar kind. */
  readonly kind: typeof CfMatchKind.DataBar;
  /** The workbook-global priority of the matching rule; a smaller number ranks higher. */
  readonly priority: number;
  /** The data bar to draw for the cell. */
  readonly bar: CfMatchBar;
}

/** An icon-set match. */
export interface CfIconSetMatch {
  /** The kind of match; always the icon-set kind. */
  readonly kind: typeof CfMatchKind.IconSet;
  /** The workbook-global priority of the matching rule; a smaller number ranks higher. */
  readonly priority: number;
  /** The icon to draw for the cell. */
  readonly icon: CfMatchIcon;
}

/** Resolved CF match: one of the four kinds, told apart by `kind`. Each member carries only the fields of its
 *  kind, so `if (m.kind === CfMatchKind.DataBar) m.bar` narrows. The colours are resolved against the theme and
 *  palette, so their `kind` is `ColorKind.Rgb`. */
export type CfMatch = CfFormatMatch | CfColorScaleMatch | CfDataBarMatch | CfIconSetMatch;

/** One cell's CF result inside a viewport-range evaluation. */
export interface CfCell {
  /** The 0-based row of the cell. */
  readonly row: number;
  /** The 0-based column of the cell. */
  readonly col: number;
  /** The rules that match the cell, in ascending priority order, so the first entry is the highest priority. */
  readonly matches: readonly CfMatch[];
}
