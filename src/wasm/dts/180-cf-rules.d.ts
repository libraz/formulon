/** Options of `Sheet.evaluateCfRange`. */
export interface CfRangeEvaluationOptions {
  /** The date basis for time-period rules; the pinned clock when one is set, else today. */
  today?: DateInput | null;
  /** Whether time-period rules are evaluated; `false` makes none of them match. Defaults to `true`. */
  timePeriodRules?: boolean | null;
}

/** One CF rule, an element of `Sheet.listCfRules()`.
 *
 *  `id`, `type`, `priority`, `stopIfTrue` and `ranges` populate for every
 *  rule kind; every other key is present on every read and is `null`
 *  unless the kind noted on it uses it. A visual rule (`colorScale` / `dataBar` / `iconSet`) carries its
 *  full sub-spec, so an entry read back here can be handed straight to
 *  `addCfRule`.
 */
export interface ConditionalFormat {
  /** The rule's identifier, unique on its sheet, except that a loaded file can give two rules one id, a state Excel
   *  saves: a call taking an id then acts on the first of the two in list order. A loaded id reads upper case,
   *  unless it matches a rule's x14 link, ignoring case, and then keeps the case the file gave it. A rule whose file
   *  gives it no id reads a session id: stable while the workbook is open across edits of the rule or of other rules,
   *  row and column edits and sheet insert, remove or reorder, and never reused within the session; assigned again on
   *  load or sheet copy and never saved. A row or column edit that splits a rule's ranges into several rules keeps the
   *  id on one of them; the others read new ids. */
  readonly id: string;
  /** The kind of rule; selects which of the other members apply. */
  readonly type: CfRuleType;
  /** The workbook-global priority of the rule; a smaller number ranks higher. */
  readonly priority: number;
  /** `true` when lower-priority rules are not applied to a cell this rule matches. */
  readonly stopIfTrue: boolean;
  /** The cell ranges the rule applies to. */
  readonly ranges: readonly CellRect[];
  /** The 0-based index of the differential format the rule applies; `null` when the rule applies no format. */
  readonly dxfIndex: number | null;
  /** The first formula of the rule, leading `=` included; `null` when the rule has none. Used by expression and cell-is
   *  rules, and stored by the text and blank/error/duplicate kinds. */
  readonly formula1: string | null;
  /** The second formula of the rule, leading `=` included, for the between and not-between operators; `null` otherwise. */
  readonly formula2: string | null;
  /** The comparison operator; `null` unless the rule is a cell-is rule. */
  readonly operator: ComparisonOperator | null;
  /** The number of values (or percent of values with `percent`) a top/bottom rule selects; `null` unless the rule is a
   *  top/bottom rule. */
  readonly rank: number | null;
  /** `true` when `rank` is a percentage of the values rather than a count; `null` unless the rule is a top/bottom rule. */
  readonly percent: boolean | null;
  /** `true` when a top/bottom rule selects the lowest values; `null` unless the rule is a top/bottom rule. */
  readonly bottom: boolean | null;
  /** `true` for values above the average, `false` for below; `null` unless the rule is an above-average rule. */
  readonly aboveAverage: boolean | null;
  /** `true` when values equal to the average also match; `null` unless the rule is an above-average rule. */
  readonly equalAverage: boolean | null;
  /** The number of standard deviations from the average the rule requires; `null` for a plain comparison with the
   *  average, and unless the rule is an above-average rule. */
  readonly stdDev: number | null;
  /** The text a text rule tests for; `null` unless the rule is a contains, not-contains, begins-with or ends-with rule. */
  readonly text: string | null;
  /** The date period a time-period rule matches; `null` unless the rule is a time-period rule. */
  readonly timePeriod: DatePeriod | null;
  /** The colour-scale payload; `null` unless the rule is a colour-scale rule. */
  readonly colorScale: CfColorScale | null;
  /** The data-bar payload; `null` unless the rule is a data-bar rule. */
  readonly dataBar: CfDataBar | null;
  /** The icon-set payload; `null` unless the rule is an icon-set rule. */
  readonly iconSet: CfIconSet | null;
}

/** The payload of a `ColorScale` rule, as a read returns it. */
export interface CfColorScale {
  /** The two or three thresholds of the scale, from lowest to highest. */
  readonly thresholds: readonly CfValueObject[];
  /** The colour at each threshold, in the same order and count as `thresholds`. */
  readonly colors: readonly Color[];
}

/**
 * The payload of a `DataBar` rule, as a read returns it. In a loaded bar, the extension's border, negative
 * fill, negative border and axis colours go in file order to those it asks for (a negative border only on a bar with
 * a border); one left without a colour reads the automatic colour.
 */
export interface CfDataBar {
  /** The threshold at which the bar is shortest. */
  readonly min: CfValueObject;
  /** The threshold at which the bar is longest. */
  readonly max: CfValueObject;
  /** The fill colour of the bar. */
  readonly fill: Color;
  /** `true` (the default) shows the cell value beside the bar; `false` hides it. */
  readonly showValue: boolean;
  /** The shortest bar length as a percentage of the bar area; defaults to 10. */
  readonly minLengthPct: number;
  /** The longest bar length as a percentage of the bar area; defaults to 90. */
  readonly maxLengthPct: number;
  /** `true` fills the bar with a gradient, `false` with a solid colour. */
  readonly gradient: boolean;
  /** Where the axis between negative and positive bars sits. */
  readonly axisPosition: CfDataBarAxisPosition;
  /** The fill colour of negative bars; `null` when the rule states none, which means they use `fill`. A stated colour
   *  reads as itself, even when it equals `fill`. */
  readonly negativeFill: Color | null;
  /** The border colour of positive bars; `null` when the rule states none, which means no border. */
  readonly border: Color | null;
  /** The border colour of negative bars; `null` when the rule states none, which means no negative border. */
  readonly negativeBorder: Color | null;
  /** The colour of the axis line; opaque black when the rule states none. A loaded bar whose extension has an axis but
   *  no colour left for it reads the automatic colour. */
  readonly axisColor: Color;
  /** The edge the bar grows from. */
  readonly direction: CfDataBarDirection;
}

/** The payload of an `IconSet` rule, as a read returns it. */
export interface CfIconSet {
  /** The icon set the rule draws from, `ThreeArrows` .. `FiveBoxes`. */
  readonly name: IconSetName;
  /** The thresholds between the icons: N-1 for an icon set of N icons; the lowest bound is `floor`, not a threshold. A
   *  formula value carries its leading `=` on read. */
  readonly thresholds: readonly CfValueObject[];
  /** `true` draws the icons in reverse order; defaults to `false`. */
  readonly reverse: boolean;
  /** `true` (the default) shows the cell value beside the icon; `false` hides it. */
  readonly showValue: boolean;
  /** Round-trip only: preserved across load and save but never consulted during evaluation, since each threshold's own
   *  type decides how it is read. Defaults to `true`. */
  readonly percent: boolean;
  /** The lower bound of the lowest icon's bucket; a cell below it gets no icon. `null` when the rule states none. */
  readonly floor: CfValueObject | null;
  /** For a custom icon set, the icon drawn for each level; `null` when the set draws its own icons. */
  readonly icons: readonly CfIcon[] | null;
}

/** One level of a custom icon set. */
export interface CfIconInput {
  /** The icon set the icon comes from; the no-icons member for a level that draws nothing. `null` is a level that
   *  names no icon of a known set (index 0 only), stored as the no-icons level. Required. */
  iconSet: IconSetName | null;
  /** The 0-based index of the icon within `iconSet`. */
  iconIndex: number;
}

/** One level of a custom icon set, as a read returns it; it passes back to a rule input as is. */
export interface CfIcon {
  /** The icon set the icon comes from; the no-icons member for a level that draws nothing. `null` (with index 0)
   *  for a level whose file spelling names no icon of a known set. */
  readonly iconSet: IconSetName | null;
  /** The 0-based index of the icon within `iconSet`. */
  readonly iconIndex: number;
}

/** The members every {@link ConditionalFormatInput} shares. */
interface CfRuleInputBase {
  /** The cells the rule applies to: rectangles, unqualified A1 ranges, or one A1 string. */
  ranges: readonly (CellRect | string)[] | string;
  /** The rule's priority; omitted, zero or less is one past the highest priority already on the sheet. */
  priority?: number;
  /** `true` stops the evaluation of lower-priority rules on a cell once this rule matches; defaults to `false`. */
  stopIfTrue?: boolean;
  /** A GUID in braces, hex digits in either case, unique on the sheet; stored upper case. Omitted, the engine
   *  generates one. An id already used on the sheet fails with `StatusCode.AlreadyExists`; an empty string, or
   *  anything that is not a GUID, fails with `StatusCode.InvalidArgument`. A rule read
   *  back re-adds to another sheet as it is, or to the same sheet with `id` cleared (the sheet refuses its held id
   *  with `StatusCode.AlreadyExists`). */
  id?: string;
}

/** A rule that applies a differential format, given by `format` or `dxfIndex`. Giving both throws `TypeError`; giving
 *  neither applies no formatting. */
interface CfFormatRuleInputBase extends CfRuleInputBase {
  /** A format added to the workbook's differential formats with the rule, which applies it; an identical stored format
   *  is reused. A refused rule adds none. */
  format?: DxfInput;
  /** The index into the workbook's differential formats of the format to apply; omitted applies no format. */
  dxfIndex?: number;
}

/** `Expression`: formats a cell where `formula1` (leading `=` optional) is true. */
export interface CfExpressionRuleInput extends CfFormatRuleInputBase {
  /** Discriminant: always the expression rule kind. */
  type: typeof CfRuleType.Expression;
  /** The formula that decides whether the cell is formatted; a leading `=` is optional. An empty string fails with
   *  `StatusCode.InvalidArgument`. */
  formula1: string;
}

/** `CellIs`: compares the cell with `formula1`, and `formula2` for `Between` / `NotBetween`. */
export interface CfCellIsRuleInput extends CfFormatRuleInputBase {
  /** Discriminant: always the cell-is rule kind. */
  type: typeof CfRuleType.CellIs;
  /** How the cell is compared with `formula1` (and `formula2` for between and not-between). */
  operator: ComparisonOperator;
  /** The value or formula the cell is compared with; a leading `=` is optional. An empty string fails with
   *  `StatusCode.InvalidArgument`. */
  formula1: string;
  /** The upper bound for the between and not-between operators; a leading `=` is optional. Omitted for other operators;
   *  an empty string fails with `StatusCode.InvalidArgument`. */
  formula2?: string;
}

/** The payload of a `ColorScale` rule input. A {@link CfColorScale} read back passes as is. */
export interface CfColorScaleInput {
  /** The two or three thresholds of the scale, from lowest to highest. `AutoMin` / `AutoMax` are data-bar types; a
   *  threshold carrying one is `InvalidArgument`. */
  thresholds: readonly CfValueObjectInput[];
  /** The colour at each threshold, in the same order and count as `thresholds`. */
  colors: readonly ColorInput[];
}

/** The payload of a `DataBar` rule input. A {@link CfDataBar} read back passes as is; `null` on an optional key
 *  is the same as leaving it out. */
export interface CfDataBarInput {
  /** The threshold at which the bar is shortest. */
  min: CfValueObjectInput;
  /** The threshold at which the bar is longest. */
  max: CfValueObjectInput;
  /** The fill colour of the bar. */
  fill: ColorInput;
  /** `true` shows the cell value beside the bar, `false` hides it; omitted or `null` keeps the default, `true`. */
  showValue?: boolean | null;
  /** The shortest bar length as a percentage of the bar area; omitted or `null` keeps the default, 10. */
  minLengthPct?: number | null;
  /** The longest bar length as a percentage of the bar area; omitted or `null` keeps the default, 90. */
  maxLengthPct?: number | null;
  /** `true` fills the bar with a gradient, `false` with a solid colour; omitted or `null` keeps the default, a
   *  gradient. */
  gradient?: boolean | null;
  /** Where the axis between negative and positive bars sits; omitted or `null` keeps the default, automatic. */
  axisPosition?: CfDataBarAxisPosition | null;
  /** The fill colour of negative bars; omitted or `null` states none, and they use `fill`. A stated colour is kept when
   *  `fill` changes, even one equal to it. */
  negativeFill?: ColorInput | null;
  /** The border colour of positive bars; omitted or `null` keeps the default, no border. */
  border?: ColorInput | null;
  /** The border colour of negative bars; omitted or `null` keeps the default, no negative border. A bar with no border
   *  of its own saves no negative border. */
  negativeBorder?: ColorInput | null;
  /** The colour of the axis line; omitted or `null` keeps the default, black. */
  axisColor?: ColorInput | null;
  /** The edge the bar grows from; omitted or `null` keeps the default, the context direction (the sheet's reading
   *  direction). */
  direction?: CfDataBarDirection | null;
}

/** The payload of an `IconSet` rule input. A {@link CfIconSet} read back passes as is; `null` on an optional key
 *  is the same as leaving it out. */
export interface CfIconSetInput {
  /** The icon set the rule draws from, `ThreeArrows` .. `FiveBoxes`; `NoIcons` throws an `InvalidArgument` error. */
  name: IconSetName;
  /** The thresholds between the icons: exactly N-1 for an icon set of N icons (the lowest bound is `floor`, not a
   *  threshold); any other count is rejected as an invalid argument. A formula value takes a leading `=` with or
   *  without it. `AutoMin` / `AutoMax` are data-bar types; a threshold carrying one is `InvalidArgument`. */
  thresholds: readonly CfValueObjectInput[];
  /** `true` draws the icons in reverse order; defaults to `false`. */
  reverse?: boolean;
  /** `true` shows the cell value beside the icon, `false` hides it; omitted or `null` keeps the default, `true`. */
  showValue?: boolean | null;
  /** Round-trip only: preserved across load and save but never consulted during evaluation, since each threshold's own
   *  type decides how it is read. Omitted or `null` keeps the default, `true`. */
  percent?: boolean | null;
  /** The lower bound of the lowest icon's bucket; a cell below it gets no icon. Omitted or `null` keeps Excel's
   *  default, a percent threshold of 0. An `AutoMin` / `AutoMax` floor is `InvalidArgument`. */
  floor?: CfValueObjectInput | null;
  /** For a custom icon set, one icon per level (the set's icon count); omitted, empty or `null` uses the set's own
   *  icons. Evaluation still buckets against `name`. */
  icons?: readonly CfIconInput[] | null;
}

/** The `dataBar` payload of a {@link ConditionalFormatPatch}: any {@link CfDataBarInput} key, each optional. An
 *  omitted key keeps the rule's value; `null` on every key but `min`, `max` and `fill` restores the default named in
 *  {@link CfDataBarInput}, and on those three is a `TypeError`. A {@link CfDataBar} read back is accepted and
 *  changes nothing. */
export type CfDataBarPatch = Patch<
  CfDataBarInput,
  | 'showValue'
  | 'minLengthPct'
  | 'maxLengthPct'
  | 'gradient'
  | 'axisPosition'
  | 'negativeFill'
  | 'border'
  | 'negativeBorder'
  | 'axisColor'
  | 'direction'
>;

/** The `iconSet` payload of a {@link ConditionalFormatPatch}: any {@link CfIconSetInput} key, each optional. An
 *  omitted key keeps the rule's value; `null` on `showValue`, `percent`, `floor` and `icons` restores the default
 *  named in {@link CfIconSetInput}, and on `name`, `thresholds` and `reverse` is a `TypeError`. A {@link CfIconSet}
 *  read back is accepted and changes nothing. */
export type CfIconSetPatch = Patch<CfIconSetInput, 'showValue' | 'percent' | 'floor' | 'icons'>;

/** The `colorScale` payload of a {@link ConditionalFormatPatch}: any {@link CfColorScaleInput} key, each optional. An
 *  omitted key keeps the rule's value and `null` on any key is a `TypeError`, since neither key has a default. A
 *  {@link CfColorScale} read back is accepted and changes nothing. */
export type CfColorScalePatch = Patch<CfColorScaleInput>;

/** `ColorScale`: two or three thresholds with as many colours. */
export interface CfColorScaleRuleInput extends CfRuleInputBase {
  /** Discriminant: always the colour-scale rule kind. */
  type: typeof CfRuleType.ColorScale;
  /** The colour-scale payload. */
  colorScale: CfColorScaleInput;
}

/** `DataBar`. */
export interface CfDataBarRuleInput extends CfRuleInputBase {
  /** Discriminant: always the data-bar rule kind. */
  type: typeof CfRuleType.DataBar;
  /** The data-bar payload. */
  dataBar: CfDataBarInput;
}

/** `IconSet`: the cell's bucket among the thresholds picks an icon of `name`. */
export interface CfIconSetRuleInput extends CfRuleInputBase {
  /** Discriminant: always the icon-set rule kind. */
  type: typeof CfRuleType.IconSet;
  /** The icon-set payload. */
  iconSet: CfIconSetInput;
}

/** `Top10`: the top (or with `bottom`, the bottom) `rank` values, or `rank` percent with `percent`. */
export interface CfTop10RuleInput extends CfFormatRuleInputBase {
  /** Discriminant: always the top/bottom rule kind. */
  type: typeof CfRuleType.Top10;
  /** The number of values to select, or the percentage of values when `percent` is set. */
  rank?: number;
  /** `true` reads `rank` as a percentage of the values rather than a count; defaults to `false`. */
  percent?: boolean;
  /** `true` selects the lowest values instead of the highest; defaults to `false`. */
  bottom?: boolean;
}

/** `AboveAverage`: values above (or with `aboveAverage: false`, below) the mean, optionally by `stdDev`
 *  standard deviations. */
export interface CfAboveAverageRuleInput extends CfFormatRuleInputBase {
  /** Discriminant: always the above-average rule kind. */
  type: typeof CfRuleType.AboveAverage;
  /** `true` matches values above the average, `false` values below it; omitted or `null` is the default, above. */
  aboveAverage?: boolean | null;
  /** `true` also matches values equal to the average; defaults to `false`. */
  equalAverage?: boolean;
  /** The number of standard deviations from the average a value must differ by; omitted compares with the average
   *  itself. Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`. */
  stdDev?: number;
}

/** `ContainsText` / `NotContainsText` / `BeginsWith` / `EndsWith`: a text test against `text`. `formula1` is the
 *  stored test formula Excel writes beside it; omit it to have it derived. */
export interface CfTextRuleInput extends CfFormatRuleInputBase {
  /** The text test: contains, not-contains, begins-with or ends-with. */
  type:
    | typeof CfRuleType.ContainsText
    | typeof CfRuleType.NotContainsText
    | typeof CfRuleType.BeginsWith
    | typeof CfRuleType.EndsWith;
  /** The text the cell is tested against. An empty string is a value, as Excel stores it: it is kept and read back as
   *  `""`, and the rule matches every cell that is not an error. */
  text: string;
  /** The stored test formula Excel writes beside the rule; omitted or `null` derives it, an empty string fails with
   *  `StatusCode.InvalidArgument`. */
  formula1?: string;
}

/** `TimePeriod`: a date in `timePeriod` relative to today. */
export interface CfTimePeriodRuleInput extends CfFormatRuleInputBase {
  /** Discriminant: always the time-period rule kind. */
  type: typeof CfRuleType.TimePeriod;
  /** The date period, relative to today, that a cell's date must fall in. */
  timePeriod: DatePeriod;
  /** The stored test formula Excel writes beside the rule; omitted or `null` derives it. */
  formula1?: string;
}

/** `ContainsBlanks` / `NotContainsBlanks` / `ContainsErrors` / `NotContainsErrors` / `DuplicateValues` /
 *  `UniqueValues`: a test with no operand. `formula1` is the stored test formula, derived when omitted. */
export interface CfPlainRuleInput extends CfFormatRuleInputBase {
  /** The test: blanks, errors, duplicate values or unique values, or the negation of blanks or errors. */
  type:
    | typeof CfRuleType.ContainsBlanks
    | typeof CfRuleType.NotContainsBlanks
    | typeof CfRuleType.ContainsErrors
    | typeof CfRuleType.NotContainsErrors
    | typeof CfRuleType.DuplicateValues
    | typeof CfRuleType.UniqueValues;
  /** The stored test formula; omitted or `null` derives it. */
  formula1?: string;
}

/** Argument of `Sheet.addCfRule(rule)`, discriminated by `type`: each member carries the fields its kind uses.
 *  A colour takes a {@link ColorInput}. A formula that does not parse fails with its parser status, with
 *  `FormulonError.parseError` set and the field named in `context` (`field=rule.formula1`). */
export type ConditionalFormatInput =
  | CfExpressionRuleInput
  | CfCellIsRuleInput
  | CfColorScaleRuleInput
  | CfDataBarRuleInput
  | CfIconSetRuleInput
  | CfTop10RuleInput
  | CfAboveAverageRuleInput
  | CfTextRuleInput
  | CfTimePeriodRuleInput
  | CfPlainRuleInput;

/** The keys of every {@link ConditionalFormatInput} kind except `type`, `id` and `format` (a patch sets
 *  `dxfIndex`); see {@link ConditionalFormatPatch}. */
export interface ConditionalFormatPatchFields {
  /** The cell ranges the rule applies to, as rectangles or A1 text. */
  ranges: readonly (CellRect | string)[] | string;
  /** The workbook-global priority of the rule; a smaller number ranks higher. */
  priority: number;
  /** `true` stops lower-priority rules from applying to a cell this rule matches. */
  stopIfTrue: boolean;
  /** The 0-based index of the differential format the rule applies. */
  dxfIndex: number;
  /** The comparison operator of a cell-is rule. */
  operator: ComparisonOperator;
  /** The first formula of the rule; a leading `=` is optional. */
  formula1: string;
  /** The second formula of the rule, for the between and not-between operators; a leading `=` is optional. */
  formula2: string;
  /** The payload of a colour-scale rule. */
  colorScale: CfColorScalePatch;
  /** The payload of a data-bar rule. */
  dataBar: CfDataBarPatch;
  /** The payload of an icon-set rule. */
  iconSet: CfIconSetPatch;
  /** The number of values (or percentage with `percent`) a top/bottom rule selects. */
  rank: number;
  /** `true` reads `rank` as a percentage of the values. */
  percent: boolean;
  /** `true` selects the lowest values. */
  bottom: boolean;
  /** `true` matches values above the average, `false` below. */
  aboveAverage: boolean;
  /** `true` also matches values equal to the average. */
  equalAverage: boolean;
  /** The number of standard deviations from the average a value must differ by. Must be finite; NaN or infinity fails
   *  with `StatusCode.InvalidArgument`. */
  stdDev: number;
  /** The text a text rule tests for. */
  text: string;
  /** The date period a time-period rule matches. */
  timePeriod: DatePeriod;
}

/** Argument of `Sheet.updateCfRule`: any {@link ConditionalFormatPatchFields} key, each optional. A key left out is
 *  unchanged; `dxfIndex`, `formula1` and `formula2` accept `null` to clear them and no other top-level key does (a
 *  `TypeError`). Inside `colorScale`, `dataBar` and `iconSet` the same per-key rule applies: an omitted key keeps
 *  and `null` on a defaulted key restores its default; see {@link CfColorScalePatch}, {@link CfDataBarPatch} and
 *  {@link CfIconSetPatch}. The rule's `type` and `id` cannot change. A key the rule's kind does not use passes the type
 *  check and fails with `StatusCode.InvalidArgument` at run time, unless it is `null` or equals the rule's current
 *  value, which changes nothing; the whole patch is validated before anything changes. */
export type ConditionalFormatPatch = Patch<ConditionalFormatPatchFields, 'dxfIndex' | 'formula1' | 'formula2'>;
