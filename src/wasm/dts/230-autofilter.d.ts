/** One `<dateGroupItem>` of a values filter. `grouping` says how many leading fields the item states, from
 *  `year` down to its granularity. A stated field is range-checked: outside its range the setter throws an
 *  `InvalidArgument` error and a file loads its AutoFilter opaque. A field finer than `grouping` is never matched;
 *  it is kept as given, an xlsb save writes it back (a month or day of 0 as 1, as Excel's year items store), and
 *  an xlsx save drops it, as Excel's own does. */
export interface AutoFilterDateGroup {
  /** Calendar year, 0 to 32767. */
  readonly year: number;
  /** Month of the year, 1 to 12 when the grouping is month or finer; otherwise kept as stored, 0 to 65535. */
  readonly month: number;
  /** Day of the month, 1 to 31 (not checked against the month) when the grouping is day or finer; otherwise kept
   *  as stored, 0 to 4294967295. */
  readonly day: number;
  /** Hour of the day, 0 to 23 when the grouping is hour or finer; otherwise 0 to 65535. */
  readonly hour: number;
  /** Minute of the hour, 0 to 59 when the grouping is minute or finer; otherwise 0 to 65535. */
  readonly minute: number;
  /** Second of the minute, 0 to 59 when the grouping is second; otherwise 0 to 65535. */
  readonly second: number;
  /** The granularity the item matches at. */
  readonly grouping: DateTimeGrouping;
}

/** One condition of a custom AutoFilter column (`<customFilter>`). `operator` is a `ComparisonOperator` other
 *  than `Between` and `NotBetween` (`StatusCode.InvalidArgument`); `value` is the `<customFilter val>` text. */
export interface AutoFilterCondition {
  /** The comparison applied to the cell; any comparison other than between and not-between. */
  readonly operator: ComparisonOperator;
  /** The text the cell is compared with (`customFilter val`). */
  readonly value: string;
}

/** Input form of {@link AutoFilterCondition}. */
export interface AutoFilterConditionInput {
  /** The comparison applied to the cell; any comparison other than between and not-between. Required. */
  operator: ComparisonOperator;
  /** The text the cell is compared with (`customFilter val`). Required. */
  value: string;
}

/** One `<filterColumn>`. `kind` selects the criterion and only that criterion's fields are read on input; on
 *  output every other criterion's fields are zero. */
export interface AutoFilterColumn {
  /** The column's 0-based offset from the filter range's first column. */
  readonly columnOffset: number;
  /** `true` when the column's filter button is hidden. */
  readonly hiddenButton: boolean;
  /** `true` when the column's filter button is shown; default `true`. */
  readonly showButton: boolean;
  /** Which criterion the column filters on; only that criterion's fields are meaningful. */
  readonly kind: FilterKind;
  /** `true` when the values filter also matches blank cells. */
  readonly filterBlank: boolean;
  /** The displayed texts the values filter keeps. */
  readonly values: readonly string[];
  /** The date-group items the values filter keeps. */
  readonly dateGroups: readonly AutoFilterDateGroup[];
  /** `true` when the two custom conditions are joined by AND, `false` when by OR. */
  readonly customAnd: boolean;
  /** The one or two custom conditions; empty unless the kind is custom. */
  readonly conditions: readonly AutoFilterCondition[];
  /** `true` when the top-10 filter keeps the top items, `false` for the bottom ones. */
  readonly top: boolean;
  /** `true` when `topValue` is a percentage rather than an item count. */
  readonly percent: boolean;
  /** The top-10 filter's rank: how many items, or what percentage. */
  readonly topValue: number;
  /** The cell value Excel last stored as the top-10 threshold; `null` when absent. */
  readonly filterValue: number | null;
  /** Which dynamic criterion the column filters on, such as above average or this month. */
  readonly dynamicType: DynamicFilterType;
  /** The lower bound Excel last stored for the dynamic filter; `null` when absent. */
  readonly dynamicValue: number | null;
  /** The upper bound Excel last stored for the dynamic filter; `null` when absent. */
  readonly dynamicMaxValue: number | null;
  /** The ISO date text of the dynamic filter's lower bound, kept as written; `null` when absent. */
  readonly valueIso: string | null;
  /** The ISO date text of the dynamic filter's upper bound, kept as written; `null` when absent. */
  readonly maxValueIso: string | null;
  /** The index of the differential format whose fill or font colour the color filter matches; `null` when the column
   *  names none. */
  readonly dxfIndex: number | null;
  /** `true` when the color filter matches the cell fill, `false` when it matches the font colour. */
  readonly cellColor: boolean;
  /** The icon set the icon filter's icon comes from, one of the built-in sets (`ThreeArrows` .. `FiveQuarters`). */
  readonly iconSet: IconSetName;
  /** The index of the icon the icon filter keeps; `null` when the filter names no icon. A file can store an index past
   *  2147483647; it reads as 2147483647, and setting that value back keeps the stored index. */
  readonly iconIndex: number | null;
}

/** One `<sortCondition>`. `sortBy` is a `SortBy`. */
export interface AutoFilterSortCondition {
  /** The cells the condition sorts by, the key column of the sorted range. */
  readonly range: CellRect;
  /** `true` sorts in descending order. */
  readonly descending: boolean;
  /** What the condition sorts by: the value, the cell colour, the font colour or the icon. */
  readonly sortBy: SortBy;
  /** The custom sort list, as comma-separated items; `null` when the condition uses none. */
  readonly customList: string | null;
  /** The index of the differential format whose colour the condition sorts by; `null` when it names none. */
  readonly dxfIndex: number | null;
  /** The icon set the condition's icon comes from, one of the built-in sets (`ThreeArrows` .. `FiveQuarters`). */
  readonly iconSet: IconSetName;
  /** The index of the icon the condition sorts by; `null` when it names no icon. A file can store an index past
   *  2147483647; it reads as 2147483647, and setting that value back keeps the stored index. */
  readonly iconIndex: number | null;
}

/** The `<sortState>` of an AutoFilter. `sortMethod` is a
 *  `SortMethod`. */
export interface AutoFilterSortState {
  /** The cells the sort applies to. */
  readonly range: CellRect;
  /** `true` when the sort is by columns (left to right) rather than by rows. */
  readonly columnSort: boolean;
  /** `true` when text comparison is case-sensitive. */
  readonly caseSensitive: boolean;
  /** How East Asian text is ordered: by default order, by pinyin or by stroke count. */
  readonly sortMethod: SortMethod;
  /** The sort conditions, in priority order. */
  readonly conditions: readonly AutoFilterSortCondition[];
}

/** A sheet or table AutoFilter. `range` includes the header row; `columns`
 *  must be in strictly ascending `columnOffset` order inside it. */
export interface AutoFilter {
  /** The filtered range, header row included. */
  readonly range: CellRect;
  /** The filter columns, in strictly ascending column-offset order. */
  readonly columns: readonly AutoFilterColumn[];
  /** The AutoFilter's sort state; `null` when it has none. */
  readonly sort: AutoFilterSortState | null;
}

/** Input form of {@link AutoFilterDateGroup}, with the same ranges. `year` is required; the other fields read as
 *  0 when omitted, and `grouping` as `DateTimeGrouping.Year`. */
export interface AutoFilterDateGroupInput {
  /** Calendar year, 0 to 32767. Required: 0 is a valid year. */
  year: number;
  /** Month of the year, 1 to 12 when the grouping is month or finer; otherwise kept as stored, 0 to 65535. Omitted
   *  reads as 0. */
  month?: number;
  /** Day of the month, 1 to 31 when the grouping is day or finer; otherwise kept as stored, 0 to 4294967295. Omitted
   *  reads as 0. */
  day?: number;
  /** Hour of the day, 0 to 23 when the grouping is hour or finer; otherwise kept as stored, 0 to 65535. Omitted
   *  reads as 0. */
  hour?: number;
  /** Minute of the hour, 0 to 59 when the grouping is minute or finer; otherwise kept as stored, 0 to 65535.
   *  Omitted reads as 0. */
  minute?: number;
  /** Second of the minute, 0 to 59 when the grouping is second; otherwise kept as stored, 0 to 65535. Omitted
   *  reads as 0. */
  second?: number;
  /** The granularity the item matches at; omitted reads as year. */
  grouping?: DateTimeGrouping;
}

/** Input form of {@link AutoFilterColumn}; only `columnOffset` is required. Omitted
 *  fields read as zero / false / empty / `null`, except `showButton` and `top`
 *  (true) and `dxfIndex` (absent). */
export interface AutoFilterColumnInput {
  /** 0-based offset of the column from the first column of the AutoFilter range. Required. */
  columnOffset: number;
  /** `true` to hide the column's filter dropdown button; omitted reads as `false`. */
  hiddenButton?: boolean;
  /** `true` to show the column's filter dropdown button; omitted reads as `true`. */
  showButton?: boolean;
  /** The kind of criterion the column filters on; only that criterion's fields are read. */
  kind?: FilterKind;
  /** `true` to match blank cells (value filters). */
  filterBlank?: boolean;
  /** The displayed texts to match (value filters). */
  values?: readonly string[];
  /** The date-group items to match (value filters). */
  dateGroups?: readonly AutoFilterDateGroupInput[];
  /** `true` to join the two custom conditions with AND, `false` to join them with OR. */
  customAnd?: boolean;
  /** One or two conditions for the custom kind; any other count fails with `StatusCode.InvalidArgument`. */
  conditions?: readonly AutoFilterConditionInput[];
  /** `true` for a top-N filter, `false` for a bottom-N one; omitted reads as `true`. */
  top?: boolean;
  /** `true` when the top / bottom rank is a percentage rather than a count. */
  percent?: boolean;
  /** The rank N of the top / bottom filter (items or percent), stored truncated toward zero as Excel does. Must be
   *  finite and truncate to at least 1, and to at most 500 items; anything else fails with
   *  `StatusCode.InvalidArgument`. The value the column stores now, set back unchanged, is kept as stored. */
  topValue?: number;
  /** The threshold Excel last stored for the top / bottom filter; omitted or `null` means none. Must be finite; NaN or
   *  infinity fails with `StatusCode.InvalidArgument`. Applying the filter stores the value the column compared
   *  against, as Excel does; a column over no numbers keeps the one it had, and so does every column of a filter read
   *  from a file that the setters would refuse. */
  filterValue?: number | null;
  /** The kind of dynamic filter (above average, a date period and so on). */
  dynamicType?: DynamicFilterType;
  /** The dynamic filter's stored lower bound; omitted or `null` means none. Must be finite; NaN or infinity fails with
   *  `StatusCode.InvalidArgument`. */
  dynamicValue?: number | null;
  /** The dynamic filter's stored upper bound; omitted or `null` means none. Must be finite; NaN or infinity fails with
   *  `StatusCode.InvalidArgument`. */
  dynamicMaxValue?: number | null;
  /** The ISO spelling of the dynamic filter's lower bound; omitted or `null` means none. */
  valueIso?: string | null;
  /** The ISO spelling of the dynamic filter's upper bound; omitted or `null` means none. */
  maxValueIso?: string | null;
  /** The differential format whose fill or font colour the color filter matches; omitted or `null` means none. */
  dxfIndex?: number | null;
  /** `true` when the color filter matches the cell fill, `false` when it matches the font colour. */
  cellColor?: boolean;
  /** The icon set the icon filter picks from, one of the built-in sets (`ThreeArrows` .. `FiveQuarters`); a later set
   *  throws an `InvalidArgument` error, because the core `iconFilter` cannot name one. */
  iconSet?: IconSetName;
  /** The 0-based icon within `iconSet` the icon filter matches; omitted or `null` means no icon. The value an
   *  existing record reads as 2147483647 keeps the stored index. */
  iconIndex?: number | null;
}

/** Input form of {@link AutoFilterSortCondition}; only `range` is required.
 *  Omitted fields read as false / zero / empty / `null`, and `sortBy` as `SortBy.Value`. */
export interface AutoFilterSortConditionInput {
  /** The cells the condition sorts by, a `CellRect` or an A1 range. */
  range: CellRect | string;
  /** `true` sorts in descending order; omitted is `false`. */
  descending?: boolean;
  /** What the condition sorts by; omitted is the value. */
  sortBy?: SortBy;
  /** The custom sort list, as comma-separated items; omitted, `null` or an empty string means none. */
  customList?: string | null;
  /** The index of the differential format whose colour the condition sorts by; omitted or `null` is none. */
  dxfIndex?: number | null;
  /** The icon set the condition's icon comes from, one of the built-in sets (`ThreeArrows` .. `FiveQuarters`); a
   *  later set throws an `InvalidArgument` error, because the core `sortCondition` cannot name one. Omitted is the
   *  first set. */
  iconSet?: IconSetName;
  /** The index of the icon the condition sorts by; omitted or `null` is none. The value an existing record reads as
   *  2147483647 keeps the stored index. */
  iconIndex?: number | null;
}

/** Input form of {@link AutoFilterSortState}; only `range` is required.
 *  Omitted fields read as false / empty, and `sortMethod` as `SortMethod.None`. */
export interface AutoFilterSortStateInput {
  /** The cells the sort applies to, a `CellRect` or an A1 range. */
  range: CellRect | string;
  /** `true` when the sort is by columns rather than by rows; omitted is `false`. */
  columnSort?: boolean;
  /** `true` when text comparison is case-sensitive; omitted is `false`. */
  caseSensitive?: boolean;
  /** How East Asian text is ordered; omitted is the default order. */
  sortMethod?: SortMethod;
  /** The sort conditions, in priority order; omitted is empty. */
  conditions?: readonly AutoFilterSortConditionInput[];
}

/** Argument of `setAutoFilter`; only `range` is required. The {@link AutoFilter} result is assignable to it. */
export interface AutoFilterInput {
  /** The filtered range, header row included, as a `CellRect` or an A1 range. */
  range: CellRect | string;
  /** The filter columns, in strictly ascending column-offset order; omitted is empty. */
  columns?: readonly AutoFilterColumnInput[];
  /** The AutoFilter's sort state; omitted or `null` is none. */
  sort?: AutoFilterSortStateInput | null;
}

/** Result of `Sheet.evaluateAutoFilter` / `Table.evaluateAutoFilter`. */
export interface AutoFilterEval {
  /** The sheet row of the first body row the result covers. */
  readonly firstRow: number;
  /** One entry per body row: `true` when body row `first_row + i` satisfies the criteria. */
  readonly match: readonly boolean[];
}

/** Result of `Sheet.validateValue`. */
export interface ValidationOutcome {
  /** `true` when the value passes the rule, or when no rule covers the cell. */
  readonly valid: boolean;
  /** The id of the rule that was applied; `null` when no rule covers the cell. */
  readonly ruleId: ValidationId | null;
  /** The applied rule's error style; `null` when no rule covers the cell. */
  readonly errorStyle: ValidationErrorStyle | null;
}
