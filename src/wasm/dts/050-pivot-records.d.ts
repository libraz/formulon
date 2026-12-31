/** PivotTable layout cell kind. */
export const PivotCellKind: Readonly<{
  Header: 0;
  RowLabel: 1;
  ColumnLabel: 2;
  Data: 3;
  RowSubtotal: 4;
  ColumnSubtotal: 5;
  GrandTotal: 6;
  Blank: 7;
}>;
/** Union of the {@link PivotCellKind} ordinals. */
export type PivotCellKind = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** Expand / collapse button state of a PivotTable label cell. */
export const PivotCellExpansion: Readonly<{
  Expanded: 0;
  Collapsed: 1;
}>;
/** Union of the {@link PivotCellExpansion} ordinals. */
export type PivotCellExpansion = 0 | 1;

/** One concrete cell in a projected PivotTable layout. */
export interface PivotCell {
  /** The absolute 0-based sheet row of the cell. */
  readonly row: number;
  /** The absolute 0-based sheet column of the cell. */
  readonly col: number;
  /** The cell's value; a date item label reads as its serial number, and `numberFormat` tells it is a date. */
  readonly value: NativeValue;
  /** What the cell is in the layout: a header, a row or column label, a data value, a subtotal, a grand total or a
   *  blank. */
  readonly kind: PivotCellKind;
  /** The nesting depth of a header cell; 0 for data cells. */
  readonly depth: number;
  /** The name of the source field the cell belongs to; `null` when the cell has no source field. */
  readonly fieldName: string | null;
  /** The number format code of the cell, as `getNumberFormat` reads it: the data field's for a value cell, the item
   *  field's for a label cell; `null` when it has none. */
  readonly numberFormat: string | null;
  /** The cell's expand / collapse button: `Collapsed` for a row or column item label whose inner-field items are
   *  hidden by `showDetail`, `Expanded` when they are shown; `null` when the cell has no button (an innermost-field
   *  label, a subtotal, a grand total, a header or a data cell). */
  readonly expansion: PivotCellExpansion | null;
}

/** Return type of `Pivot.getLayout()`. */
export interface PivotLayout {
  /** The rectangle the layout covers in absolute sheet coordinates; `null` when it spans no cell. */
  readonly range: CellRect | null;
  /** The projected cells, sparse and in row-major order. */
  readonly cells: readonly PivotCell[];
}

/** PivotTable axis enumeration. */
export const PivotAxis: Readonly<{
  Row: 0;
  Column: 1;
  Value: 2;
  Page: 3;
}>;
/** Union of the {@link PivotAxis} ordinals. */
export type PivotAxis = 0 | 1 | 2 | 3;

/** Aggregation function for a value-axis field. */
export const PivotAggregation: Readonly<{
  Sum: 0;
  Count: 1;
  Average: 2;
  Max: 3;
  Min: 4;
  Product: 5;
  CountNumbers: 6;
  StdDev: 7;
  StdDevP: 8;
  Var: 9;
  VarP: 10;
}>;
/** Union of the {@link PivotAggregation} ordinals. */
export type PivotAggregation = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10;

/** Show-values-as derivation applied to a data-field aggregate. */
export const PivotShowValuesAs: Readonly<{
  Normal: 0;
  PercentOfRow: 1;
  PercentOfColumn: 2;
  PercentOfTotal: 3;
  RunningTotalInRow: 4;
  RunningTotalInColumn: 5;
  Index: 6;
  DifferenceFrom: 7;
  PercentDifferenceFrom: 8;
  PercentOfParentRow: 9;
  PercentOfParentColumn: 10;
  PercentOfParent: 11;
  PercentOf: 12;
  PercentOfRunningTotal: 13;
  RankAscending: 14;
  RankDescending: 15;
}>;
/** Union of the {@link PivotShowValuesAs} ordinals. */
export type PivotShowValuesAs = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15;

/** The two special values `PivotDataFieldInput.showAsBaseItem` takes besides an item index: `Previous` is
 *  "(previous)" and `Next` is "(next)". They mirror the magic values of Excel's OOXML `<dataField>` element. */
export const PivotShowAsBase: Readonly<{
  Previous: 1048828;
  Next: 1048829;
}>;
/** Union of the {@link PivotShowAsBase} ordinals. */
export type PivotShowAsBase = 1048828 | 1048829;
/** The Σ Values level in the lists `Pivot.getRowFieldOrder` / `Pivot.getColumnFieldOrder`
 *  report and `Pivot.setRowFieldOrder` / `Pivot.setColumnFieldOrder` take. */
export const PIVOT_VALUES_FIELD = -2;

/** The type of a pivot label, value or date filter (`Pivot.addFilter`). */
export const PivotFilterKind: Readonly<{
  ValueTopCount: 0;
  ValueGreaterThan: 1;
  ValueBetween: 2;
  LabelContains: 3;
  LabelBeginsWith: 4;
  DateBetween: 5;
  ValueEqual: 6;
  ValueNotEqual: 7;
  ValueGreaterThanOrEqual: 8;
  ValueLessThan: 9;
  ValueLessThanOrEqual: 10;
  ValueNotBetween: 11;
  LabelEqual: 12;
  LabelNotEqual: 13;
  LabelNotBeginsWith: 14;
  LabelEndsWith: 15;
  LabelNotEndsWith: 16;
  LabelNotContains: 17;
  LabelGreaterThan: 18;
  LabelGreaterThanOrEqual: 19;
  LabelLessThan: 20;
  LabelLessThanOrEqual: 21;
  LabelBetween: 22;
  LabelNotBetween: 23;
  ValueBottomCount: 24;
  ValueTopPercent: 25;
  ValueBottomPercent: 26;
  ValueTopSum: 27;
  ValueBottomSum: 28;
  DateEqual: 29;
  DateNotEqual: 30;
  DateOlderThan: 31;
  DateOlderThanOrEqual: 32;
  DateNewerThan: 33;
  DateNewerThanOrEqual: 34;
  DateNotBetween: 35;
  Tomorrow: 36;
  Today: 37;
  Yesterday: 38;
  NextWeek: 39;
  ThisWeek: 40;
  LastWeek: 41;
  NextMonth: 42;
  ThisMonth: 43;
  LastMonth: 44;
  NextQuarter: 45;
  ThisQuarter: 46;
  LastQuarter: 47;
  NextYear: 48;
  ThisYear: 49;
  LastYear: 50;
  YearToDate: 51;
  Q1: 52;
  Q2: 53;
  Q3: 54;
  Q4: 55;
  M1: 56;
  M2: 57;
  M3: 58;
  M4: 59;
  M5: 60;
  M6: 61;
  M7: 62;
  M8: 63;
  M9: 64;
  M10: 65;
  M11: 66;
  M12: 67;
}>;
/** Union of the {@link PivotFilterKind} ordinals. */
export type PivotFilterKind =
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
  | 34
  | 35
  | 36
  | 37
  | 38
  | 39
  | 40
  | 41
  | 42
  | 43
  | 44
  | 45
  | 46
  | 47
  | 48
  | 49
  | 50
  | 51
  | 52
  | 53
  | 54
  | 55
  | 56
  | 57
  | 58
  | 59
  | 60
  | 61
  | 62
  | 63
  | 64
  | 65
  | 66
  | 67;

/** Calendar periods of a date group, as the bits of the `periods` mask of
 *  `Pivot.setFieldDateGroup`. */
export const PivotDatePeriod: Readonly<{
  Seconds: 1;
  Minutes: 2;
  Hours: 4;
  Days: 8;
  Months: 16;
  Quarters: 32;
  Years: 64;
}>;
/** Union of the {@link PivotDatePeriod} ordinals. */
export type PivotDatePeriod = 1 | 2 | 4 | 8 | 16 | 32 | 64;
/** A bitwise OR of {@link PivotDatePeriod} values. */
export type PivotDatePeriodMask = number;

/** Calendar a date group's years follow. */
export const PivotCalendar: Readonly<{
  Gregorian: 0;
  Japanese: 1;
}>;
/** Union of the {@link PivotCalendar} ordinals. */
export type PivotCalendar = 0 | 1;

/** Sibling item order of a pivot field. */
export const PivotSortOrder: Readonly<{
  Manual: 0;
  Ascending: 1;
  Descending: 2;
}>;
/** Union of the {@link PivotSortOrder} ordinals. */
export type PivotSortOrder = 0 | 1 | 2;

/** Pivot report layout form. */
export const PivotReportLayout: Readonly<{
  Compact: 0;
  Tabular: 1;
  Outline: 2;
}>;
/** Union of the {@link PivotReportLayout} ordinals. */
export type PivotReportLayout = 0 | 1 | 2;

/** Worksheet source metadata for a pivot cache (`PivotCache.setWorksheetSource`). Omitted keys leave the
 *  attribute off; an empty object writes a source with no attributes. Pass `null` to
 *  `setWorksheetSource` to remove the source. The {@link PivotWorksheetSource} a read returns passes as is. */
export interface PivotWorksheetSourceInput {
  /** The source range, a rectangle or an A1 range; omitted leaves the attribute off. An unqualified A1 range takes its
   *  sheet from `sheet`. */
  range?: SheetRect | string | null;
  /** The sheet ({@link SheetRef}) that qualifies an unqualified A1 `range`; it may name a sheet the workbook does not
   *  have. A qualified string or a `SheetRect` whose sheet disagrees with it fails with `StatusCode.InvalidArgument`.
   *  Omitted leaves the attribute off. */
  sheet?: SheetRef;
  /** The defined name or table the source reads; omitted leaves the attribute off. An empty string fails with
   *  `StatusCode.InvalidArgument`. */
  name?: string | null;
}

/** Return type of `PivotCache.getWorksheetSource()`, which returns `null` when the cache has no worksheet
 *  source. */
export interface PivotWorksheetSource {
  /** The source's sheet and reference folded into one rectangle, a sheet the reference names winning over the
   *  source's; `null` when the source has no A1 reference or names a sheet the workbook does not have. For a name
   *  source it is `null`; `PivotCache.getWorksheetSourceRange()` gives the resolved range. */
  readonly range: SheetRect | null;
  /** The defined name or table the source reads; `null` when absent. */
  readonly name: string | null;
}

/** Plain-data spec for `Pivot.addDataField` / `Pivot.setDataField`. */
export interface PivotDataFieldInput {
  /** The display name of the data field, the key GETPIVOTDATA looks it up by. `""` is an empty caption, as Excel stores
   *  it. A given name that is another data field's, an empty or blank one included, or a
   *  field's name fails with `StatusCode.AlreadyExists`, and one longer than 255 UTF-16 code units with
   *  `StatusCode.InvalidArgument`; the name the data field already holds is taken back as it is. When
   *  omitted the engine names it from the workbook profile's pivot wording, such as `Sum of Sales` (en-US) or
   *  `合計 / Sales` (ja-JP), numbered 2, 3, ... while the name repeats another data field's or a field's display name;
   *  that needs `fieldIndex` to be in range. */
  name?: string;
  /** The index of the source pivot field the data field aggregates; it must be in range. */
  fieldIndex: PivotFieldRef;
  /** The aggregation function applied to the source field; omitted is `PivotAggregation.Sum`. */
  aggregation?: PivotAggregation;
  /** The number format code of the data field's values; `null` and `""` both mean none, since Excel stores no empty
   *  format code. */
  numberFormat?: string | null;
  /** How the value is derived from the data: as is, or as a difference, percentage, running total or rank against a
   *  base. */
  showAs?: PivotShowValuesAs;
  /** The index of the base pivot field a relative show-as mode compares against; `null` when unset. It must be in
   *  range. */
  showAsBaseField?: PivotFieldRef | null;
  /** The base item of a relative show-as mode: an item index or a `PivotShowAsBase` member; omitted or `null` when
   *  unset. */
  showAsBaseItem?: number | null;
}

/** Return type of `Pivot.getStyleOptions()`, which returns `null` when the definition has no style element.
 *  `styleName` is `null` for a style element without a named style. */
export interface PivotStyleOptions {
  /** The name of the table style; `null` when the style element carries no name. */
  readonly styleName: string | null;
  /** Whether the style formats the row headers. */
  readonly showRowHeaders: boolean;
  /** Whether the style formats the column headers. */
  readonly showColumnHeaders: boolean;
  /** Whether the style bands the rows. */
  readonly showRowStripes: boolean;
  /** Whether the style bands the columns. */
  readonly showColumnStripes: boolean;
  /** Whether the style formats the last column. */
  readonly showLastColumn: boolean;
}

/** Argument of `Pivot.updateStyleOptions`. `styleName: null` writes the style element without a style name and
 *  `''` is `StatusCode.InvalidArgument`, as is a custom style that does not apply to PivotTables or a built-in
 *  slicer style; the flags have no cleared form. An empty patch changes nothing. */
export type PivotStyleOptionsPatch = Patch<PivotStyleOptions, 'styleName'>;

/** Return type of `Pivot.getGrandTotals()`: whether the row and the column grand total bands show. */
export interface PivotGrandTotals {
  /** Whether the grand total band for the rows shows. */
  readonly rows: boolean;
  /** Whether the grand total band for the columns shows. */
  readonly columns: boolean;
}

/** Argument of `Pivot.updateGrandTotals`. */
export type PivotGrandTotalsPatch = Patch<PivotGrandTotals>;

/** The PivotTable Options of one pivot (`Pivot.getOptions` /
 *  `Pivot.updateOptions`). A string is `null` when
 *  the option is unset. `updateOptions` takes any subset of the members:
 *  an omitted member keeps its current value, and `null` unsets a string. `""` unsets `errorCaption`,
 *  `missingCaption`, `altText`, `altTextSummary` and `grandTotalCaption` as well, since Excel and the file hold no
 *  empty form of them; the locale's grand total word shows again after `grandTotalCaption`
 *  is unset. */
export interface PivotOptions {
  /** Whether error cells show `errorCaption`; the caption is kept while this is off. */
  readonly showError: boolean;
  /** The text error cells show while `showError` is on; `null` when unset. */
  readonly errorCaption: string | null;
  /** Whether empty value cells show `missingCaption`. */
  readonly showMissing: boolean;
  /** The text empty value cells show while `showMissing` is on; a caption of exactly `-` is written as the number 0.
   *  `null` when unset. */
  readonly missingCaption: string | null;
  /** Whether field captions and filter drop-downs show. */
  readonly showHeaders: boolean;
  /** Whether the expand / collapse buttons show. */
  readonly showDrill: boolean;
  /** Whether contextual tooltips show. */
  readonly showDataTips: boolean;
  /** Whether the classic layout with drop zones drawn on the grid is used. */
  readonly gridDropZones: boolean;
  /** Whether items without data show on rows; the layout follows each field's own show-all setting. */
  readonly showEmptyRow: boolean;
  /** Whether items without data show on columns; the layout follows each field's own show-all setting. */
  readonly showEmptyColumn: boolean;
  /** Whether the field drop-down buttons show. */
  readonly showDataDropDown: boolean;
  /** Whether the expand / collapse buttons are printed. */
  readonly printDrill: boolean;
  /** Whether field captions repeat as print titles on each printed page. */
  readonly fieldPrintTitles: boolean;
  /** Whether row labels repeat on each printed page. */
  readonly itemPrintTitles: boolean;
  /** Whether item labels are merged and centered. */
  readonly mergeItem: boolean;
  /** The indent per level of compact-form labels, 0 to 126 (the dialog shows this plus one). */
  readonly indent: number;
  /** Whether report filter fields fill across before they go down. */
  readonly pageOverThenDown: boolean;
  /** The number of report filter fields per column or row before wrapping, 0 to 255; 0 does not wrap. */
  readonly pageWrap: number;
  /** Whether a field may carry more than one filter type. */
  readonly multipleFieldFilters: boolean;
  /** Whether cell formatting is kept when the report updates. */
  readonly preserveFormatting: boolean;
  /** Whether custom lists take part in sorting. */
  readonly customListSort: boolean;
  /** The alternative-text title of the PivotTable; `null` when unset. */
  readonly altText: string | null;
  /** The alternative-text description of the PivotTable; `null` when unset. */
  readonly altTextSummary: string | null;
  /** The grand total label shown in place of the locale's word; `null` when unset. */
  readonly grandTotalCaption: string | null;
  /** Whether column widths autofit when the report updates. */
  readonly autoFormatting: boolean;
  /** Whether Show Details is allowed. */
  readonly enableDrill: boolean;
}

/** Argument of `Pivot.updateOptions`. */
export type PivotOptionsPatch = Patch<
  PivotOptions,
  'altText' | 'altTextSummary' | 'errorCaption' | 'grandTotalCaption' | 'missingCaption'
>;

/** The options of one pivot cache (`PivotCache.getOptions` /
 *  `PivotCache.updateOptions`). */
export interface PivotCacheOptions {
  /** Whether the source records are saved with the file; off, the records part is left out and the reports keep their
   *  sheet cells. */
  readonly saveData: boolean;
  /** The number of items kept per field after they leave the source, 0 to 1048576; `null` is automatic. */
  readonly missingItemsLimit: number | null;
  /** Whether the data refreshes when the file opens. */
  readonly refreshOnLoad: boolean;
}

/** Argument of `PivotCache.updateOptions`. */
export type PivotCacheOptionsPatch = Patch<PivotCacheOptions, 'missingItemsLimit'>;

/** One element of `PivotCache.listCalculatedItems()`. */
export interface PivotCalculatedItem {
  /** The index of the cache field the item belongs to. */
  readonly fieldIndex: number;
  /** The item's name. */
  readonly name: string;
  /** The formula text, leading `=` included, spelled as the sheet formula getter spells formulas. */
  readonly formula: string;
  /** Whether the entry was read from a file and applies its formula only where the item meets items of other fields. */
  readonly scoped: boolean;
}

/** One element of `Pivot.listFields()`. A pivot has one field per cache field: field `i` mirrors the cache field
 *  at index `i`, from the pivot's creation on; the field's index is its position in the list. */
export interface PivotField {
  /** The name of the bound cache field. */
  readonly sourceName: string;
  /** The report name of the field; `null` when the field has no report name. */
  readonly customName: string | null;
  /** The axis the field sits on; `null` when it sits on no axis. */
  readonly axis: PivotAxis | null;
  /** Whether subtotals show on the group's own heading row, as in Excel (true), or at the bottom (false). */
  readonly subtotalTop: boolean;
  /** The number format code of the field, as `getNumberFormat` reads it; `null` for none or an unregistered id. */
  readonly numberFormat: string | null;
  /** The index of the bound pivot-cache field, `null` when the cache does not cover this field. Pivot field i binds to
   *  cache field i. */
  readonly cacheFieldIndex: number | null;
  /** How the field's items are ordered. */
  readonly sortOrder: PivotSortOrder;
  /** The data field the items sort by; `null` without one. The items then sort by label, except on a loaded field
   *  sorted by the values of one item of a field on the other axis, which `sortOrder` gives the direction of; patching
   *  `sortOrder` or `sortByField` replaces that sort. A data field with an empty caption is named by its source
   *  field; the value follows a rename of the data field. */
  readonly sortByField: string | null;
  /** For a group field, the index of the field it groups; `null` otherwise. */
  readonly groupBaseIndex: number | null;
  /** Whether the automatic subtotal shows; false whenever `subtotalFunctions` is non-empty, since custom functions
   *  replace it. */
  readonly defaultSubtotal: boolean;
  /** Whether a blank row follows each item block of the field. */
  readonly insertBlankRow: boolean;
  /** Whether the field's item labels repeat on every row of its block. */
  readonly fillDownLabels: boolean;
  /** Whether the field lists items without data. */
  readonly showAll: boolean;
  /** Whether every item and the default marker of the field are expanded; true for a field without items. Writing
   *  applies to all of them. */
  readonly showDetail: boolean;
  /** The custom subtotal functions, in ascending aggregation order; a field without custom subtotals lists none. */
  readonly subtotalFunctions: readonly PivotAggregation[];
}

/** Argument of `Pivot.updateField`. `numberFormat` is a number format code, read as `addNumberFormat`
 *  reads it; a code a file holds with a character Excel narrows on entry but keeps on open reads back as stored,
 *  and is narrowed when passed back. `customName` and `numberFormat` clear with `null`
 *  or `""`, since Excel reverts an empty name to the source name and drops an empty format code; the
 *  `customName` the field already holds is taken back as it is;
 *  `sortByField: null` sorts by label; the flags and `sortOrder` have no cleared form.
 *  `PivotSortOrder.Manual` with a `sortByField` fails with `StatusCode.InvalidArgument`. An empty patch
 *  changes nothing. */
export type PivotFieldPatch = Patch<
  Pick<
    PivotField,
    | 'customName'
    | 'numberFormat'
    | 'defaultSubtotal'
    | 'insertBlankRow'
    | 'fillDownLabels'
    | 'showAll'
    | 'subtotalTop'
    | 'sortOrder'
    | 'sortByField'
    | 'showDetail'
  >,
  'customName' | 'numberFormat' | 'sortByField'
>;

/** Element of `Pivot.getFieldItem(...)` and `Pivot.listFieldItems(...)`. */
export interface PivotItem {
  /** The item's label: the one it was added with, else its shared item's value; `null` for the blank item or an item
   *  bound to nothing. A loaded item reads the same. */
  readonly name: string | null;
  /** The index into the bound cache field's shared items, `null` for an item bound by label only. */
  readonly cacheIndex: number | null;
  /** Whether the item is shown. */
  readonly visible: boolean;
  /** The caption shown instead of the item's value; `null` when it has none, `""` for an item renamed to an empty
   *  label. */
  readonly caption: string | null;
  /** Whether the item is expanded; false for a collapsed item. */
  readonly showDetail: boolean;
}

/** Argument of `Pivot.updateFieldItem`. `caption: null` clears the caption, and `caption: ""` renames the item to an
 *  empty label, as Excel stores it; the caption the item already holds is left as it is. `visible` and `showDetail` have
 *  no cleared form. */
export type PivotItemPatch = Patch<Pick<PivotItem, 'visible' | 'showDetail' | 'caption'>, 'caption'>;

/** Argument of `Sheet.addPivot`: a new pivot named `name`, drawing from cache `cacheId` (a {@link PivotCacheRef}), with
 *  its top-left cell at `anchor` (a {@link CellAddress} or an A1 cell, `'C3'`). The pivot takes the workbook's
 *  PivotTable style default (`getTableStyleDefaults().pivotStyleName`), else `PivotStyleLight16`. The pivot starts with
 *  one field per cache field and none on an axis. Place them with `Pivot.setFieldAxis` (or `setRowFieldOrder` /
 *  `setColumnFieldOrder`) and add values with `addDataField`. */
export interface PivotInput {
  /** The new pivot's name. */
  name: string;
  /** The id of the pivot cache the pivot draws from. */
  cacheId: PivotCacheRef;
  /** The top-left cell of the report, a cell address or its A1 text such as `C3`. */
  anchor: CellAddress | string;
}

/** Return type of `Pivot.getProperties()`: the pivot's definition, composed of what the separate getters read.
 *  `styleOptions` is `null` when the definition has no style element. */
export interface PivotProperties {
  /** The pivot's name. */
  readonly name: string;
  /** The id of the pivot cache the pivot draws from. */
  readonly cacheId: number;
  /** The report layout form: compact, outline or tabular. */
  readonly reportLayout: PivotReportLayout;
  /** Whether the row and column grand total bands show. */
  readonly grandTotals: PivotGrandTotals;
  /** The table style of the pivot; `null` when the definition has no style element. */
  readonly styleOptions: PivotStyleOptions | null;
}

/** One element of `PivotCache.listFields()`; its position is the cache field's index. The `contains*` flags are
 *  effective values: a flag the file omits reads as its schema default, and a field with none of its own reads as the
 *  flags derived from its values. Adding or clearing records discards the flags read from the file on every field, and
 *  writing a record cell or changing shared items discards them on that field; a field with a calculated item keeps
 *  them. */
export interface PivotCacheField {
  /** The name of the field. */
  readonly name: string;
  /** A calculated field's formula, leading `=` included; `null` for a source field. */
  readonly formula: string | null;
  /** Whether the field holds a number. */
  readonly containsNumber: boolean;
  /** Whether every number the field holds is an integer. */
  readonly containsInteger: boolean;
  /** Whether the field holds text, a boolean or an error. */
  readonly containsString: boolean;
  /** Whether the field holds a blank. */
  readonly containsBlank: boolean;
  /** Whether the field holds a date. */
  readonly containsDate: boolean;
  /** Whether the field mixes two or more of text, numbers and dates. */
  readonly containsMixedTypes: boolean;
  /** Whether the field holds text or a blank. */
  readonly containsSemiMixedTypes: boolean;
  /** Whether the field holds text or a number, something that is not a date. */
  readonly containsNonDate: boolean;
}

/** A cache value, as `PivotCache.listFieldSharedItems(...)` (its position is the shared item's index) and
 *  `PivotCache.getRecordValue` return it. */
export interface PivotCacheValue {
  /** The cache value; a blank is `null` and a date reads as its serial number, which `isDate` tells apart. */
  readonly value: NativeValue;
  /** Whether the value is a date. */
  readonly isDate: boolean;
}

/** One element of `Pivot.listDataFields()`. Same shape as `PivotDataFieldInput` with every member present. */
export interface PivotDataField {
  /** The display name of the data field, the key GETPIVOTDATA looks it up by. */
  readonly name: string;
  /** The index of the pivot field the data field aggregates. */
  readonly fieldIndex: number;
  /** The aggregation function applied to the source field. */
  readonly aggregation: PivotAggregation;
  /** The number format code of the data field's values, as `getNumberFormat` reads it; `null` for none. */
  readonly numberFormat: string | null;
  /** How the value is derived from the data: as is, or as a difference, percentage, running total or rank against a
   *  base. */
  readonly showAs: PivotShowValuesAs;
  /** The index of the base pivot field a relative show-as mode compares against; `null` when unset. */
  readonly showAsBaseField: number | null;
  /** The base item of a relative show-as mode: an index into the base field's items, or the previous or next marker;
   *  `null` when unset. */
  readonly showAsBaseItem: number | null;
}

/** Argument of `Pivot.setFieldDateGroup`. */
export interface PivotDateGroupInput {
  /** The date periods to group by, an OR of `PivotDatePeriod` bits. */
  periods: PivotDatePeriodMask;
  /** The calendar the periods follow; Gregorian when omitted. */
  calendar?: PivotCalendar | null;
  /** The length in days of each group when grouping by days alone, 1 to 32767; 1 when omitted. */
  intervalDays?: number | null;
  /** The first bound of the grouping, a {@link DateInput}; the field's first value when not given. */
  start?: DateInput | null;
  /** The last bound of the grouping, a {@link DateInput}; the field's last value when not given. */
  end?: DateInput | null;
  /** `true` makes the first bound follow the field's data whatever `start` holds; `false` requires `start`. */
  autoStart?: boolean | null;
  /** `true` makes the last bound follow the field's data whatever `end` holds; `false` requires `end`. */
  autoEnd?: boolean | null;
}

/** A date grouping as `Pivot.getFieldDateGroup` returns it: the members of {@link PivotDateGroupInput} with the
 *  stored bounds as {@link CivilTime}s (the serial's calendar fields, time of day included). A bound holds its
 *  stored value even when `autoStart` / `autoEnd` is `true` (it then follows the field's data). The record can be
 *  passed to `Pivot.setFieldDateGroup` as it is. */
export interface PivotDateGroup {
  /** The `PivotDatePeriod` bits the field is grouped by. */
  readonly periods: PivotDatePeriodMask;
  /** The calendar the periods follow. */
  readonly calendar: PivotCalendar;
  /** The length in days of each group when grouping by days alone; 1 otherwise. */
  readonly intervalDays: number;
  /** The first bound as stored. */
  readonly start: CivilTime;
  /** The last bound as stored. */
  readonly end: CivilTime;
  /** Whether the first bound follows the field's smallest value. */
  readonly autoStart: boolean;
  /** Whether the last bound follows the field's largest value. */
  readonly autoEnd: boolean;
}

/** Argument of `Pivot.setFieldNumericGroup`. */
export interface PivotNumericGroupInput {
  /** The width of each group. */
  interval: number;
  /** The first bound; the field's smallest value when not given. */
  start?: number | null;
  /** The last bound; the field's largest value when not given. */
  end?: number | null;
  /** `true` makes the first bound follow the field's data whatever `start` holds; `false` requires `start`. */
  autoStart?: boolean | null;
  /** `true` makes the last bound follow the field's data whatever `end` holds; `false` requires `end`. */
  autoEnd?: boolean | null;
}

/** A numeric grouping as `Pivot.getFieldNumericGroup` returns it. A bound holds its stored value even when
 *  `autoStart` / `autoEnd` is `true` (it then follows the field's data). The record can be passed to
 *  `Pivot.setFieldNumericGroup` as it is. */
export interface PivotNumericGroup {
  /** The width of each group. */
  readonly interval: number;
  /** The first bound as stored. */
  readonly start: number;
  /** The last bound as stored. */
  readonly end: number;
  /** Whether the first bound follows the field's smallest value. */
  readonly autoStart: boolean;
  /** Whether the last bound follows the field's largest value. */
  readonly autoEnd: boolean;
}

/** Plain-data spec for `Pivot.addFilter`. */
export interface PivotFilterInput {
  /** The index of the pivot field the filter applies to; the filter takes that field's axis. */
  fieldIndex: PivotFieldRef;
  /** The kind of the filter: a value, label, date or relative-period filter, and its comparison. */
  kind: PivotFilterKind;
  /** The index of the data field a value filter scores; label and date filters ignore it. 0 when omitted. */
  dataFieldIndex?: number;
  /** The operand: a number for a value filter (a count, a percent, a sum or a measure threshold) or a date filter (an
   *  integer count for the top and bottom count kinds), a string for a label filter; a mismatch is
   *  `StatusCode.InvalidArgument`. Omitted or `null` for a kind with no operand. For a range kind this is the lower
   *  bound. */
  value?: number | string | null;
  /** The upper bound of a range kind (`ValueBetween`, `ValueNotBetween`, `LabelBetween`, `LabelNotBetween`,
   *  `DateBetween`, `DateNotBetween`), a string for the label ranges; no other kind may set it. Omitted or `null` means
   *  no upper bound. */
  valueHigh?: number | string | null;
}

/** One element of `Pivot.listFilters()`: the stored filter. Semantics match `PivotFilterInput`.
 *
 *  The filter list is saved as the definition's `<filters>` block. Every entry of a loaded block whose kind
 *  the engine enumerates appears here, and `Pivot.clearFilters` /
 *  `Pivot.removeFilter` remove it. Only entries the model cannot express (an unknown kind, a member-property or
 *  OLAP measure filter, criteria that do not decode) are not listed; they filter nothing and are saved verbatim in
 *  their original position.
 *
 *  A value filter on a field that is not on the row or column axis is listed and saved but filters nothing. */
export interface PivotFilter {
  /** The index of the filtered pivot field. */
  readonly fieldIndex: number;
  /** The kind of the filter: a value, label, date or relative-period filter, and its comparison. */
  readonly kind: PivotFilterKind;
  /** The index of the data field a value filter scores; label and date filters ignore it. */
  readonly dataFieldIndex: number;
  /** The operand, a number or a string; `null` when the filter has no operand. For a range kind this is the lower
   *  bound. */
  readonly value: number | string | null;
  /** The upper bound of a range kind; `null` when the filter has no upper bound. */
  readonly valueHigh: number | string | null;
}
