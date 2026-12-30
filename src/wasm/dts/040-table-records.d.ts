/** A table column's totals-row function, in `ST_TotalsRowFunction` order. */
export const TableTotalsRowFunction: Readonly<{
  None: 0;
  Sum: 1;
  Min: 2;
  Max: 3;
  Average: 4;
  Count: 5;
  CountNumbers: 6;
  StdDev: 7;
  Var: 8;
  Custom: 9;
}>;
/** Union of the {@link TableTotalsRowFunction} ordinals. */
export type TableTotalsRowFunction = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9;

/** One column of `TableProperties.columns`. */
export interface TableColumn {
  /** The column's name, the text of its header cell. */
  readonly name: string;
  /** The function the column's totals-row cell applies; the none member when the column has no totals-row function. */
  readonly totalsRowFunction: TableTotalsRowFunction;
  /** The column's totals-row label text; `null` when the column has none. */
  readonly totalsRowLabel: string | null;
  /** The formula of the `custom` totals-row function, leading `=` included; `null` for any other function. */
  readonly totalsRowFormula: string | null;
  /** The column's calculated-column formula as it reads in the first data row, leading `=` included (`=[@Qty]*10`);
   *  `null` when the column has none. */
  readonly calculatedFormula: string | null;
}

/** Return type of `Table.getProperties()`. The style lives in `Table.getStyleOptions()`. */
export interface TableProperties {
  /** The table's one name: the name formulas and `Workbook.table` use, also written as the file's name attribute. */
  readonly name: string;
  /** The table's sheet and range, header and totals rows included. */
  readonly range: SheetRect;
  /** `true` when the table has a header row. */
  readonly headerRow: boolean;
  /** `true` when the table has a totals row. */
  readonly totalsRow: boolean;
  /** The table's columns, in sheet order. */
  readonly columns: readonly TableColumn[];
}

/** Argument of `Sheet.addTable`: a worksheet table over `range` on the receiving sheet. */
export interface TableInput {
  /** The cells the table covers, header row included, as a `CellRect` or an A1 range on the receiving sheet.
   *  `Sheet.addTable` adds a blank data row to a header-only range and to a two-row range with a header and a totals
   *  row. */
  range: CellRect | string;
  /** The new table's name; a name another table already uses (by name identity, see {@link Workbook}) fails with
   *  `StatusCode.AlreadyExists`. A name that is, or starts with, a reference in the profile locale's R1C1 letters (de `Z1S1`) fails with `StatusCode.InvalidArgument`. */
  name: string;
  /** One name per column of the range; each non-empty header cell must already hold its name (otherwise
   *  `StatusCode.InvalidArgument`) and an empty one receives it. An empty string as a name fails with
   *  `StatusCode.InvalidArgument`. When omitted the names come from the header cells, and
   *  an empty header cell takes the profile's column word and a number (`Column2`). */
  columns?: readonly string[];
  /** The built-in or custom table style to apply; omitted or `null` is the workbook's table-style default, else
   *  `TableStyleMedium2`; an empty string is invalid. A custom style that does not apply to tables, and a built-in
   *  slicer style (`SlicerStyleLight1`, ...), fail with `StatusCode.InvalidArgument`; when the default is used and
   *  does not apply to tables, the call fails with `StatusCode.PreconditionFailed`. */
  styleName?: string | null;
  /** `false` creates the table without a style element, which needs `styleName` omitted; default `true`. */
  styled?: boolean;
  /** Whether the first column is emphasized; omitted takes the creation default, which is off. */
  showFirstColumn?: boolean;
  /** Whether the last column is emphasized; omitted takes the creation default, which is off. */
  showLastColumn?: boolean;
  /** Whether odd rows are banded; omitted takes the creation default, which is on for a styled table. */
  showRowStripes?: boolean;
  /** Whether odd columns are banded; omitted takes the creation default, which is off. */
  showColumnStripes?: boolean;
  /** `true` when the table has a header row; default `true`. */
  headerRow?: boolean;
  /** `true` when the table has a totals row; default `false`. */
  totalsRow?: boolean;
}

/** Argument of `Table.update`. An omitted key leaves the field unchanged and no key accepts `null` (a
 * `TypeError`). The record `Table.getProperties()` returns is also accepted: its `name` is ignored and its `columns`
 * change nothing. Renaming goes through `Table.rename`, the style through `Table.updateStyleOptions`. */
export interface TablePatch {
  /** The table's new range, a `CellRect` or an A1 range on the table's sheet; it resizes the table, may change its
   *  width and moves a totals row to its last row (see `Table.update`). */
  range?: CellRect | SheetRect | string;
  /** Turns the header row on or off; it moves cells and the AutoFilter (see `Table.update`). */
  headerRow?: boolean;
  /** Turns the totals row on or off, growing or shrinking the table by one row. Turning it on writes the totals cells
   *  in the new row below, shifting the cells beneath down unless something straddles the table's columns, and fails
   *  with `PreconditionFailed` when no free row is left (see `Table.update`); turning it off fails
   *  with `PreconditionFailed` while a formula or name references the row. */
  totalsRow?: boolean;
  /** Per-column changes, applied after the range, header and totals rows: element i patches column i. The array may
   *  be shorter than the table's column count after `range` and an empty element `{}` changes nothing; a longer one
   *  fails with `StatusCode.IndexOutOfRange`. */
  columns?: readonly TableColumnPatch[];
}

/** One element of {@link TablePatch.columns}: a partial {@link TableColumn}. An omitted key keeps the setting and
 *  `null` clears it (`totalsRowFunction: null` is `TableTotalsRowFunction.None`); the `name` of a read record is
 *  ignored (rename with `Table.renameColumn`). The result is checked as a whole: the custom function needs a
 *  non-empty `totalsRowFormula`, any other function drops the formula, and an empty string for a label or formula
 *  is `StatusCode.InvalidArgument` (clear with `null`). The totals-row settings are stored while the totals row is
 *  off and written into its cell while it is shown.
 *
 *  `calculatedFormula` is the column's mark, a state rather than an action: a formula that differs from the mark
 *  (as entered in the first data row, `[@Qty]*10` binding to this table, after binding and normalizing) marks the
 *  column and fills every data cell, constants included, with it moved to its row; the same formula changes
 *  nothing and refills nothing; `null` removes the mark and leaves the cells; a table with no data row only takes
 *  the mark. */
export type TableColumnPatch = Patch<
  Omit<TableColumn, 'name'>,
  'totalsRowFunction' | 'totalsRowLabel' | 'totalsRowFormula' | 'calculatedFormula'
>;

/** Return type of `Table.getStyleOptions()`, which returns `null` when the table has no style element. */
export interface TableStyleOptions {
  /** The name of the applied table style; `null` for an element without a named style. It may name a custom style. */
  readonly styleName: string | null;
  /** Whether the first column is formatted specially. */
  readonly showFirstColumn: boolean;
  /** Whether the last column is formatted specially. */
  readonly showLastColumn: boolean;
  /** Whether odd and even rows are banded. */
  readonly showRowStripes: boolean;
  /** Whether odd and even columns are banded. */
  readonly showColumnStripes: boolean;
}

/** Argument of `Table.updateStyleOptions`. `styleName: null` removes the style name (the only key that accepts
 *  `null`) and `''` is `StatusCode.InvalidArgument`, as is a custom style that does not apply to tables or a
 *  built-in slicer style; a new `styleName` keeps the four toggles. */
export type TableStyleOptionsPatch = Patch<TableStyleOptions, 'styleName'>;

/** A region of a custom table style, in `ST_TableStyleType` order. The PivotTable
 *  regions apply only to styles a PivotTable uses. */
export const TableStyleElementType: Readonly<{
  WholeTable: 0;
  HeaderRow: 1;
  TotalRow: 2;
  FirstColumn: 3;
  LastColumn: 4;
  FirstRowStripe: 5;
  SecondRowStripe: 6;
  FirstColumnStripe: 7;
  SecondColumnStripe: 8;
  FirstHeaderCell: 9;
  LastHeaderCell: 10;
  FirstTotalCell: 11;
  LastTotalCell: 12;
  FirstSubtotalColumn: 13;
  SecondSubtotalColumn: 14;
  ThirdSubtotalColumn: 15;
  FirstSubtotalRow: 16;
  SecondSubtotalRow: 17;
  ThirdSubtotalRow: 18;
  BlankRow: 19;
  FirstColumnSubheading: 20;
  SecondColumnSubheading: 21;
  ThirdColumnSubheading: 22;
  FirstRowSubheading: 23;
  SecondRowSubheading: 24;
  ThirdRowSubheading: 25;
  PageFieldLabels: 26;
  PageFieldValues: 27;
}>;
/** Union of the {@link TableStyleElementType} ordinals. */
export type TableStyleElementType =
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
  | 27;

/** One element of a custom table style, as `getTableStyle` returns it. */
export interface TableStyleElement {
  /** The table region this element formats (a table style element type). */
  readonly type: TableStyleElementType;
  /** The stripe band size in rows or columns, at least 1; 1 for a region that is not a stripe. */
  readonly size: number;
  /** Index of the differential format applied to the region; `null` for a region listed without formatting. */
  readonly dxfIndex: number | null;
}

/** One element of a custom table style, as `setTableStyle` takes it. The {@link TableStyleElement} a read
 *  returns passes as is. */
export interface TableStyleElementInput {
  /** The table region this element formats (a table style element type). */
  type: TableStyleElementType;
  /** The stripe band size in rows or columns; an omitted value is 1. */
  size?: number;
  /** Index of the differential format applied to the region; omitted or `null` lists the region without formatting. */
  dxfIndex?: number | null;
}

/** A custom table / PivotTable style, as `getTableStyle` returns it. `pivot` / `table` say which objects may
 *  use it. */
export interface TableStyle {
  /** The style name. */
  readonly name: string;
  /** Whether PivotTables may use the style; a PivotTable given a style that excludes them is refused at entry. */
  readonly pivot: boolean;
  /** Whether tables may use the style; a table given a style that excludes them is refused at entry. */
  readonly table: boolean;
  /** The formatted regions of the style. */
  readonly elements: readonly TableStyleElement[];
}

/** A custom table / PivotTable style, as `setTableStyle` takes it. The {@link TableStyle} a read returns
 *  passes as is. */
export interface TableStyleInput {
  /** The style name. */
  name: string;
  /** Whether PivotTables may use the style; omitted is `true`. A PivotTable given a style that excludes them is
   *  refused at entry. */
  pivot?: boolean;
  /** Whether tables may use the style; omitted is `true`. A table given a style that excludes them is refused at
   *  entry. */
  table?: boolean;
  /** The formatted regions of the style; omitted is none. */
  elements?: readonly TableStyleElementInput[];
}

/** Return type of `Workbook.getTableStyleDefaults()`; a name is `null` when unset. */
export interface TableStyleDefaults {
  /** The style a new table takes when none is given; `null` when unset (Excel then uses TableStyleMedium2). */
  readonly tableStyleName: string | null;
  /** The style a new PivotTable takes; `null` when unset (Excel then uses PivotStyleLight16). */
  readonly pivotStyleName: string | null;
}

/** Argument of `Workbook.updateTableStyleDefaults`. `null` unsets a name; `''` is `StatusCode.InvalidArgument`, as
 *  is a custom style that does not apply to the kind (tables for `tableStyleName`, PivotTables for `pivotStyleName`)
 *  or a built-in slicer style. */
export type TableStyleDefaultsPatch = Patch<TableStyleDefaults, 'tableStyleName' | 'pivotStyleName'>;
