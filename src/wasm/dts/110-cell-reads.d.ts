/** One populated cell, as `Sheet.listCells` and `Sheet.getCellsInRange` return it: its coordinates, its
 *  formula as `Sheet.getFormula` reads it (`null` for a constant), its value as native data and that value's kind. */
export interface RangeCell {
  /** The 0-based row. */
  readonly row: number;
  /** The 0-based column. */
  readonly col: number;
  /** The formula text as the sheet formula getter spells it; `null` for a constant. A reference to a workbook-scope
   *  name that a same-name sheet-local name hides from the formula's sheet reads as `[0]!Name`; entering that text
   *  binds the workbook-scope name again. */
  readonly formula: string | null;
  /** The computed value as native data. */
  readonly value: NativeValue;
  /** The `ValueKind` of `value`. */
  readonly kind: ValueKind;
}

/** One cell and its own non-default cell XF, as `SheetOoxml.listCellXfIndices` returns it. */
export interface XfCell {
  /** The 0-based row. */
  readonly row: number;
  /** The 0-based column. */
  readonly col: number;
  /** The cell's own cell-XF index into `Workbook.ooxml.listCellXfs()`; never 0. */
  readonly xfIndex: number;
}

/** Paging options of `Sheet.getCellsInRange` and `Sheet.getInvalidCells`. */
export interface PageOptions {
  /** The `nextCursor` of the previous page; omitted or `null` starts at the first page. */
  cursor?: number | null;
  /** The page size; omitted, `null` or 0 is the engine maximum. */
  limit?: number | null;
}

/** Return type of `Sheet.getCellsInRange(...)`. */
export interface CellsInRange {
  /** The populated cells of this page. */
  readonly cells: readonly RangeCell[];
  /** The resume position for the next page; `null` when the range is exhausted. */
  readonly nextCursor: number | null;
}

/** Outcome of a display-text rendering.
 *  `Overflow`: the value cannot be shown in the format and the text is
 *  `########`. `InvalidFormat`: the code is malformed and the text is the
 *  General rendering. */
export const DisplayStatus: Readonly<{
  Ok: 0;
  Overflow: 1;
  InvalidFormat: 2;
}>;
/** Union of the {@link DisplayStatus} ordinals. */
export type DisplayStatus = 0 | 1 | 2;

/** Return type of `Sheet.getDisplayText` / `formatValue`. */
export interface DisplayText {
  /** The text Excel displays for the value. */
  readonly text: string;
  /** The rendering outcome, a `DisplayStatus` value: ok, overflow or invalid format. */
  readonly displayStatus: DisplayStatus;
}
