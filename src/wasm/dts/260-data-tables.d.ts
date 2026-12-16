/** An input cell of a {@link DataTable}. `deleted` is set once a row or column delete removed the cell. */
export interface DataTableInputCell {
  /** The input cell's 0-based row. */
  readonly row: number;
  /** The input cell's 0-based column. */
  readonly col: number;
  /** `true` when a row or column delete removed the input cell; ignored on input. */
  readonly deleted: boolean;
}

/** A What-If data table (`TABLE()`); every coordinate is 0-based and the range inclusive. A one-variable table
 *  has one input (`rowOriented` says which) and the other is `null`; a two-variable table has both. A deleted input
 *  makes the table evaluate to `#REF!`. */
export interface DataTable {
  /** The result range of the table, 0-based and inclusive. */
  readonly range: CellRect;
  /** `true` for a two-variable table, which has both a row and a column input cell. */
  readonly twoDimensional: boolean;
  /** For a one-variable table, `true` when its input is the row input cell and `false` when it is the column input
   *  cell. */
  readonly rowOriented: boolean;
  /** The cell that receives the values of the row above the range; `null` when the table has none. */
  readonly rowInput: DataTableInputCell | null;
  /** The cell that receives the values of the column left of the range; `null` when the table has none. */
  readonly columnInput: DataTableInputCell | null;
}

/** Argument of `addDataTable`: the result range plus the input cells (`{ row, col }`). Give `rowInput`
 *  or `columnInput` for a one-variable table, both for a two-variable one; an input cell string names a single cell.
 *  The {@link DataTable} a read returns passes as is; the `deleted` flag of its input cells is ignored. */
export interface DataTableInput {
  /** The result range of the table, a `CellRect` or an A1 range. */
  range: CellRect | string;
  /** The cell that receives the values of the row above the range, an object with row and col or an A1 cell; omitted or
   *  `null` for none. */
  rowInput?: CellAddress | string | null;
  /** The cell that receives the values of the column left of the range, an object with row and col or an A1 cell;
   *  omitted or `null` for none. */
  columnInput?: CellAddress | string | null;
}
