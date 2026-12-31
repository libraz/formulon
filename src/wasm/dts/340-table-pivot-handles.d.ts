/** One worksheet table. Get it from `Sheet.table(ref)`, `Sheet.listTables()`, `Sheet.addTable` or
 *  `Workbook.table(name)`; the workbook keeps one handle per table, so every lookup of the same table returns the
 *  same object. The handle follows its table when tables are added or removed, rows or columns are edited, or
 *  the table is renamed. Once the table is removed (directly, or with its sheet), every member but `workbook`
 *  fails with `StatusCode.NotFound`. Remove a table with `Sheet.removeTable`. */
export interface Table {
  /** The workbook this table belongs to. */
  readonly workbook: Workbook;
  /** The sheet the table lives on. */
  readonly sheet: Sheet;
  /** The table's current index on its sheet (its position in `Sheet.listTables()`). */
  readonly index: number;
  /** The table's one name: the name formulas and `Workbook.table` use, also written as the file's name attribute. */
  readonly name: string;
  /** Reads the table's name, range, header / totals flags and columns. */
  getProperties(): TableProperties;
  /** Partially updates the table's range and header / totals rows; omitted fields keep their current values. A
   *  supplied `range` must overlap the table and start where the table starts once the header and totals toggles
   *  apply, or the update fails with `StatusCode.InvalidArgument`; it may change the table's width, as Excel's Resize
   *  Table does. Columns added on the right are named from their header cells' displayed text (a repeated name
   *  takes `<name>2` on), a blank header cell or a table without a header row taking the next default name; the name
   *  is written into the header cell as text. Content already on the totals row under an added column becomes its
   *  totals setting (a number or a boolean its label, as text), unless the patch gives the column one. Columns dropped
   *  from either side leave their cells, formulas and totals cells as plain cells, the calculated-column mark going
   *  with the column, and every structured reference naming a dropped column becomes `#REF!`. A range that adds
   *  columns on the left fails with `StatusCode.InvalidArgument`, one that adds a column over spill output with
   *  `StatusCode.PreconditionFailed`. So does a range that overlaps another table, a PivotTable, a data table, a
   *  multi-cell array formula or a merged range.
   *  A range that leaves no data row between the header and totals rows fails with `StatusCode.InvalidArgument`; one
   *  that drops data rows while the table's AutoFilter has criteria hiding a data row fails with
   *  `StatusCode.PreconditionFailed` (a patch that turns the header row off drops the filter first and is not refused).
   *  A new range on a table whose creation shifted cells down to make room for its data row also fails with
   *  `StatusCode.PreconditionFailed` while the table still records that shift.
   *  With a totals row, a range ending on another row moves the totals row to its last row: a shrink moves the dropped
   *  data rows below it and a grow moves the rows it takes in up into the data, references to the moved cells
   *  following them. Such a resize fails with `StatusCode.PreconditionFailed` while the cells it moves hold a merged
   *  range, a PivotTable, another table or part of a multi-cell array formula or data table (a column dropped on the
   *  left moves with the kept ones unless a column also drops on the right, so on a grow the moved cells include its
   *  cells below the old totals row), and a shrink also when the rows it drops do not fit below the old totals row.
   *
   *  A cell write beside the table can also grow it (see `Sheet.setValue` and `Sheet.setValues`). Only a table with a
   *  header row grows; one with a totals row grows only by columns. It does not grow when a cell the grown range newly
   *  covers outside the write holds a value, a formula or spill output, when the write also meets another table's added
   *  column or row, when the grown range would overlap a merged range, table, PivotTable, array formula or data table,
   *  or on a protected sheet. Blank writes never grow a table and clearing never shrinks one. A host that snapshots a
   *  write for undo reads the table's range too (`getProperties()`) and restores it with `update({ range })`.
   *
   *  Header row off: the header cells are deleted, the range shrinks by its top row, the AutoFilter is dropped with its
   *  criteria, the rows they hid are shown again, and the column names are kept; while it is off `[#Headers]` references evaluate to `#REF!`. Off on a table without data
   *  rows fails with `StatusCode.PreconditionFailed`. Header row on: when the row above the data is empty in the
   *  table's columns the names are written there and the range grows up by one row; when it is occupied (or is the
   *  first sheet row) the table's columns move down one row from the first data row, as `insertCells` with
   *  `CellShift.Down` does, and the names are written into the freed row.
   *
   *  With `range` and a toggle in one patch the toggle applies first (header, then totals) and `range` is checked
   *  against the toggled shape; a `range` whose first row is not that shape's first row fails with
   *  `StatusCode.InvalidArgument`. Any refusal leaves the whole patch unapplied.
   *
   *  Totals row on: the table grows by one row. A table that has never shown its totals row, or lost it to a row
   *  delete, gets fresh defaults (the first column's label in the profile language; the last column a sum when every
   *  data cell is a non-date number, else a count; a one-column table gets the function only); otherwise each
   *  column's saved settings are restored. When
   *  nothing straddles the table's columns below it (a merge, another table, a PivotTable, a multi-cell array
   *  formula or a data table), a row is inserted under the table over its columns, as `insertCells` with
   *  `CellShift.Down` does, and the cells beneath move down. When something straddles, nothing moves: the row
   *  directly under the table is used if it is free (no value, formula, spill output, merge or table part;
   *  formatting alone counts as free), else the update fails with `StatusCode.PreconditionFailed`. It also fails
   *  when the table ends on the last grid row.
   *
   *  Totals row off: fails with `StatusCode.PreconditionFailed`, changing nothing, while a cell formula or a
   *  defined name references the totals row (its cells, or the table's `[#Totals]` / `[#All]`). Otherwise the table
   *  shrinks by one row; the old totals row is deleted with the cells beneath moving up, or, when something
   *  straddles the table's columns below, only emptied in place. The columns' saved settings are kept for the next
   *  time the row is turned on.
   *
   *  `patch.columns` applies after those, so a column's totals settings take effect on the totals row the update
   *  leaves. Every element is checked against the table's final shape before anything changes: more elements than
   *  columns after `range` fails with `StatusCode.IndexOutOfRange`, and a `calculatedFormula` on a column `range` adds
   *  with `StatusCode.InvalidArgument`; an empty label, formula or `calculatedFormula`, the custom
   *  function without a formula, or a `calculatedFormula` that is an array or dynamic-array formula or whose
   *  references would leave the grid in the last data row fails with `StatusCode.InvalidArgument`, and a formula that
   *  does not parse with its parser status; one naming a column its table lacks, a column `range` adds included, fails
   *  with `StatusCode.ParserInvalidStructRef`. A column's own formula as read is kept unchecked. A resize first gives
   *  each unmarked column the calculated-column mark its cells imply, and fills the blank cells of a marked one in the
   *  added rows.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  An empty patch performs no calculation. */
  update(patch: TablePatch): void;
  /** Renames the table. A name another table already uses (by name identity, see {@link Workbook}) fails with
   *  `StatusCode.AlreadyExists`, an empty or malformed one with `StatusCode.InvalidArgument`. A new name that is, or starts with, a reference in the profile locale's R1C1 letters (de `Z1S1`) is refused likewise; renaming to the table's own name stays allowed, so a case-only rename works. Structured
   *  references to the old name are rewritten in cell, defined-name, conditional-format, validation and chart
   *  formulas; a bare table name used as a reference is not rewritten. */
  rename(name: string): void;
  /** Reads the table's style name and toggles; `null` when the table has no style element. */
  getStyleOptions(): TableStyleOptions | null;
  /** Updates the table's style name and toggles with the keys `patch` names. A `styleName` that is a custom style
   *  that does not apply to tables, or a built-in slicer style, fails with `StatusCode.InvalidArgument`. */
  updateStyleOptions(patch: TableStyleOptionsPatch): void;
  /** Renames column `column` (0-based), as typing over its header cell does, and returns this column's final name.
   *  An empty `name` takes the Excel profile's `Column<N>` (`列<N>`) with the lowest unused N, a name another column
   *  already has (by name identity, see {@link Workbook}) renames the column further right of the two, this one or
   *  the other, to its own name plus the lowest unused N >= 2 (when the other one is renamed, this column keeps
   *  `name`), and anything else is kept verbatim. Every structured reference to a renamed column through this table
   *  follows: cell, totals-row and defined-name formulas and chart series. Writing a value to a header cell
   *  (`setText`, `setNumber`, ...) renames the same way.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  renameColumn(column: number, name: string): string;
  /** Inserts data rows into the table, as ListRows.Add does. The cells of the table's columns from the first new
   *  row downwards move down, the cells of other columns stay, and the table grows by the span. Every calculated
   *  column's formula is written into the new rows with its relative references moved along; other columns stay
   *  blank. Structured references and the table's AutoFilter follow the new extent.
   *
   *  Called with neither argument it appends one row, above the totals row when the table has one. With `first`
   *  alone it inserts one row at `first`.
   *
   *  A `first` past the data-row count (or negative) fails with `StatusCode.IndexOutOfRange`; a `last` below
   *  `first` fails with `StatusCode.InvalidArgument`. It fails with `StatusCode.PreconditionFailed`, changing
   *  nothing, when a PivotTable lies in the shift path, a multi-cell array formula or data table is cut by the band,
   *  or a value, formula, note, fill, border, merge or the table itself would be pushed past the last sheet row.
   *  @param first The 0-based data-row position of the first new row; the data-row count appends. Defaults to the
   *    data-row count.
   *  @param last The 0-based data-row position of the last new row, not below `first`; the span is inclusive.
   *    Defaults to `first`. May be given only together with `first`.
   *  @throws RangeError when `first` or `last` is fractional or above 4294967295.
   *  @throws FormulonError with `StatusCode.IndexOutOfRange` when `first` is negative or past the data-row count, and
   *    with `StatusCode.InvalidArgument` when `last` is negative, above 2147483647 or below `first`.
   *  @throws TypeError when `last` is given without `first`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  insertRows(first?: number, last?: number): void;
  /** Inserts columns into the table, as ListColumns.Add does. The cells of the table's rows (header through
   *  totals row) from the first new column rightwards move right, the cells of other rows stay, and the table grows
   *  by the span. Each new column is named from its left neighbour (`Q2` gives `Q3`; a name without trailing digits,
   *  or no left neighbour, takes the profile's `Column<N>` / `列<N>` with the lowest free N) and the name is written
   *  to the header cell when the table has a header row; the data and totals cells stay blank.
   *
   *  Called with neither argument it appends one column after the last. With `first` alone it inserts one column at
   *  `first`. Failures as {@link Table.insertRows}, with the last sheet column as the bound.
   *  @param first The 0-based table-column position of the first new column; the column count appends. Defaults to
   *    the column count.
   *  @param last The 0-based table-column position of the last new column, not below `first`; the span is inclusive.
   *    Defaults to `first`. May be given only together with `first`.
   *  @throws RangeError as {@link Table.insertRows}.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  insertColumns(first?: number, last?: number): void;
  /** Reads the table's AutoFilter; `null` when it has none. */
  getAutoFilter(): AutoFilter | null;
  /** Replaces the table's AutoFilter, or with `null` removes it (a table without one is left as it is). Row
   *  visibility is unchanged. A color-filter or sort-condition `dxfIndex` that is not below `listDxfs().length`
   *  fails with `StatusCode.IndexOutOfRange`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setAutoFilter(filter: AutoFilterInput | null): void;
  /** Hides every body row the table's criteria exclude and shows the rest.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  applyAutoFilter(): void;
  /** Drops every column criterion and shows all body rows; the AutoFilter itself stays (remove it with
   *  `setAutoFilter(null)`). Does nothing on a filter without criteria.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearAutoFilterCriteria(): void;
  /** Evaluates the table's AutoFilter without changing the sheet. */
  evaluateAutoFilter(): AutoFilterEval;
}

/** One PivotTable. Get it from `Sheet.pivot(ref)`, `listPivots()` or `addPivot`; the sheet keeps one handle per
 *  pivot, so every lookup of the same pivot returns the same object. The handle follows its pivot when pivots are
 *  added or removed, rows or columns are edited, or the pivot is renamed, and survives an edit that fails. Once
 *  the pivot is removed (directly, by a row or column delete over it, or with its sheet), every member but `sheet`
 *  fails with `StatusCode.NotFound`. Remove a pivot with `Sheet.removePivot`.
 *  The definition read-backs work for pivots created in-session and loaded from a package alike.
 *
 *  Every edit writes the report into the sheet cells, replacing their values and formats. The report's range is
 *  occupied when it covers, outside the report's own cells, a non-empty cell (a `=""` formula included), a spill
 *  range cell, any cell of a merge, a legacy array block, a data table's result cells, a table or another pivot's
 *  report; a cell holding only a format is not an occupant. As in Excel, an edit, a `refresh()` or `project()`
 *  whose range is occupied or runs past the sheet edge is not refused: the change is applied, the old report's
 *  cells are cleared and the anchor holds `#SPILL!`, keeping its format. The report is then blocked
 *  (`getSpill()`), and the occupant is left as it is. The next recalc after the range comes free renders it (in
 *  manual calculation, the next explicit recalc); a format-only change such as an unmerge does not start one.
 *  GETPIVOTDATA over a blocked report returns `#REF!`. Of two reports that need the same free cells, the one
 *  created first renders. */
export interface Pivot {
  /** The sheet this pivot is anchored on. */
  readonly sheet: Sheet;
  /** The pivot's current index on its sheet, its position in the sheet's pivot list. */
  readonly index: number;
  /** The pivot's current name. */
  readonly name: string;
  /** Reads the pivot's definition: name, cache id, report layout, grand totals and style options. */
  getProperties(): PivotProperties;
  /** Renames the pivot table. `StatusCode.InvalidArgument` for an empty name; `StatusCode.AlreadyExists` for a name
   *  another pivot table on the sheet has under the name identity rule.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  rename(name: string): void;
  /** The handle of the cache the pivot draws from, the same object `Workbook.pivotCache(cacheId)` returns. */
  cache(): PivotCache;
  /** Returns the pivot's layout, computed from its cache records; the sheet cells are not written (`project()`
   *  writes them). A blocked report returns the layout it would draw. */
  getLayout(): PivotLayout;
  /** Moves the pivot so its top-left cell is `cell` (a {@link CellAddress} or an A1 cell, `'C3'`), the same
   *  meaning as `PivotInput.anchor`. As Excel's cut and paste of a report does, the move overwrites the
   *  destination (the report's current rectangle moved by the same offset): values, formulas, merges, spill range
   *  cells and legacy array blocks or data tables lying wholly inside are cleared, and a table meeting it is
   *  deleted. Fails with `StatusCode.PreconditionFailed`, changing nothing, when the destination runs past the sheet
   *  edge, covers another pivot, or meets a legacy array block or a data table's result range that crosses its
   *  edge.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setAnchor(cell: CellAddress | string): void;
  /** Reads the row / column grand total flags `updateGrandTotals` writes. */
  getGrandTotals(): PivotGrandTotals;
  /** Toggles the row / column grand total bands; an omitted key keeps its band.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  An empty patch performs no calculation. */
  updateGrandTotals(patch: PivotGrandTotalsPatch): void;
  /** Reads the pivot's style name and toggles; `null` when the definition has no style element. */
  getStyleOptions(): PivotStyleOptions | null;
  /** Updates the pivot's style and toggles with the keys `patch` names, making the style element present; a
   *  pivot without one starts from no style name and every flag off. A new pivot starts with the workbook's
   *  PivotTable style default (else `PivotStyleLight16`) and row / column headers and last column on. A
   *  `styleName` that is a custom style that does not apply to PivotTables, or a built-in slicer style, fails with
   *  `StatusCode.InvalidArgument`. */
  updateStyleOptions(patch: PivotStyleOptionsPatch): void;
  /** Reads the pivot's compact / tabular / outline report layout. */
  getReportLayout(): PivotReportLayout;
  /** Sets the pivot's compact / tabular / outline report layout.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setReportLayout(layout: PivotReportLayout): void;
  /** Reads the PivotTable Options `updateOptions` writes. */
  getOptions(): PivotOptions;
  /** Updates the PivotTable Options; members the patch omits keep their current value. Wrong-typed members
   *  fail without changing the pivot.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  An empty patch performs no calculation. */
  updateOptions(patch: PivotOptionsPatch): void;
  /** Reads whether a cache change left the pivot's sheet cells stale; see `project`. Metadata only: records come
   *  from `addField` / `addRecord` / `setRecordValue`; neither `project()` nor a cell edit re-reads the range. A
   *  blocked report is not pending; whether it is drawn is `getSpill()`'s answer. */
  isProjectionPending(): boolean;
  /** Writes the pivot's report, computed from its cache records, into its sheet cells now and clears the pending
   *  flag. It does not re-read the cache's source range. A report whose range is occupied or runs past the sheet
   *  edge is blocked instead (see {@link Pivot}).
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  project(): void;
  /** Reads the report's range, the record `Sheet.getSpill` returns at its anchor. A drawn report reads
   *  `blocked: false` with the range it was last drawn over, also while a cache change has left it pending; a
   *  blocked report reads `blocked: true` with the range it needs, clipped to the grid, and its `cause`. A drawn
   *  report read from a file and not laid out since reads the location it was read with; `null` for a report
   *  neither drawn nor read from a file. A blocked report loaded from a file reports the range the file recorded,
   *  the anchor alone when it records none, until a recalc lays it out again; one whose cache has no records keeps
   *  it, and one whose cache changed since it was blocked reports the last range it needed. Pending cells are
   *  calculated first, which renders a report whose range came free. */
  getSpill(): Spill | null;
  /** Writes the records behind data cell (`row`, `col`) onto a new sheet, inserted before the pivot's sheet, and
   *  activates it. Returns the new sheet's handle; the pivot's sheet and the ones after it move up one place.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  showDetails(row: number, col: number): Sheet;
  /** `showDetails` at the A1 address `a1`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  showDetails(a1: string): Sheet;
  /** Lists the pivot's fields; a field's position is its `fieldIndex`. */
  listFields(): readonly PivotField[];
  /** Reads pivot field `fieldIndex`; an index past the last field fails with `StatusCode.IndexOutOfRange`. */
  getField(fieldIndex: PivotFieldRef): PivotField;
  /** Updates pivot field `fieldIndex` with the keys `patch` names. A `customName` may be the field's own source name,
   *  not another field's source or custom name or a data field's name; the name the field already holds is taken back
   *  as it is. The whole patch is checked first and applied atomically: when any key is rejected, nothing changes. An
   *  empty patch changes nothing. A `numberFormat` `Workbook.ooxml.addNumberFormat` refuses fails as it does there:
   *  `StatusCode.InvalidArgument` for a new code Excel does not accept, `StatusCode.PreconditionFailed` at a full
   *  table.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  An empty patch performs no calculation. */
  updateField(fieldIndex: PivotFieldRef, patch: PivotFieldPatch): void;
  /** Moves every field off its axis, emptying the row, column and page field orders, and drops the pivot's data
   *  fields, filters and formats; the fields themselves stay, one per cache field. A field sorted by a data field goes
   *  back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearFields(): void;
  /** Sets the axis of pivot field `fieldIndex`. Moving onto the row or column
   *  axis appends the field to that axis's order; moving off removes it. A
   *  value filter on the field moves with it between the row and column axes;
   *  moving the field onto the page axis removes its value filters. Moving it to
   *  another axis puts a field sorted by the values of one of its items back to
   *  manual order.
   *  `null` takes the field off every axis, as unchecking it in a field list
   *  does: its data fields are removed (later data-field indices shift
   *  down), as are label and date filters naming it and value filters scoring
   *  a removed data field; a field sorted by a removed data field, or by the
   *  values of one item of this field, goes back to manual order. Its item
   *  visibility is kept, as are its other value filters, which apply again once
   *  it is back on the row or column axis.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setFieldAxis(fieldIndex: PivotFieldRef, axis: PivotAxis | null): void;
  /** Lists the field's items (what `addFieldItem` appends to); an item's position is its `itemIndex`. */
  listFieldItems(fieldIndex: PivotFieldRef): readonly PivotItem[];
  /** Reads item `itemIndex` of the field. */
  getFieldItem(fieldIndex: PivotFieldRef, itemIndex: number): PivotItem;
  /** Updates item `itemIndex` of pivot field `fieldIndex` with the keys `patch` names. The whole patch is
   *  checked first and applied atomically: when any key is rejected, nothing changes.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  An empty patch performs no calculation. */
  updateFieldItem(fieldIndex: PivotFieldRef, itemIndex: number, patch: PivotItemPatch): void;
  /** Appends a manual-filter item to pivot field `fieldIndex` and returns its item index. The item is addressed
   *  one of two ways:
   *  - by label (a string): it binds to the first shared item of the cache field that renders as `item`
   *    (unbound when none does), and the filter engine matches source records by comparing their rendered label
   *    against it. An empty label cannot express the blank item, which has no label of its own.
   *  - by `{ cacheIndex }`: its position in the bound cache field's shared items, the index space of OOXML
   *    `<item x="N">`. The label is resolved from that shared item, which makes this the form that can express
   *    the blank item. `cacheIndex` is not validated: the cache field may be filled in after the pivot
   *    definition, and an index that resolves to nothing yields an item with an empty label that filters
   *    nothing and is left out of a save.
   *
   *  A field placed on the row, column or page axis already lists one item per shared item, in display order.
   *  Adding an item for a shared item the field already lists fails with `StatusCode.AlreadyExists` and changes
   *  nothing; a label that binds no shared item still appends. To set a custom item order, call
   *  {@link Pivot.clearFieldItems} and add the items in that order.
   *
   *  `options.visible` defaults to `true`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addFieldItem(
    fieldIndex: PivotFieldRef,
    item: string | { cacheIndex: number },
    options?: { visible?: boolean | null },
  ): number;
  /** Drops every manual-filter item from pivot field `fieldIndex`.
   *
   *  What addresses an item by its position goes too: the field's page selection, the base item of a data field
   *  shown against it, and the formats on its items.
   *
   *  A field sorted by the values of one of these items goes back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearFieldItems(fieldIndex: PivotFieldRef): void;
  /** Replaces the custom subtotal functions of pivot field `fieldIndex` with `aggregations`; an empty list clears
   *  them. A repeated function fails with `StatusCode.InvalidArgument`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setFieldSubtotalFunctions(fieldIndex: PivotFieldRef, aggregations: readonly PivotAggregation[]): void;
  /** Groups the date field `fieldIndex` (a source field, or one of its group
   *  fields) by the `PivotDatePeriod` bits of `group.periods`, as Excel's Group
   *  command does, replacing any grouping it has. Each period becomes a
   *  group field appended to the pivot cache, finest first, named and
   *  labelled in the workbook's locale; this pivot shows them in the
   *  field's place, coarsest outermost, and another pivot showing the field
   *  shows them before it. Every pivot on the cache is redrawn at once.
   *  `PivotCalendar.Japanese` groups the years by era year (`calendar` defaults to Gregorian). `intervalDays`
   *  (default `1`) above 1 groups by runs of days and needs `periods === PivotDatePeriod.Days`. `start` / `end`
   *  are a {@link DateInput}; omitted, they take the field's first value and its
   *  last (the midnight after it for a date without a time). The record `getFieldDateGroup` returned is
   *  accepted as it is; an `autoStart` / `autoEnd` of `true` makes that bound follow the data whatever `start` /
   *  `end` hold; an `autoStart` / `autoEnd` of `false` with its bound omitted is a `TypeError`. An empty or unknown
   *  mask, an `intervalDays` of 0, above 32767, or above 1 with a period other than days, an invalid bound, a start
   *  after the end, or runs of `intervalDays` that with the before and after items outnumber what a field holds is
   *  `StatusCode.InvalidArgument`; a field that is calculated or holds a blank, a value that is not a
   *  date, or no value is `StatusCode.PreconditionFailed`, as is a grouped field whose group fields are not the last
   *  fields. A refusal changes nothing. The field must hold only dates (values from date-formatted cells, or record
   *  values given as a {@link DateInput}): a plain number is a value that is not a date even when it is a valid serial.
   *  Excel's object model silently groups such a field by 1 numerically instead, which is `setFieldNumericGroup` with
   *  an `interval` of 1. A report on the cache that cannot be placed (occupied range, sheet edge) is blocked with
   *  `#SPILL!` at its anchor and the call succeeds.
   *
   *  A `group` of `null` removes the date grouping of pivot field `fieldIndex` (a source field, or one of its
   *  group fields) from every pivot on its cache; the field returns to the axis position its group fields held.
   *  Its group fields, which must be the last fields of the cache, are removed from the cache. A field that is not
   *  grouped is left as it is. `StatusCode.PreconditionFailed` when the group fields are not the last fields of the
   *  cache.
   *
   *  The slicers over a group field this call removes go with it, except those held in an `.xlsb` book's binary parts.
   *
   *  A field sorted by the values of one item of the grouped field, when this call replaces its items or takes it off
   *  its axis, or of a group field this call removes, goes back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setFieldDateGroup(fieldIndex: PivotFieldRef, group: PivotDateGroupInput | null): void;
  /** Reads the date grouping over pivot field `fieldIndex` (a source field, or one of its group fields); `null`
   *  when the field is not date-grouped. */
  getFieldDateGroup(fieldIndex: PivotFieldRef): PivotDateGroup | null;
  /** Groups the number field `fieldIndex` (a source field, or the group field of a two-field group a file holds)
   *  into ranges of `group.interval`, replacing any grouping it has. The group items are `<start`, one range per
   *  `interval` from `start` up to the first edge at or past `end`, then `>`. With whole-number settings a range
   *  reads `a-(a+interval-1)`, otherwise `a-(a+interval)`; each number has 15 significant digits, takes exponent
   *  form past 20 characters and uses the workbook locale's decimal separator. An omitted `start` / `end` follows
   *  the field's smallest and largest value. The record `getFieldNumericGroup` returned is accepted as it is;
   *  an `autoStart` / `autoEnd` of `true` makes that bound follow the data whatever `start` / `end` hold;
   *  an `autoStart` / `autoEnd` of `false` with its bound omitted is a `TypeError`. A non-positive interval, a
   *  non-finite interval or bound, a start after the end, or more group items than a field holds (Excel's limit of
   *  1,048,576 unique items) is `StatusCode.InvalidArgument`; a field that is calculated or holds a blank, a value
   *  that is not a number, or no value is `StatusCode.PreconditionFailed`, as is a field whose separate group fields
   *  (a date grouping, or a two-field numeric group a file holds) are not the last fields. A refusal changes
   *  nothing. A report on the cache that cannot be placed (occupied range, sheet edge) is blocked with `#SPILL!` at
   *  its anchor and the call succeeds.
   *
   *  A `group` of `null` removes the numeric grouping of the field from every pivot on its cache; a field that is not
   *  grouped is left as it is.
   *
   *  The slicers over a group field this call removes go with it, except those held in an `.xlsb` book's binary parts.
   *
   *  A field sorted by the values of one item of the grouped field, when this call replaces its items or takes it off
   *  its axis, or of a group field this call removes, goes back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setFieldNumericGroup(fieldIndex: PivotFieldRef, group: PivotNumericGroupInput | null): void;
  /** Reads the numeric grouping over pivot field `fieldIndex` (a source field, or the group field of a two-field
   *  group a file holds); `null` when the field is not numerically grouped. */
  getFieldNumericGroup(fieldIndex: PivotFieldRef): PivotNumericGroup | null;
  /** Reads the row-axis field order (the list `setRowFieldOrder` takes). */
  getRowFieldOrder(): readonly number[];
  /** Replaces the row-axis field order with `fields` (each a {@link PivotFieldRef} or {@link PIVOT_VALUES_FIELD},
   *  appearing once). The list is the axis's whole membership: listed fields move onto the row axis and fields
   *  left out come off it. Pass an empty array to clear.
   *
   *  A value filter moves with its field between the row and column axes. A field left out keeps its data fields and
   *  filters, its value filters filtering nothing until it is back on the row or column axis. A field sorted by the
   *  values of one item of a field that this call moves onto or takes off the axis goes back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setRowFieldOrder(fields: readonly PivotFieldRef[]): void;
  /** Reads the column-axis field order. */
  getColumnFieldOrder(): readonly number[];
  /** Replaces the column-axis field order. Same contract as rows.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setColumnFieldOrder(fields: readonly PivotFieldRef[]): void;
  /** Reads the page-axis field order. */
  getPageFieldOrder(): readonly number[];
  /** Replaces the page-axis field order. Same contract as rows, except that {@link PIVOT_VALUES_FIELD} fails with
   *  `StatusCode.InvalidArgument`: the Values level is never a page field.
   *
   *  The value filters of a field this call newly puts on the page axis are removed, and a field sorted by the
   *  values of one of its items goes back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setPageFieldOrder(fields: readonly PivotFieldRef[]): void;
  /** Lists the pivot's data fields; a data field's position is its `dataFieldIndex`. */
  listDataFields(): readonly PivotDataField[];
  /** Reads data field `dataFieldIndex`; an index past the last data field fails with
   *  `StatusCode.IndexOutOfRange`. */
  getDataField(dataFieldIndex: number): PivotDataField;
  /** Appends a new data-field entry. An omitted or `null` `spec.name` is derived from the Excel profile, `""` is an
   *  empty caption; see {@link PivotDataFieldInput}. A given name that another data field or a field already holds
   *  fails with `StatusCode.AlreadyExists` and changes nothing, and one longer than 255 UTF-16 code units with
   *  `StatusCode.InvalidArgument`. A `spec.numberFormat` `Workbook.ooxml.addNumberFormat`
   *  refuses fails as it does there: `StatusCode.InvalidArgument` for a new code Excel does not accept,
   *  `StatusCode.PreconditionFailed` at a full table.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addDataField(spec: PivotDataFieldInput): number;
  /** Replaces the data-field entry at `dataFieldIndex` in place. An omitted or `null` `spec.name` is derived as in
   *  `addDataField`, and a given one is checked as there; the entry may keep the name it already holds. A
   *  `spec.numberFormat` `Workbook.ooxml.addNumberFormat` refuses fails as it does there:
   *  `StatusCode.InvalidArgument` for a new code Excel does not accept, `StatusCode.PreconditionFailed` at a full
   *  table. A field sorted by this entry stays sorted by it. If the entry has no caption and an earlier entry has the
   *  same source field, no name reaches it and the field goes back to manual order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setDataField(dataFieldIndex: number, spec: PivotDataFieldInput): void;
  /** Reads the name a new data field would get for `fieldIndex` and `aggregation`, without adding one.
   *  `excludeDataField` leaves that data field out of the numbering (as `setDataField` does); omit it
   *  for a new data field. A default name can pass 255 UTF-16 code units, which a given `spec.name` may not. */
  getDataFieldDefaultName(fieldIndex: PivotFieldRef, aggregation: PivotAggregation, excludeDataField?: number): string;
  /** Drops every data-field entry from the pivot.
   *
   *  The value filters scoring a removed data field are removed too, and a field sorted by one goes back to manual
   *  order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearDataFields(): void;
  /** Lists the pivot's filters; a filter's position is its `filterIndex`. */
  listFilters(): readonly PivotFilter[];
  /** Reads filter `filterIndex`; an index past the last filter fails with `StatusCode.IndexOutOfRange`. */
  getFilter(filterIndex: number): PivotFilter;
  /** Appends a filter, saved with the pivot; see {@link PivotFilter}.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addFilter(spec: PivotFilterInput): number;
  /** Removes the filter at `filterIndex`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeFilter(filterIndex: number): void;
  /** Drops every listed filter from the pivot.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearFilters(): void;
}

/** One pivot cache, named by its `cacheId`. Get it from `Workbook.pivotCache(cacheId)`, `listPivotCaches()`,
 *  `addPivotCache` or `Pivot.cache()`; the workbook keeps one handle per cache id, so every lookup returns the
 *  same object. Once the cache is removed, every member but `workbook` and
 *  `cacheId` fails with `StatusCode.NotFound`; a cache added again with the same id is addressed again. Remove a
 *  cache with `Workbook.removePivotCache`. */
export interface PivotCache {
  /** The workbook this cache belongs to. */
  readonly workbook: Workbook;
  /** The cache's id, the one a pivot input takes as its cache id. */
  readonly cacheId: number;
  /** Reads the cache's worksheet source range / defined-name metadata; `null` when the cache has no worksheet
   *  source. */
  getWorksheetSource(): PivotWorksheetSource | null;
  /** The sheet and rectangle the cache's worksheet source resolves to now: the current range of its table
   *  (header row through the last data row, without the totals row) or defined name, or its range as written;
   *  the one `refresh()` reads. `null` when the source does not resolve: no source, a source of another kind
   *  or in another workbook, a table or name that is missing or does not name one rectangle on one sheet, or a
   *  missing sheet. A deleted table or name leaves the source as that name, so this reads `null` while
   *  `getWorksheetSource().name` still reports it. */
  getWorksheetSourceRange(): SheetRect | null;
  /** Sets the cache's worksheet source metadata, or removes the source with `null`. An empty object writes a
   *  source with no attributes. Setting the source does not re-read the range, and neither does `project()` or a
   *  cell edit; `refresh()` rebuilds the records from it.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setWorksheetSource(source: PivotWorksheetSourceInput | null): void;
  /** Rebuilds the cache from its worksheet source (a range, a defined name or a table of this workbook) and
   *  re-projects every pivot drawing from it, as Excel's Refresh does. Pending cells are calculated first and the
   *  source values are read as they stand. The cache, the pivots' definitions and their report cells change
   *  together or not at all. A refreshed report whose new range is occupied or runs past the sheet edge is blocked
   *  (see {@link Pivot}); when two refreshed reports meet, the one growing into the other's current report is
   *  blocked, and of two whose new ranges alone overlap, the one created first renders. Fails with
   *  `StatusCode.PreconditionFailed` when the source does not resolve (none, an external or non-worksheet source,
   *  a missing sheet, name or table, a `#REF!` or dynamic name); with
   *  `StatusCode.SecurityResourceLimit` when (rows - 1) x columns of the source exceeds the record cell limit; with
   *  `StatusCode.PreconditionFailed` also when a numeric or multi-day date group would hold more items than a field
   *  does.
   *
   *  The slicers over a field the source no longer has are removed, as in Excel, except those held in an `.xlsb`
   *  book's binary parts.
   *
   *  A sort by the values of one item names it by its position in the item list. A refresh keeps the position, not the
   *  item, so when the list changes the sort can follow another item. The sorted field goes back to manual order when
   *  the item at that position is kept as missing, or when the field sorted by leaves the source.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  refresh(): void;
  /** Reads the cache's options. */
  getOptions(): PivotCacheOptions;
  /** Updates the cache's options; members the patch omits keep their current value. */
  updateOptions(patch: PivotCacheOptionsPatch): void;
  /** Lists the cache's fields; a field's position is its `fieldIndex`. */
  listFields(): readonly PivotCacheField[];
  /** Appends a new field with the given UTF-8 name to the cache. Returns the new field's index.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addField(name: string): number;
  /** Drops every field (with every record and calculated item) from the cache.
   *
   *  Every pivot table on the cache loses its fields too, with its data fields, filters and the formats on them. The
   *  slicers over the fields go as well, except those held in an `.xlsb` book's binary parts.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearFields(): void;
  /** Adds calculated field `name` with `formula` (English canonical form, naming cache fields only) as the last
   *  cache field. Returns the new field's index. A tab or carriage return outside quoted text, or whitespace between a
   *  built-in's name and its `(`, is a syntax error.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addCalculatedField(name: string, formula: string): number;
  /** Replaces the formula of calculated field `field`, which refuses the whitespace `addCalculatedField` refuses.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCalculatedFieldFormula(field: PivotFieldRef, formula: string): void;
  /** Removes calculated field `field` and its data fields in every pivot.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeCalculatedField(field: PivotFieldRef): void;
  /** Lists the cache's calculated items in solve order; an item's position is its `calculatedItemIndex`. */
  listCalculatedItems(): readonly PivotCalculatedItem[];
  /** Adds calculated item `name` with `formula` to cache field `field`; `index` is its position in solve
   *  order. The formula refuses the whitespace `addCalculatedField` refuses.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addCalculatedItem(field: PivotFieldRef, name: string, formula: string): number;
  /** Replaces the formula of calculated item `calculatedItemIndex`, which refuses the whitespace `addCalculatedField`
   *  refuses.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCalculatedItemFormula(calculatedItemIndex: number, formula: string): void;
  /** Moves calculated item `calculatedItemIndex` to position `newIndex` in solve order.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  moveCalculatedItem(calculatedItemIndex: number, newIndex: number): void;
  /** Removes calculated item `calculatedItemIndex`. A file can give one item of a cache field several formulas, each
   *  its own calculated item; the last one takes the item along, in the cache field and in every pivot, and fails
   *  with `StatusCode.PreconditionFailed` while another calculated item names the item.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeCalculatedItem(calculatedItemIndex: number): void;
  /** Lists the shared items of cache field `field`; an item's position is its index. */
  listFieldSharedItems(field: PivotFieldRef): readonly PivotCacheValue[];
  /** Appends `value` as a shared item of cache field `field` and returns the new item's index. A `Date` is stored as a
   *  date in the workbook's date system (not before 1900, not past 9999-12-31, else `StatusCode.InvalidArgument`),
   *  saved with seconds precision, and read through its local getters (see {@link DateInput}); a number is a number.
   *  Fails with `StatusCode.AlreadyExists` when the field already holds `value`: text that differs only in case is the
   *  same item, while a `Date` and the number of its serial are different items.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addFieldSharedItem(field: PivotFieldRef, value: number | string | boolean | null | Date | ErrorValue): number;
  /** Drops every shared item from cache field `field`.
   *
   *  The field's calculated items go too, and later calculated items move up in solve order.
   *
   *  A record that stores an item's position keeps it, so add the items again in the same order: in
   *  another order the record means a different item. While its item is missing, such a record reads
   *  as blank or as the bare position number.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearFieldSharedItems(field: PivotFieldRef): void;
  /** Returns the number of records on the cache. */
  getRecordCount(): number;
  /** Appends a new empty record and returns its index.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addRecord(): number;
  /** Drops every record from the cache.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearRecords(): void;
  /** Reads cell `(recordIndex, field)`; see {@link PivotCacheValue}. A cell that indexes a shared item reads
   *  the item, as the report does, and `null` when its position has no item. A picture item reads its caption text.
   *  An index past the end fails with `StatusCode.IndexOutOfRange`. */
  getRecordValue(recordIndex: number, field: PivotFieldRef): PivotCacheValue;
  /** Sets cell `(recordIndex, field)` to `value`; `null` is Blank and a `Date` is read as in
   *  `addFieldSharedItem`. A {@link PivotCacheValue} read back from `getRecordValue` is accepted, except a number
   *  that is refused as a position (below).
   *
   *  On a field that lists shared items, a number is the position of an item, a whole number counted from 0; a
   *  position past the last item reads as `null`. A negative number, a fraction and a number above 4294967295
   *  are refused there with `StatusCode.InvalidArgument`. While a record holds a position past the last item,
   *  layout edits, new reports and Show Details on the cache fail with `StatusCode.PreconditionFailed`; writing
   *  the cell again clears it. On a field without shared items, and on one whose items the engine built from the
   *  record values (a refresh, an axis placement or a numeric grouping; a field read from a file lists its
   *  items), a number is the value itself. Add a field's items before writing its records: a number written
   *  earlier can turn into a position. Where a number is a position, writing back the number read from a cell does
   *  not copy that cell.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setRecordValue(
    recordIndex: number,
    field: PivotFieldRef,
    value: number | string | boolean | null | Date | ErrorValue | PivotCacheValue,
  ): void;
}
