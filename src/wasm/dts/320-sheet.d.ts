/** One worksheet: the sheet-scope operations, addressed without a sheet argument, and the `Pivot` and `Drawing` handles
 *  of its pivots and drawing objects. Get it from `Workbook.sheet(key)`, `listSheets()`, `addSheet` or `copySheet`; the
 *  workbook keeps one handle per sheet, so `wb.sheet(0) === wb.sheet('Data')` for the sheet named `Data` at index 0.
 *
 *  A handle follows its sheet when sheets are added, copied, moved or renamed. Once its sheet is removed, every member
 *  but `workbook` fails with `StatusCode.NotFound`; once the workbook is disposed, with
 *  `StatusCode.BindingInvalidHandle`. Rows, columns and every index are 0-based, as on `Workbook`.
 *
 *  A method taking a cell takes it as a `(row, col)` pair or as one A1 address, every cell of a call in the same form;
 *  mixing them throws `TypeError`. An A1 address is one cell without a sheet name (`B3`, `$B$3`, `b3`), read as
 *  `Workbook.parseReference` reads it: an address that does not parse fails with `StatusCode.ParserInvalidReference`,
 *  and one that names a sheet or spans more than one cell with `StatusCode.InvalidArgument`. A rectangle argument takes
 *  a `CellRect` or an A1 range (`A1:B2`, or one cell as 1 x 1) read the same way. A row or column span (`first, last`,
 *  or a start and a `count`) also takes one A1 span string read the same way: columns as `B` or `B:D`, rows as `3` or
 *  `3:5`, `$` allowed. A string that does not parse fails with `StatusCode.ParserInvalidReference`; one that names a
 *  sheet, or is not whole columns (for a column method) or whole rows (for a row method), fails with
 *  `StatusCode.InvalidArgument`; the whole sheet (`A:XFD`, `1:1048576`) is both.
 *
 *  Every row or column span is the closed interval `(first, last)`, as a pair of numbers or an A1 span string.
 *
 *  To read cells, pick by shape: `getValues` for a dense grid of values, `listCells` for the populated cells of a
 *  range, `getCellsInRange` to page through a large range with a cursor, and `iterRows` for the rows of the used range.
 *  A read returns native values ({@link NativeValue}); its `*Typed*` variant returns tagged {@link Value}s. A read
 *  computes dirty cells first under `CalcMode.Auto` and returns the values as of the last recalc under
 *  `CalcMode.Manual`; `evaluateFormula` computes every precedent it reads, even in Manual mode, without storing the
 *  results.
 *
 *  **Counted edits** can calculate before returning in automatic mode when the workbook has
 *  circular-reference state. `StatusCode.GraphRecalcReentrant` means the edit did not take effect.
 *  If calculation fails after the edit takes effect, the error's context includes `edit=applied`.
 *  `setValues` writes its cells as one edit.
 *
 *  The cell, row and column XF indices and the raw worksheet XML are reached through `ooxml`.
 *
 *  Most members need a worksheet and fail with `StatusCode.InvalidArgument`, naming the sheet's kind, on a chartsheet,
 *  dialogsheet or macrosheet. `kind`, `getVisibility` and `setVisibility` serve every kind. A chartsheet also answers
 *  what its own part stores (its view, tab colour, page setup, margins and header / footer, and its chart through
 *  `getChart`). Its lists of worksheet content come back empty and its print area and print titles absent, while a
 *  read addressed to a cell or giving a value per position (`getValue`, `getValues`, `getTypedValues`, `iterRows`)
 *  fails with `StatusCode.InvalidArgument`; a setter for something the part stores succeeds there only when it
 *  restates what the getter reports, except `updateView`, `setTabColor` and `ooxml.setSheetPrXml`. */
export interface Sheet {
  /** The workbook this sheet belongs to. */
  readonly workbook: Workbook;
  /** The OOXML-level layer of the sheet. Always the same object. */
  readonly ooxml: SheetOoxml;
  /** The sheet's current 0-based position in the workbook. */
  readonly index: number;
  /** The sheet's current name. */
  readonly name: string;
  /** The sheet's type. A sheet that is not a `Worksheet` keeps its tab, name and visibility and carries its part
   *  through a save; it has no cells. */
  readonly kind: SheetKind;
  /** Renames the sheet; this handle keeps addressing it under the new name. Fails with
   *  `StatusCode.InvalidSheetName` under the `Workbook.addSheet` naming rules.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  rename(newName: string): void;
  /** The sheet's tab state. */
  getVisibility(): SheetVisibility;
  /** Sets the tab state. Hiding the only visible sheet fails with `StatusCode.PreconditionFailed`. */
  setVisibility(visibility: SheetVisibility): void;
  /** Moves the sheet before `insertBefore`, a position of the list as it is now (a `Sheet`, an index or a name);
   *  `null` or `listSheets().length` appends. Moving a sheet before itself or before the next sheet changes
   *  nothing. Every sheet handle keeps addressing its sheet.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  move(insertBefore: SheetRef | null): void;
  /** Stores a numeric literal. NaN and infinity are rejected with `StatusCode.InvalidArgument`. A subnormal
   *  (nonzero, with a magnitude below 2.2250738585072014e-308) is stored as 0, as Excel does.
   *
   *  A write into the column right of a table or the row below it can grow the table; see `setValue`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setNumber(row: number, col: number, value: number): void;
  /** `setNumber` at the A1 address `a1`. */
  setNumber(a1: string, value: number): void;
  /** Stores a boolean literal.
   *
   *  A write into the column right of a table or the row below it can grow the table; see `setValue`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setBool(row: number, col: number, value: boolean): void;
  /** `setBool` at the A1 address `a1`. */
  setBool(a1: string, value: boolean): void;
  /** Stores a static Excel error literal, an {@link ErrorCode} or an {@link ExcelError}. Unlike
   *  `setNumber`/`setBool`/`setText`, an omitted `error` has no sane zero-value default, so it is rejected
   *  rather than silently writing error code 0 (`#NULL!`).
   *
   *  A write into the column right of a table or the row below it can grow the table; see `setValue`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setError(row: number, col: number, error: ErrorCode | ExcelError): void;
  /** `setError` at the A1 address `a1`. */
  setError(a1: string, error: ErrorCode | ExcelError): void;
  /** Stores a text literal. Text above 32,767 UTF-16 units fails with `StatusCode.InvalidArgument`.
   *
   *  A write into the column right of a table or the row below it can grow the table; see `setValue`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setText(row: number, col: number, text: string): void;
  /** `setText` at the A1 address `a1`. */
  setText(a1: string, text: string): void;
  /** Stores the cell's OOXML phonetic guide (`<rPh>`); `null` and `""` both clear it, since Excel stores no empty reading. Text above 32,767 UTF-16 units fails
   *  with `StatusCode.InvalidArgument`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCellPhonetic(row: number, col: number, phonetic: string | null): void;
  /** `setCellPhonetic` at the A1 address `a1`. */
  setCellPhonetic(a1: string, phonetic: string | null): void;
  /** Stores the cell's phonetic guide as one `<rPh>` block per run; `null` (or `[]`) clears it. Unlike
   *  `setCellPhonetic`, which annotates the whole cell, this keeps the span each reading covers. The runs must be
   *  ordered: each run needs `start <= end` and must start at or after the previous run's `end`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCellPhoneticRuns(row: number, col: number, runs: readonly PhoneticRun[] | null): void;
  /** `setCellPhoneticRuns` at the A1 address `a1`. */
  setCellPhoneticRuns(a1: string, runs: readonly PhoneticRun[] | null): void;
  /** Stores how the cell's guide renders, or with `null` resets it to the unstated triple (`stated: false`).
   *  Independent of `setCellPhoneticRuns` in both directions, and only observable on a cell that has runs; every
   *  value setter clears both, so call it after the cell's text.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  Changing only the alignment or font does not request calculation after the edit. */
  setCellPhoneticProperties(row: number, col: number, properties: PhoneticPropertiesInput | null): void;
  /** `setCellPhoneticProperties` at the A1 address `a1`. */
  setCellPhoneticProperties(a1: string, properties: PhoneticPropertiesInput | null): void;
  /** Stores a blank literal at the cell; equivalent to clearing it. Removes the content and keeps the cell's own
   *  non-default format, or an explicit default format where it overrides a row or column format. A cell with
   *  neither stops existing: it is no longer counted or listed and inherits its row or column format.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setBlank(row: number, col: number): void;
  /** `setBlank` at the A1 address `a1`. */
  setBlank(a1: string): void;
  /** Stores a formula at `(row, col)`; the leading `=` is optional. When the text does not parse (a syntax
   *  error, or a built-in called through a sheet / workbook qualifier) it fails with a parser status
   *  (1000-1014) whose `FormulonError.parseError` locates the failure, and changes nothing, unless the cell is
   *  text-formatted (below).
   *
   *  When the cell's number format is General (its own, else its row's, else its column's), a formula that
   *  starts a date or time (`DATE`, `TODAY`, `NOW`, `TIME`) or reads a formatted cell (from another sheet, only a
   *  built-in format) also sets the cell's number format, as Excel does. The first format among the operands is passed
   *  on through `+`, `-`, `SUM`, `ROUND`, `AVERAGE`, `MAX`, `MIN` and `INT`, except that a date minus a date gives
   *  General, which later operands keep; `*`, `/`, `IF` and the like give none. The result value plays no part, and
   *  `setArrayFormula` never does this.
   *
   *  When the cell's number format (its own, else its row's, else its column's) is a text format (a single
   *  section holding `@` and no numeric or date token, such as `@` or `"x"@`), the formula is not parsed: its text
   *  is stored as text with a leading `=`, so an unparsable formula is stored too and no parser status is thrown.
   *  Text above 32,767 UTF-16 units fails with `StatusCode.InvalidArgument`. Changing the format later does not
   *  turn the text into a formula; entering again does.
   *
   *  In a table the entry follows Excel's calculated-column autofill. A formula entered into a data cell fills
   *  the column when every other data cell of it is blank, or when the column has a calculated formula
   *  (`TableColumn.calculatedFormula`) that every other data cell holds and the entered formula differs from it:
   *  the entered formula, moved to the first data row, becomes the column's calculated formula, and every other
   *  data cell takes it moved to its row, as entering it there would store it, with the entered cell's number
   *  format; a dynamic-array formula fills as one array formula per cell. Otherwise only the entered cell changes.
   *  Unlike `calculatedFormula` set through `Table.update`, the fill never overwrites a value. Header and
   *  totals cells never fill: a formula entered into a header cell leaves the text `0` there and renames the column
   *  to it, and one entered into a totals cell becomes the column's totals-row setting, as a value there does. A
   *  formula entered into the placeholder row of a table with no data makes it a data row. A text-formatted cell
   *  takes text and never fills. In manual calculation the entered cell and each filled cell are evaluated once, in
   *  row order; inside an edit batch each entry fills in order. A formula naming a column its table lacks fails with
   *  `StatusCode.ParserInvalidStructRef`, as Excel does not store such a formula. A formula written into the column
   *  right of a table or the row below it can grow the table; see `setValue`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *
   *  @example
   *  ```ts
   *  ws.setFormula('C1', '=A1*B1'); // or ws.setFormula(0, 2, '=A1*B1')
   *  ws.getValue('C1');
   *  ``` */
  setFormula(row: number, col: number, formula: string): void;
  /** `setFormula` at the A1 address `a1`. */
  setFormula(a1: string, formula: string): void;
  /** Stores `value` through the setter its type selects: a `number` through `setNumber` (`-0` included; NaN and
   *  infinity fail with `StatusCode.InvalidArgument`; a subnormal is stored as 0), a `string` that starts
   *  with `=` through `setFormula`
   *  (`'='` alone is a syntax error, unless the cell is text-formatted, where the text is stored as it is; `+`,
   *  `-`, `@` and the full-width `＝` do not start a formula), any other
   *  `string` through `setText`, a `boolean` through `setBool`, `null` through `setBlank` and an
   *  {@link ExcelError} through `setError`. An {@link ExcelPicture} or a `PictureValue` places the picture it names
   *  (a formula in the cell is replaced); an id this workbook has no picture for fails with `StatusCode.NotFound`. A `Date` stores the serial of its local wall clock (see {@link DateInput}) and, when the cell's
   *  effective number format is General, gives it the built-in date format (id 14, shown `m/d/yy` under en-US and
   *  `yyyy/m/d` under ja-JP), or id 22 with a time of day. A {@link Value} is stored by its `kind`; a `TextValue` is always text. `undefined`, a `bigint`,
   *  a symbol, an array, any other object, and an `ArrayValue` / `RefValue` / `LambdaValue` throw
   *  `TypeError`. Store untrusted text with `setText`, which never reads it as a formula.
   *
   *  A value or formula written into the column right of a table, within its rows, or into the row directly below
   *  it, within its columns, grows the table by that column or row, as Excel's table AutoExpand does. An added
   *  column takes the header text written there as its name, else the next default name; an added row takes each
   *  calculated column's formula. `null` never grows a table. `Table.update` lists when a table does not
   *  grow and how a host undoes a growth.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *
   *  @example
   *  ```ts
   *  ws.setValue('A1', 42);
   *  ws.setValue('A2', 'text');
   *  ws.setValue('A3', '=A1*2'); // a formula
   *  ws.setValue('A4', null); // blank
   *  ``` */
  setValue(row: number, col: number, value: CellValueInput): void;
  /** `setValue` at the A1 address `a1`. */
  setValue(a1: string, value: CellValueInput): void;

  /** Writes `values` (rows of `setValue` values, row-major) into the block whose top-left cell is `(row, col)`.
   *  Every element's type, NaN / infinity, equal row lengths and the block's fit in the sheet are checked first,
   *  and a violation writes nothing. The write is atomic: a cell the engine refuses (inside an array formula or a
   *  data table) or a formula that does not parse leaves the sheet unchanged, and the error's `context` names that
   *  cell's `row=` / `col=`. A formula naming a column its table lacks is refused (Excel does not store such a
   *  formula). An empty `values` or empty rows write nothing, but `row` and `col` must lie in the grid.
   *  `getTypedValues` reads a block back so that it stores unchanged, except that a subnormal number is stored as 0.
   *  A block that meets the column right of a table within its rows, or the row directly below it within its
   *  columns, grows the table to the block's last column, to its last row or to both as `setValue` does, when the
   *  grown range holds the whole block; any other block leaves the table as it is.
   *
   *  A nonempty `values` requires a worksheet, and its cells are written as one edit. In an automatic mode nothing
   *  calculates until the last cell is written; then a workbook with circular-reference state calculates once. In
   *  manual mode every cell is written first, then each formula is evaluated once, in write order. A failed write
   *  still ends the edit, and its error takes precedence over a calculation error at the end. The calculation at the
   *  end adds no cell position to its error.
   *  A calculation callback cannot call this method (`StatusCode.GraphRecalcReentrant`).
   *
   *  @example
   *  ```ts
   *  ws.setValues('A1', [
   *    ['Item', 'Qty'],
   *    ['Apple', 3],
   *  ]);
   *  ``` */
  setValues(row: number, col: number, values: readonly (readonly CellValueInput[])[]): void;
  /** `setValues` at the A1 address `a1`. */
  setValues(a1: string, values: readonly (readonly CellValueInput[])[]): void;

  /** Reads the cell's value as native data. Fails with `StatusCode.InvalidArgument` when `row` or `col` is out
   *  of range; a sheet-qualified address (`'Sheet1!A1'`) is refused in favour of `wb.sheet('Sheet1').getValue('A1')`.
   *
   *  @example
   *  ```ts
   *  ws.setValue('A1', 6);
   *  ws.setValue('B1', '=A1*7');
   *  ws.getValue('B1'); // 42
   *  ``` */
  getValue(row: number, col: number): NativeValue;
  /** `getValue` at the A1 address `a1`. */
  getValue(a1: string): NativeValue;
  /** Reads the cell's value tagged with its kind.
   *
   *  @example
   *  ```ts
   *  const v = ws.getTypedValue('A1');
   *  if (v.kind === formulon.ValueKind.Number) console.log(v.number);
   *  ``` */
  getTypedValue(row: number, col: number): Value;
  /** `getTypedValue` at the A1 address `a1`. */
  getTypedValue(a1: string): Value;
  /** Reads the values of `range` as a dense row-major grid of native data: an empty cell is `null` and a spilled
   *  cell holds its spilled value. A range over 4,194,304 (2^22) cells fails with `StatusCode.SecurityResourceLimit`.
   *
   *  @example
   *  ```ts
   *  const grid = ws.getValues('A1:B2'); // grid[row][col]
   *  ```
   *
   *  `range` defaults as for {@link Sheet.getUsedRange}: omitted or `null` is the used range, and an empty sheet
   *  returns `[]`. */
  getValues(range?: CellRect | string | null): readonly (readonly NativeValue[])[];
  /** `getValues` with each value tagged with its kind; `setValues` stores the grid back unchanged. `range`
   *  defaults as for {@link Sheet.getUsedRange}; a negative coordinate or an inverted `range` fails with
   *  `StatusCode.InvalidArgument`, as for `iterRows`. */
  getTypedValues(range?: CellRect | string | null): readonly (readonly Value[])[];
  /** Reads the cell as a date: the serial's calendar date under the workbook's date system, its fraction rounded to the
   *  millisecond, as a `Date` whose local wall-clock fields equal it (the wall clock a `Date` input means). A local
   *  time that does not exist (a daylight-saving gap) resolves as `new Date(y, m, d, h, mi, s)` does, moving forward
   *  by the length of the gap; a time that exists is never shifted. `null` for an empty cell; a cell
   *  that holds no number, or a serial outside the date system (below 1 in the 1900 system, below 0 in the 1904 one,
   *  or past 9999-12-31), fails with `StatusCode.InvalidArgument`. */
  getDate(row: number, col: number): Date | null;
  /** `getDate` at the A1 address `a1`. */
  getDate(a1: string): Date | null;
  /** The bounding rectangle of the cells holding a value or a formula (formatting alone does not count);
   *  `null` for a sheet with none.
   *
   *  This is the default of the block reads `getValues`, `getTypedValues`, `getCellsInRange`, `iterRows` and
   *  `listCells`: an omitted or `null` `range` means the used range, and a sheet with no used range yields no
   *  rows, no cells and an empty page. */
  getUsedRange(): CellRect | null;
  /** Iterates the rows of `range` as arrays of native values, top to bottom. `range` defaults as for
   *  {@link Sheet.getUsedRange}. A sheet that is not a worksheet, or a `range` with a negative coordinate or a first
   *  row or column past its last, fails at the call with `StatusCode.InvalidArgument`, before the first row. */
  iterRows(range?: CellRect | string | null): IterableIterator<readonly NativeValue[]>;

  /** The stored A1 formula (leading `=` included), or `null` for a cell that holds none. The text is
   *  re-spelled from the parsed formula, so literals read normalised (`=1.50` reads `=1.5`) and entered names and
   *  references take Excel's case (`=sum(a1)` reads `=SUM(A1)`), while those of a formula loaded from a file
   *  keep their stored case; a loaded formula shows book names, not `[N]` indexes. A data table's result cell reads the table's formula,
   *  `=TABLE(row_input,col_input)`, with an absent input left empty (`=TABLE(,B3)`) and a deleted one as `#REF!`.
   *  Every cell of a legacy array block reads the block's formula; a spill child of a dynamic array reads `null`.
   *  A reference to a workbook-scope name that a same-name sheet-local name hides from the formula's sheet reads as
   *  `[0]!Name`; entering that text binds the workbook-scope name again. */
  getFormula(row: number, col: number): string | null;
  /** `getFormula` at the A1 address `a1`. */
  getFormula(a1: string): string | null;
  /** The formula in R1C1 notation relative to the cell, leading `=` included; `null` when the cell holds none. A
   *  formula loaded from a file that does not parse is kept verbatim, evaluates to `#NAME?`, and fails here with a
   *  parser status (1000-1014; `FormulonError.parseError` gives the position); `setFormula` never produces that state.
   *  Sheet and external qualifiers are quoted as a whole only when the path, book or sheet name needs it. */
  getFormulaR1C1(row: number, col: number): string | null;
  /** `getFormulaR1C1` at the A1 address `a1`. */
  getFormulaR1C1(a1: string): string | null;
  /** One page of the populated cells (formula or non-blank value, spill phantoms included) inside `range`, row-major,
   *  each a {@link RangeCell}. `options.cursor` is the `nextCursor` of the previous page (omit for the first);
   *  `options.limit` caps the page (omit, `null` or 0 for the maximum, 65536). `range` defaults as for {@link
   *  Sheet.getUsedRange}; an empty sheet gives an empty page with `nextCursor: null`. */
  getCellsInRange(range?: CellRect | string | null, options?: PageOptions): CellsInRange;
  /** Lists every populated cell (formula or non-blank value, spill phantoms included) inside `range`, row-major.
   *  `range` defaults as for {@link Sheet.getUsedRange}. Cells with content only; for formatted cells see
   *  `ooxml.listCellXfIndices`; for blanks carrying only a Show Phonetic flag, `listShowPhoneticCells`. */
  listCells(range?: CellRect | string | null): readonly RangeCell[];
  /** The text Excel displays for the cell, from its value and number format under the workbook's date
   *  system.
   *
   *  @example
   *  ```ts
   *  ws.setNumber('A1', 0.256);
   *  ws.updateCellFormat('A1', { numberFormat: '0.0%' });
   *  ws.getDisplayText('A1').text; // '25.6%'
   *  ``` */
  getDisplayText(row: number, col: number): DisplayText;
  /** `getDisplayText` at the A1 address `a1`. */
  getDisplayText(a1: string): DisplayText;

  /** Evaluates `formula` as if entered at `(row, col)`, without mutating the workbook, and returns the result
   *  as native data: a scalar for a 1x1 result, the rows of the array otherwise. Local and cross-sheet
   *  references, defined names, and `ROW()` / `COLUMN()` resolve relative to the anchor. A self-reference reads
   *  the target cell's value rather than raising `#REF!`, since the ad-hoc formula never joins the dependency
   *  graph. A formula that does not parse fails with its parser status and `FormulonError.parseError`.
   *  It computes every precedent it reads, even under `CalcMode.Manual`, without storing the results; `getValue`
   *  follows the calc mode. A blank cell the formula reads evaluates as 0, as it does in a cell (`=B9` on an empty
   *  B9 is 0); `getValue` reads the blank as `null`.
   *
   *  @example
   *  ```ts
   *  ws.evaluateFormula('A1', '=SUM(1,2,3)'); // 6
   *  ws.evaluateFormula('A1', '=SEQUENCE(2,2)'); // [[1, 2], [3, 4]]
   *  ``` */
  evaluateFormula(row: number, col: number, formula: string): NativeValue;
  /** `evaluateFormula` at the A1 address `a1`. */
  evaluateFormula(a1: string, formula: string): NativeValue;
  /** `evaluateFormula` with the result tagged: an array result is an {@link ArrayValue}. */
  evaluateTypedFormula(row: number, col: number, formula: string): Value;
  /** `evaluateTypedFormula` at the A1 address `a1`. */
  evaluateTypedFormula(a1: string, formula: string): Value;

  /** `evaluateFormula`, always as rows: a scalar result is one row of one value. A range blank reads as 0, as a
   *  dynamic array spills it; `getValue` reads the blank as `null`. */
  evaluateFormulaArray(row: number, col: number, formula: string): readonly (readonly NativeValue[])[];
  /** `evaluateFormulaArray` at the A1 address `a1`. */
  evaluateFormulaArray(a1: string, formula: string): readonly (readonly NativeValue[])[];
  /** `evaluateFormulaArray` with each value tagged with its kind. */
  evaluateTypedFormulaArray(row: number, col: number, formula: string): readonly (readonly Value[])[];
  /** `evaluateTypedFormulaArray` at the A1 address `a1`. */
  evaluateTypedFormulaArray(a1: string, formula: string): readonly (readonly Value[])[];

  /** Evaluates `formula` as a conditional-formatting predicate anchored at
   *  `(row, col)`, with relative references written relative to
   *  `(anchorRow, anchorCol)` (the CF-applied range's top-left). The result
   *  is coerced with Excel's CF rules: error / blank / text / numeric-zero
   *  yield `false` (an evaluation error is not thrown), any non-zero number
   *  yields `true`. Read-only. */
  evaluateCfFormula(row: number, col: number, anchorRow: number, anchorCol: number, formula: string): boolean;
  /** `evaluateCfFormula` at the A1 addresses `a1` and `anchor`. */
  evaluateCfFormula(a1: string, anchor: string, formula: string): boolean;

  /** Renders the lambda value cached at `(row, col)` as Excel formula text in `=LAMBDA(p1,p2,body)`
   *  form; `null` when the cell is absent or its value is not a lambda. */
  getLambdaText(row: number, col: number): string | null;
  /** `getLambdaText` at the A1 address `a1`. */
  getLambdaText(a1: string): string | null;
  /** Returns the cell's OOXML phonetic guide (`<rPh>`); `null` when it has none. */
  getCellPhonetic(row: number, col: number): string | null;
  /** `getCellPhonetic` at the A1 address `a1`. */
  getCellPhonetic(a1: string): string | null;
  /** Returns the cell's phonetic guide as its `<rPh>` runs; `[]` for a cell without a guide. */
  getCellPhoneticRuns(row: number, col: number): readonly PhoneticRun[];
  /** `getCellPhoneticRuns` at the A1 address `a1`. */
  getCellPhoneticRuns(a1: string): readonly PhoneticRun[];
  /** Returns how the cell's guide renders. A cell with no annotation
   *  reports the all-zero triple. */
  getCellPhoneticProperties(row: number, col: number): PhoneticProperties;
  /** `getCellPhoneticProperties` at the A1 address `a1`. */
  getCellPhoneticProperties(a1: string): PhoneticProperties;
  /** Reads the cell's "Show Phonetic" flag (`<c ph="1">`); `false` for an
   *  absent cell. To enumerate the flagged cells, use `listShowPhoneticCells`. */
  getCellShowPhonetic(row: number, col: number): boolean;
  /** `getCellShowPhonetic` at the A1 address `a1`. */
  getCellShowPhonetic(a1: string): boolean;
  /**
   * Whether the formula cell at (`row`, `col`) holds a value that has not been computed since its inputs changed,
   * under manual or automatic-except-tables calculation. Always `false` under automatic calculation. A cell
   * without a formula, an empty cell and a spill member read `false`; query the spill's anchor.
   * A loaded workbook reports the formulas its file marks for recalculation (ca) as stale. While any change is
   * pending, every volatile cell and every formula marked as reading one (ca) is stale, together with the cells that
   * read a changed cell. A formula that reads a volatile cell without the mark is not stale, at load or later, until a
   * change reaches it. The read never recalculates. Hosts can use it to draw stale-value formatting.
   */
  isCellStale(row: number, col: number): boolean;
  /** `isCellStale` at the A1 address `a1`. */
  isCellStale(a1: string): boolean;
  /**
   * Lists, row-major (row, then column, ascending), every stored cell inside `range` whose "Show Phonetic" flag is
   * set, the flag `getCellShowPhonetic` reads. A blank cell carrying only the flag is listed. An omitted or `null`
   * `range` covers every stored cell of the sheet, so a flagged cell outside {@link Sheet.getUsedRange} is listed.
   * A rectangle outside the grid fails with `StatusCode.InvalidArgument`.
   */
  listShowPhoneticCells(range?: CellRect | string | null): readonly CellAddress[];
  /** Sets the cell's "Show Phonetic" display flag. It is independent of the
   *  readings and survives value writes; a formula cell's flag is neither
   *  saved nor read from a file. */
  setCellShowPhonetic(row: number, col: number, show: boolean): void;
  /** `setCellShowPhonetic` at the A1 address `a1`. */
  setCellShowPhonetic(a1: string, show: boolean): void;
  /** Recalculates only cells touched by the supplied viewport and returns the number of cells evaluated.
   *  This does not schedule a pass for clean iterative cycles.
   *  An exception thrown by an `IterativeProgressCallback` is rethrown from this call. */
  recalcViewport(viewport: CellRect | string): number;

  /**
   * The four structural edits move every structure the engine models:
   * cells, formulas, merges, conditional-format ranges, validations,
   * hyperlinks, tables, print areas, manual breaks and the auto-filter
   * range. The ranges and formulas inside the worksheet `<extLst>` (the
   * `x14` conditional-formatting block, sparkline groups, `x14`
   * validations) move with them, as Excel moves them, and so do the cells
   * named by the other worksheet content kept verbatim for a lossless save:
   * protected ranges, scenarios, a sheet sort state, cell watches,
   * ignored-error ranges and web-publish ranges.
   *
   * A picture, chart, shape, connector, group, embedded OLE object or form
   * control moves and sizes with the cells as its placement setting says; one
   * set to move and size is removed when all the rows or columns under it are
   * deleted, unless it starts above (columns deleted) or left of (rows
   * deleted) the sheet's saved used range: it then stays without a width or
   * height. The saved used range is the one a save of the sheet would declare
   * before the delete. Unlike `getUsedRange`, it counts formats, row
   * heights, merges and notes; a column width alone does not count.
   *
   * An insert does not copy the formatting of the row or column before it onto
   * the new one, which Excel does — a sparkline included.
   *
   * A table of an `.xlsb` file whose part the reader does not model is kept as
   * that part; these edits, and `insertCells` / `deleteCells`, fail with
   * `StatusCode.PreconditionFailed` when they would move or resize it, or move
   * cells its formulas name on any sheet. While the part holds a formula the
   * reader cannot follow to its end, every such edit of the workbook fails.
   */

  /** Inserts the rows `first` to `last` (closed, so `last - first + 1` rows) on the sheet and rewrites
   *  cross-workbook references to follow the shift. `first > last` fails with `StatusCode.InvalidArgument`.
   *  Fails with `StatusCode.PreconditionFailed` when the edit cuts into a data table, legacy
   *  array block or PivotTable, or would push one of them or a table past
   *  the sheet bound, or when it would push a value, formula, note, fill, border or merge past the last row (a
   *  font or number format, hyperlink, validation, conditional format or row format pushed off is dropped); the
   *  workbook is unchanged.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  insertRows(first: number, last: number): void;
  /** `insertRows` over the rows of the A1 row span `span` (`"3"`, `"3:5"`). */
  insertRows(span: string): void;
  /** Deletes the rows `first` to `last` (closed) on the sheet. `first > last` fails with
   *  `StatusCode.InvalidArgument`. References that
   *  fall inside the deleted interval collapse to `#REF!`.
   *  Fails with `StatusCode.PreconditionFailed` when the edit cuts into a data table, legacy
   *  array block or PivotTable, or would push one of them or a table past
   *  the sheet bound; the workbook is unchanged.
   *
   *  A span holding a table's header row but not the whole table fails with `StatusCode.PreconditionFailed`. A span
   *  covering every data row keeps the first data row, emptied. A span covering the totals row turns the table's totals
   *  off and clears every column's totals settings; the next `totalsRow: true` writes fresh defaults. A span covering
   *  the whole table removes it.
   *
   *  A slicer, over a table or a pivot cache, whose frame moves and sizes with cells is removed when all the rows
   *  under the frame are deleted, unless the frame starts left of the sheet's saved used range: it then stays
   *  without a height. A slicer that stays, connected to a pivot table this removes, loses that connection and stays
   *  over its pivot cache. Slicers held in an `.xlsb` book's binary parts are left as read.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  deleteRows(first: number, last: number): void;
  /** `deleteRows` over the rows of the A1 row span `span` (`"3"`, `"3:5"`). */
  deleteRows(span: string): void;
  /** Inserts the columns `first` to `last` (closed) on the sheet. `first > last` fails with
   *  `StatusCode.InvalidArgument`.
   *  Fails with `StatusCode.PreconditionFailed` when the edit cuts into a data table, legacy
   *  array block or PivotTable, or would push one of them or a table past
   *  the sheet bound, or when it would push a value, formula, note, fill, border or merge past the last column (a
   *  font or number format, hyperlink, validation, conditional format or column format pushed off is dropped); the
   *  workbook is unchanged.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  insertColumns(first: number, last: number): void;
  /** `insertColumns` over the columns of the A1 column span `span` (`"B"`, `"B:D"`). */
  insertColumns(span: string): void;
  /** Deletes the columns `first` to `last` (closed) on the sheet. `first > last` fails with
   *  `StatusCode.InvalidArgument`.
   *  Fails with `StatusCode.PreconditionFailed` when the edit cuts into a data table, legacy
   *  array block or PivotTable, or would push one of them or a table past
   *  the sheet bound; the workbook is unchanged.
   *
   *  A slicer, over a table or a pivot cache, whose frame moves and sizes with cells is removed when all the
   *  columns under the frame are deleted, unless the frame starts above the sheet's saved used range: it then stays
   *  without a width. A slicer that stays, connected to a pivot table this removes, loses that connection and stays
   *  over its pivot cache. Slicers held in an `.xlsb` book's binary parts are left as read.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  deleteColumns(first: number, last: number): void;
  /** `deleteColumns` over the columns of the A1 column span `span` (`"B"`, `"B:D"`). */
  deleteColumns(span: string): void;
  /** Inserts blank cells over `range` and moves the cells there and beyond `CellShift.Down` or `CellShift.Right` by the
   *  range's height or width; a range covering every column (or row) behaves as `insertRows` (or `insertColumns`).
   *
   *  The band is the range's columns for `Down` and its rows for `Right`; only the cells of the band from the range's
   *  edge to the end of the grid move. A reference (cell, range, defined-name target, hyperlink range) follows only
   *  when its extent across the band lies wholly inside the band: past the edge it moves, across the edge it stretches;
   *  a range crossing the band, a whole-column and a whole-row reference are unchanged. A conditional-format or
   *  validation range crossing the shifted region is split into one range per part. Notes and threaded comments move
   *  with their cells; a merge wholly inside the shifted region moves, one crossing it across the band is unmerged.
   *  Inserted cells take the format of the cell above (`Down`) or to the left (`Right`), none when that cell is absent
   *  or unformatted. Row and column layout, page breaks, drawing anchors and the sheet view do not move.
   *
   *  `StatusCode.InvalidArgument` for `Up` / `Left`, a shift outside the enum, or a whole-column range with `Down`
   *  (whole-row with `Right`). `StatusCode.PreconditionFailed` when the shifted region meets a table, a multi-cell
   *  array formula or a data table that extends beyond the band; a PivotTable that straddles the region or lies inside
   *  the range (one whose full width the band covers, and that is not inside the range, moves as one block; one outside
   *  the region stays); when the insert would push a value, formula, note, fill, border or merge off the grid (a
   *  font or number format, hyperlink, validation or conditional format pushed off is dropped); or when Excel
   *  returns success without changing anything. These refusals leave the workbook unchanged.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  insertCells(range: CellRect | string, shift: CellShift): void;
  /** Deletes the cells of `range` and moves the cells beyond `CellShift.Up` or `CellShift.Left` into the gap; a
   *  range covering every column (or row) behaves as `deleteRows` (or `deleteColumns`).
   *
   *  The band and the reference rules are those of `insertCells`. A reference wholly deleted becomes `#REF!` (a defined
   *  name `=Sheet!#REF!`), one partly deleted shrinks; a range whose extent along the shift lies inside the deleted
   *  interval and that touches the band on one side shrinks to its part outside the band. Conditional formatting that
   *  ends up as adjacent rectangles of one rule joins into one range. For conditional formatting and validation alike,
   *  the moved part of a range the edit splits joins each piece of a split range it forms one rectangle with, and two
   *  unmoved parts stay apart; a range that only moved joins the same way. A merge that only partly meets the deleted
   *  range is unmerged, and the values of deleted cells are lost. A table or data table lying wholly inside the deleted
   *  range is removed, as a row or column delete would.
   *
   *  `StatusCode.InvalidArgument` for `Down` / `Right`, a shift outside the enum, or a whole-column range with `Up`
   *  (whole-row with `Left`); `StatusCode.PreconditionFailed` for the refusals of `insertCells`, a partial-table
   *  delete with `Up` and a PivotTable crossing the deleted range included. A band covering a table's columns follows
   *  the table rules of `deleteRows` (header row refused, all data rows keep the first, totals row delete turns
   *  totals off). These refusals leave the workbook unchanged.
   *
   *  A range covering every column (`Up`) or every row (`Left`) removes slicers as `deleteRows` / `deleteColumns` do;
   *  a narrower band moves no slicer frame. A slicer that stays, connected to a pivot table this removes, loses that
   *  connection and stays over its pivot cache. Slicers held in an `.xlsb` book's binary parts are left as read.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  deleteCells(range: CellRect | string, shift: CellShift): void;

  /** Reads the sheet's typed AutoFilter; `null` when absent. */
  getAutoFilter(): AutoFilter | null;
  /** Replaces the sheet AutoFilter and its hidden `_xlnm._FilterDatabase` name, or with `null` removes it (a
   *  sheet without one is left as it is). Row visibility is unchanged; call `applyAutoFilter` to hide the
   *  excluded rows. A color-filter or sort-condition `dxfIndex` that is not below `listDxfs().length` fails with
   *  `StatusCode.IndexOutOfRange`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setAutoFilter(filter: AutoFilterInput | null): void;
  /** Hides every body row the criteria exclude and shows the rest, as
   *  Excel's Reapply does. Fails with StatusCode.NotFound when the sheet has no AutoFilter.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  applyAutoFilter(): void;
  /** Drops every column criterion and shows all body rows; the AutoFilter itself stays (remove it with
   *  `setAutoFilter(null)`). Does nothing on a filter without criteria.
   *  Fails with StatusCode.NotFound when the sheet has no AutoFilter.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearAutoFilterCriteria(): void;
  /** Evaluates the sheet AutoFilter without changing the sheet.
   *  Fails with StatusCode.NotFound when the sheet has no AutoFilter. */
  evaluateAutoFilter(): AutoFilterEval;

  /** Checks `value` (anything `setValue` accepts) against the validation rule covering `(row, col)` without
   *  storing it. The first rule in `listValidations` order wins on overlap. */
  validateValue(row: number, col: number, value: CellValueInput): ValidationOutcome;
  /** `validateValue` at the A1 address `a1`. */
  validateValue(a1: string, value: CellValueInput): ValidationOutcome;
  /** Enumerates populated cells whose value fails their validation rule, in
   *  row-major order, one page at a time; paging as `getCellsInRange`. */
  getInvalidCells(options?: PageOptions): CellsInRange;

  /** Lists the sheet's threaded comments in file order: each thread's opening comment followed by its replies. */
  listThreadedComments(): readonly ThreadedComment[];
  /** `listThreadedComments` of the cell `(row, col)`: its thread's opening comment and replies in list order;
   *  `[]` when the cell has none. A cell past the grid fails with `StatusCode.InvalidArgument`. */
  listThreadedComments(row: number, col: number): readonly ThreadedComment[];
  /** `listThreadedComments` of the cell at the A1 address `a1`. */
  listThreadedComments(a1: string): readonly ThreadedComment[];
  /** Adds a threaded comment and returns its id (the given one, or the generated one). A `parentId` that is omitted or
   *  `null` opens a new thread at `cell`, which must hold neither a note nor a thread (else
   *  `StatusCode.AlreadyExists`); otherwise it replies to that thread. An `id` the sheet already uses fails with
   *  `StatusCode.AlreadyExists`. */
  addThreadedComment(comment: ThreadedCommentInput): string;
  /** Updates the text, mentions and resolved state of the comment with `id`; an omitted key keeps its value.
   *  `done` applies to a thread's opening comment only. */
  updateThreadedComment(id: string, patch: ThreadedCommentPatch): void;
  /** Removes a comment; removing an opening comment removes its thread. */
  removeThreadedComment(id: string): void;
  /** Reads the threaded comment with `id`; `null` when the sheet has none. */
  getThreadedComment(id: string): ThreadedComment | null;
  // Drawing objects. Each is a handle of the class its kind selects: `Picture`, `Chart`, `Shape` (shapes,
  // connectors and groups), `Slicer` (table slicers), or the base `Drawing` for any other object. A handle
  // names its object by `objectId` and fails with `StatusCode.NotFound` once the object is removed.
  /** Lists the handles of the anchored objects of the sheet's drawing, in document order, which is the stacking
   *  order (0 is the back). A new array on each call. */
  listDrawings(): readonly Drawing[];
  /** Lists the handles of the sheet's pictures, in document order. */
  listPictures(): readonly Picture[];
  /** Lists the handles of the sheet's charts, in document order. */
  listCharts(): readonly Chart[];
  /** Lists the handles of the shapes, connectors and groups of the sheet's drawing in z-order (back first),
   *  filtered from `listDrawings()`; children of a group are not listed. */
  listShapes(): readonly Shape[];
  /** Lists the handles of the table slicers the sheet hosts, filtered from `listDrawings()`; slicers over a pivot
   *  cache are not listed. */
  listSlicers(): readonly Slicer[];
  /** The handle of the drawing object `objectId`, an instance of the class its kind selects.
   *  `StatusCode.NotFound` when the sheet's drawing has no such object. */
  drawing(objectId: number | Drawing): Drawing;
  /** The `Picture` handle of `objectId`; `StatusCode.NotFound` when there is no such object and
   *  `StatusCode.InvalidArgument` when it is not a picture. */
  picture(objectId: number | Drawing): Picture;
  /** The `Chart` handle of `objectId`; fails as `picture` does when it is not a chart. */
  chart(objectId: number | Drawing): Chart;
  /** The `Chart` handle of a chartsheet's chart, the first chart of its drawing; `null` on a sheet that is not a
   *  chartsheet and on a chartsheet without a chart. It is the handle `chart(objectId)` returns for that chart.
   *  Fails with `StatusCode.IoDrawingUnparseable` when the chartsheet's drawing part does not parse. */
  getChart(): Chart | null;
  /** The `Shape` handle of `objectId` (a shape, connector or group); fails as `picture` does otherwise. */
  shape(objectId: number | Drawing): Shape;
  /** The `Slicer` handle of `objectId` (a table slicer's frame); fails as `picture` does otherwise. */
  slicer(objectId: number | Drawing): Slicer;
  /** Inserts `bytes` as a picture and returns its handle; existing drawing content is kept. Fails with
   *  `StatusCode.SecurityResourceLimit` when `bytes` is longer than 32 MiB or the package would exceed the reader's
   *  part or size limits. */
  addPicture(bytes: BytesInput, input?: DrawingPlacementInput): Picture;
  /** Appends a shape on top and returns its handle; a sheet without a drawing gets one and existing drawing
   *  content is kept. */
  addShape(spec: ShapeInput): Shape;
  /** Adds a slicer over column `column` of the table `table`, passed as its `Table` handle or its name (resolved by
   *  name identity, see {@link Workbook}), and returns its handle. `column` is the column's 0-based position or its
   *  name (resolved the same way); a name the table lacks fails with `StatusCode.NotFound`. It creates the slicer and
   *  cache parts, the `Slicer_*` defined name and the drawing frame; the table may live on another sheet. A name no
   *  table has fails with `StatusCode.NotFound`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addSlicer(table: Table | string, column: number | string, spec: SlicerInput): Slicer;
  /** Puts a `snapshot` capture of a picture, chart, shape, connector or group back and returns the object's
   *  handle: in place of
   *  an object with the same id at its recorded position, where a handle of that id addresses it again, or as a
   *  copy on top with `assignNewId`. Fails with `StatusCode.SecurityResourceLimit` when the package would exceed
   *  the reader's part or size limits. */
  restoreDrawing(bytes: BytesInput, opts?: RestoreDrawingOptions): Picture | Chart | Shape;
  /** Removes the drawing object `objectId` and the parts only it reaches; other drawing content is kept. A
   *  shape, connector or group goes with its children; a slicer with its frame, and its cache when no other
   *  slicer uses it. `StatusCode.NotFound` when the sheet's drawing has no such object, and
   *  `StatusCode.InvalidArgument` for an object that is not a picture, chart, shape or table slicer.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeDrawing(objectId: number | Drawing): void;

  // What-If data tables. The formulas sit in the row above the result range and the substitution values in the column left of it (or the other way round); each result cell is found by substituting into the input cell(s), recalculating the cells that read them and restoring the inputs.
  /** Creates a data table over `spec`'s result range. The result cells read 0 until the next recalc and refuse writes
   *  ("cannot change part of a data table") until the table is removed. Returns the top-left cell of the result range,
   *  the cell `getDataTable` and `removeDataTable` take. `StatusCode.DataTableInvalid` (8005) when no input is given,
   *  the range has no row above or column left of it, an input lies inside the range, the range overlaps another
   *  data table, the range with its formula row and input column overlaps a table's header or data rows, or a
   *  merged range overlaps the range.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addDataTable(spec: DataTableInput): CellAddress;
  /** Reads the data table whose result range contains `(row, col)`; `null` when no table covers the cell. */
  getDataTable(row: number, col: number): DataTable | null;
  /** `getDataTable` at the A1 address `a1`. */
  getDataTable(a1: string): DataTable | null;
  /** Removes the data table containing `(row, col)` and blanks its result cells. `StatusCode.NotFound` when none covers
   *  the cell.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeDataTable(row: number, col: number): void;
  /** `removeDataTable` at the A1 address `a1`. */
  removeDataTable(a1: string): void;
  /** Appends a group and returns its id; `spec.sparklines` must hold at least one sparkline, and more than 65536
   *  fail with `StatusCode.SecurityResourceLimit`. A source or `dateAxisRange` that is not one reference or name, or
   *  a location that is not one cell, fails with `StatusCode.InvalidArgument`. */
  addSparklineGroup(spec: SparklineGroupInput): SparklineGroupId;
  /** Lists the sheet's sparkline groups; a group's place in this list is its position, its `id` the stable key. */
  listSparklineGroups(): readonly SparklineGroup[];
  /** Reads group `sparklineGroup`; `null` when the sheet has none. */
  getSparklineGroup(sparklineGroup: SparklineGroupRef): SparklineGroup | null;
  /** Updates the attributes, colours and date range of group `sparklineGroup` that `patch` names, and its
   *  sparklines when `patch.sparklines` is present; unmodelled XML is kept. `{ sparklines }` replaces the
   *  sparklines alone. See {@link SparklineGroupPatch} for the `null` rules. An empty `sparklines` fails with
   *  `StatusCode.InvalidArgument`, more than 65536 with `StatusCode.SecurityResourceLimit`. */
  updateSparklineGroup(sparklineGroup: SparklineGroupRef, patch: SparklineGroupPatch): void;
  /** Removes group `sparklineGroup`. */
  removeSparklineGroup(sparklineGroup: SparklineGroupRef): void;

  /** Creates a chart with filled caches and returns its handle. Fails with `StatusCode.SecurityResourceLimit`
   *  when the package would exceed the reader's part or size limits.
   *
   *  @example
   *  ```ts
   *  const chart = ws.addChart({ type: formulon.ChartPlotType.Bar, range: 'Sheet1!A1:B5' });
   *  ``` */
  addChart(input: ChartInput): Chart;

  /** Lists the handles of the PivotTables anchored on the sheet; a pivot's position is its index. A new array on
   *  each call. An `.xlsb` PivotTable the reader keeps as stored is not listed; its parts are in
   *  `wb.ooxml.listPassthroughs()`. */
  listPivots(): readonly Pivot[];
  /** The handle of the pivot table `pivot`. A name no pivot has fails with `StatusCode.NotFound`, an index past
   *  the last pivot with `StatusCode.IndexOutOfRange`. */
  pivot(pivot: PivotRef): Pivot;
  /** Creates a pivot table and returns its handle. The pivot starts with one field per cache field and none on an
   *  axis. Place them with `Pivot.setFieldAxis` (or `setRowFieldOrder` / `setColumnFieldOrder`) and add values with
   *  `addDataField`. Until a field is placed, the report is Excel's empty placeholder: a bordered frame 3 columns
   *  wide and 18 rows high from the anchor, with no values. When that range is occupied (see {@link Pivot}) or runs
   *  past the sheet edge, or the workbook's default PivotTable style does not apply to PivotTables, the call fails
   *  with `StatusCode.PreconditionFailed` and creates nothing.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *
   *  @example
   *  ```ts
   *  const cache = wb.addPivotCache();
   *  // ... bind the cache to its source and add fields ...
   *  const pivot = ws.addPivot({ name: 'ByItem', cacheId: cache.cacheId, anchor: 'E1' });
   *  pivot.setFieldAxis('Region', formulon.PivotAxis.Row);
   *  pivot.addDataField({ fieldIndex: 'Amount', aggregation: formulon.PivotAggregation.Sum });
   *  ``` */
  addPivot(input: PivotInput): Pivot;
  /** Removes the pivot table `pivot`; its handle then fails with `StatusCode.NotFound`.
   *  Slicers connected to it lose that connection and stay over its pivot cache; those held in an `.xlsb` book's
   *  binary parts are left as read.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removePivot(pivot: PivotRef): void;

  /** Lists the handles of the sheet's worksheet tables; a table's position in the array is its sheet-local
   *  index. A new array on each call. */
  listTables(): readonly Table[];
  /** The handle of the table `table` on this sheet. A position past the last table fails with
   *  `StatusCode.IndexOutOfRange`, a name no table of the sheet has with `StatusCode.NotFound`;
   *  `Workbook.table(name)` finds a table on any sheet. */
  table(table: TableRef): Table;
  /** Creates a worksheet table on this sheet and returns its handle. See {@link TableInput} for the defaults; a
   *  name another table already uses fails with `StatusCode.AlreadyExists`, and a range that overlaps a table,
   *  pivot table, data table, array formula or merged range with `StatusCode.PreconditionFailed`. A new name that is, or starts with, a reference in the profile locale's R1C1 letters (de `Z1S1`) is refused with `StatusCode.InvalidArgument`.
   *
   *  Column names are numbered as Excel numbers them. A blank one takes the profile's column word and the smallest
   *  free number from 1 (`Column1`, `列1`); one equal to a name on its left by name identity (see {@link Workbook}:
   *  case, width and kana folded) keeps its own spelling and takes the smallest free number from 2, in ASCII digits
   *  (`QTY`, `ＱＴＹ` become `QTY`, `ＱＴＹ2`). Names later in the row are reserved while numbering, so `Qty`, `qty`,
   *  `QTY`, `Qty2` become `Qty`, `qty3`, `QTY4`, `Qty2`. A renamed header cell is written with its final name.
   *
   *  A one-row `range` with a header row creates the header plus one empty data row below it, shifting occupied cells
   *  of the table's columns down; it fails with `StatusCode.PreconditionFailed` on the last grid row, and
   *  `headerRow` with `totalsRow` on one row fails with `StatusCode.InvalidArgument`.
   *  A two-row `range` with both `headerRow` and `totalsRow` creates the header, one blank data row and the totals row,
   *  ending one row below `range`. When a cell of the table's columns is occupied in its second row or the row below,
   *  the cells from the second row down shift down one row within those columns, so the second row's content lands on
   *  the totals row; that fails where `insertCells` with a downward shift fails. It fails with
   *  `StatusCode.PreconditionFailed` when `range` ends on the last grid row.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *
   *  @example
   *  ```ts
   *  ws.setValues('A1', [['Item', 'Qty'], ['Apple', 3]]);
   *  const table = ws.addTable({ range: 'A1:B2', name: 'Sales' });
   *  ``` */
  addTable(input: TableInput): Table;
  /** Removes the table `table`; its handle then fails with `StatusCode.NotFound`. Formulas that name the table keep
   *  their structured references and evaluate to `#NAME?`. Fails as `table` does when there is no such table.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeTable(table: TableRef): void;

  /** Evaluates every CF block on the sheet against the cells of `range` and returns only the cells that
   *  produced at least one match. `options.today` pins the date basis for `TimePeriod` rules (default: the pinned
   *  clock, else today), a {@link DateInput}. With `options.timePeriodRules` `false` (default `true`) no date is
   *  passed, so no `TimePeriod` rule matches and a given `today` is validated but ignored. */
  evaluateCfRange(range: CellRect | string, options?: CfRangeEvaluationOptions): readonly CfCell[];

  /** Computes print-area page breaks and physical page count for the sheet. Fails with
   *  `StatusCode.SecurityResourceLimit` when the page grid the sheet declares exceeds the supported page count. */
  getPagination(): Pagination;

  /** Reads the sheet-scoped `_xlnm.Print_Area` as rectangles, in print order; `null` without a print area. A
   *  workbook-scope one (a chartsheet's, or one read from a file) is not read. A whole-axis area reads back expanded
   *  to the grid edge. A body that does not yield areas all on this sheet (another sheet, a 3-D or `#REF!` reference, an
   *  undefined name, an empty range, a body that does not parse or spans past the grid) reads `null`, as in Excel. */
  getPrintArea(): readonly CellRect[] | null;
  /** Writes `_xlnm.Print_Area` from one or more rectangles, printed in the
   *  given order; a rectangle spanning every row or column is stored as whole
   *  columns or rows; one A1 range string is one rectangle. `null` (or an empty array) removes it. More than 16384 ranges fail with `StatusCode.SecurityResourceLimit`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setPrintArea(ranges: readonly (CellRect | string)[] | string | null): void;
  /** Reads the sheet-scoped `_xlnm.Print_Titles` as a row span and a column span; `null` when neither axis repeats.
   *  A workbook-scope one (a chartsheet's, or one read from a file) is not read. A body that does not yield titles on
   *  this sheet (another sheet, a 3-D or `#REF!` reference, an undefined name, an empty range, a body that does not
   *  parse or spans past the grid, more than two areas, an area that is neither whole rows nor whole columns) reads
   *  `null`, as in Excel; of two spans on one axis the later one repeats. */
  getPrintTitles(): PrintTitles | null;
  /** Writes `_xlnm.Print_Titles`; an axis whose span is `null` does not repeat, and `null` removes the name.
   *  The {@link PrintTitles} `getPrintTitles` returns passes as is.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setPrintTitles(titles: PrintTitlesInput | null): void;

  /** Sets the row break before `row`, replacing the span and `manual` flag of one already there, or with `null`
   *  removes it (doing nothing when there is none). See {@link PageBreakInput} for the defaults. A row past the
   *  grid, an inverted span, a span past the last column, or adding a break to an axis that holds 1026 fails
   *  with `StatusCode.InvalidArgument`. */
  setRowBreak(row: number, input: PageBreakInput | null): void;
  /** Sets or removes the column break before `col`, as `setRowBreak` does for rows; the whole-sheet span covers
   *  every row. */
  setColumnBreak(col: number, input: PageBreakInput | null): void;
  /** Removes every manual break on both axes. */
  clearBreaks(): void;
  /** Returns the row breaks, ascending by row. */
  listRowBreaks(): readonly RowBreak[];
  /** Returns the column breaks, ascending by column. */
  listColumnBreaks(): readonly ColumnBreak[];

  /** Applies a partial `<pageSetup>` update. `fitToPage` sets or clears `<sheetPr><pageSetUpPr fitToPage>`
   *  without disturbing anything else `<sheetPr>` carries; `false` removes the attribute. `orientation: null`
   *  removes the `orientation` attribute. `scalePct` outside `[10, 400]`, other than the value `getPageSetup()`
   *  reports, fails with `StatusCode.InvalidArgument`. */
  updatePageSetup(patch: PageSetupPatch): void;
  /** Applies a partial `<pageMargins>` update, in inches. */
  updatePageMargins(patch: PageMarginsPatch): void;
  /** Applies a partial `<printOptions>` update. */
  updatePrintOptions(patch: PrintOptionsPatch): void;
  /** Applies a partial `<headerFooter>` update. */
  updateHeaderFooter(patch: HeaderFooterPatch): void;
  /** Reads the effective page setup and which attributes state it. */
  getPageSetup(): PageSetup;
  /** Reads the effective page margins, in inches. */
  getPageMargins(): PageMargins;
  /** Reads the `<printOptions>` flags and which of them the XML states. */
  getPrintOptions(): PrintOptions;
  /** Reads the `<headerFooter>` sections and flags, and which flags the XML states. */
  getHeaderFooter(): HeaderFooter;

  /** Reads the full per-sheet view (zoom, freeze, and the
   *  display / orientation flags). The tab's visibility is `getVisibility()`. */
  getView(): SheetView;
  /** Updates the view with the keys `patch` names; an empty patch changes nothing. A freeze or split key takes its
   *  partner from the current view (`{ freezeRows: 2 }` keeps `freezeCols`), and a non-zero freeze with a non-zero
   *  split fails with `StatusCode.InvalidArgument`. Applied in a fixed order: freeze or split (each replaces the other,
   *  and a freeze change resets the pane origin), `paneTopLeft*`, `topLeft*`, the display flags, `zoomPct` (outside
   *  `[10, 400]` is rejected), `viewMode`, `rightToLeft`, `tabSelected`. The pane origin must lie past the frozen rows
   *  and columns. Every key is checked before anything is written; a failure changes nothing. A `zoomPct` outside `[10,
   *  400]` or a pane origin other than `0, 0` without panes is checked against the merged view and fails with
   *  `StatusCode.InvalidArgument`. On a chartsheet only `zoomPct` (ending `zoomToFit`) and `tabSelected` can change;
   *  any other change fails with `StatusCode.InvalidArgument`, and restating the read view is a no-op. A dialogsheet,
   *  macrosheet or other sheet fails with `StatusCode.InvalidArgument`.
   *  An unknown key (`visibility` included) throws `TypeError`. */
  updateView(patch: SheetViewPatch): void;
  /** The sheet's tab colour (`<sheetPr><tabColor>`); `null` when the tab has none. */
  getTabColor(): Color | null;
  /** Sets the tab colour; `null` removes it. */
  setTabColor(color: ColorInput | null): void;
  /** Reads the active pane's selection (active cell and ranges). */
  getSelection(): SheetSelection;
  /** Replaces the active pane's selection. In a frozen or split view the
   *  selection belongs to the pane the view is active in; other panes' are
   *  kept. */
  setSelection(selection: SheetSelectionInput): void;

  /** Reads the sheet's protection; `null` when the sheet is not protected, including a stored element that does
   *  not lock the sheet. A chartsheet's protection is read by {@link Sheet.getChartsheetProtection}. The returned
   *  object is independent of the workbook's storage. */
  getSheetProtection(): SheetProtection | null;
  /** Protects the sheet with `protection`, replacing any protection it has (an omitted key takes its
   *  {@link SheetProtectionInput} default), or with `null` removes any stored protection, including an element
   *  that does not lock the sheet (doing nothing when there is none). */
  setSheetProtection(protection: SheetProtectionInput | null): void;
  /** Merges `patch` into the sheet's protection. On an unprotected sheet the patch applies to the
   *  {@link SheetProtectionInput} defaults and protects the sheet, unless every key is omitted. */
  updateSheetProtection(patch: SheetProtectionPatch): void;
  /** Reads the protection a chartsheet's part states; `null` on a worksheet or a chartsheet that states none. A
   *  worksheet's protection is read by {@link Sheet.getSheetProtection}. The returned object is independent of the
   *  workbook's storage. */
  getChartsheetProtection(): ChartsheetProtection | null;
  /** Protects a chartsheet with `protection`, replacing the protection its part states (an omitted key takes its
   *  {@link ChartsheetProtectionInput} default). A protection cannot be removed: `null`, or a record that protects
   *  nothing (no hash, no legacy password, both `allowEdit*` `true`), does nothing on an unprotected chartsheet or
   *  one whose protection equals it, and fails with `StatusCode.InvalidArgument` on any other protected one. A
   *  worksheet's protection is set by {@link Sheet.setSheetProtection}. */
  setChartsheetProtection(protection: ChartsheetProtectionInput | null): void;

  /** Returns the column-layout overrides on the sheet in storage order. */
  listColumnOverrides(): readonly ColumnLayout[];
  /** Sets / replaces the column width override on `[first, last]`. `widthChars` is a stored width in
   *  characters with the column padding included, as `<col width>` holds it, 0 to 255; outside that (or not
   *  finite) fails with `StatusCode.InvalidArgument`. */
  setColumnWidth(first: number, last: number, widthChars: number): void;
  /** `setColumnWidth` over the A1 column span `span` (`"B"`, `"B:D"`). */
  setColumnWidth(span: string, widthChars: number): void;
  /** Sets / replaces the column hidden flag on `[first, last]`. */
  setColumnHidden(first: number, last: number, hidden: boolean): void;
  /** `setColumnHidden` over the A1 column span `span` (`"B"`, `"B:D"`). */
  setColumnHidden(span: string, hidden: boolean): void;
  /** Sets / replaces the column outline level on `[first, last]`. A level
   *  outside 0..7 (7 is the deepest Excel stores) fails with `StatusCode.InvalidArgument`. */
  setColumnOutline(first: number, last: number, level: number): void;
  /** `setColumnOutline` over the A1 column span `span` (`"B"`, `"B:D"`). */
  setColumnOutline(span: string, level: number): void;
  /** Sets / clears the column `collapsed` flag on `[first, last]`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setColumnCollapsed(first: number, last: number, collapsed: boolean): void;
  /** `setColumnCollapsed` over the A1 column span `span` (`"B"`, `"B:D"`). */
  setColumnCollapsed(span: string, collapsed: boolean): void;

  /** Returns the row-layout overrides on the sheet. */
  listRowOverrides(): readonly RowLayout[];
  /** Sets / replaces the row height on `[first, last]` as a manual height (`customHeight`), which stays put when
   *  the row's content or font changes. `heightPt` is in points, 0 to 409; outside that (or not finite) fails
   *  with `StatusCode.InvalidArgument`. */
  setRowHeight(first: number, last: number, heightPt: number): void;
  /** `setRowHeight` over the A1 row span `span` (`"3"`, `"3:5"`). */
  setRowHeight(span: string, heightPt: number): void;
  /** Stores `heightPt` (points, 0 to 409) as the cached automatic height of the rows on `[first, last]`: saved
   *  as `ht` without `customHeight`, so each row keeps following its content and font. Row style, hidden,
   *  outline and collapsed state are kept; `resetRowHeight` drops it. */
  setRowAutoHeight(first: number, last: number, heightPt: number): void;
  /** `setRowAutoHeight` over the A1 row span `span` (`"3"`, `"3:5"`). */
  setRowAutoHeight(span: string, heightPt: number): void;
  /** Sets / replaces the row hidden flag on `[first, last]`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setRowHidden(first: number, last: number, hidden: boolean): void;
  /** `setRowHidden` over the A1 row span `span` (`"3"`, `"3:5"`). */
  setRowHidden(span: string, hidden: boolean): void;
  /** Sets / replaces the row outline level on `[first, last]`. A level
   *  outside 0..7 (7 is the deepest Excel stores) fails with `StatusCode.InvalidArgument`. */
  setRowOutline(first: number, last: number, level: number): void;
  /** `setRowOutline` over the A1 row span `span` (`"3"`, `"3:5"`). */
  setRowOutline(span: string, level: number): void;
  /** Sets / clears the row `collapsed` flag on `[first, last]`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setRowCollapsed(first: number, last: number, collapsed: boolean): void;
  /** `setRowCollapsed` over the A1 row span `span` (`"3"`, `"3:5"`). */
  setRowCollapsed(span: string, collapsed: boolean): void;
  /** Resets rows `first..last` to the sheet default height by removing their height override. */
  resetRowHeight(first: number, last: number): void;
  /** `resetRowHeight` over the A1 row span `span` (`"3"`, `"3:5"`). */
  resetRowHeight(span: string): void;
  /** Resets columns `first..last` to the sheet default width by removing their width override. Hidden state,
   *  outline level and column XF are kept. */
  resetColumnWidth(first: number, last: number): void;
  /** `resetColumnWidth` over the A1 column span `span` (`"B"`, `"B:D"`). */
  resetColumnWidth(span: string): void;

  /** Reads the sheet's default column / row metrics. */
  getFormatDefaults(): SheetFormatDefaults;
  /** Updates the sheet's default column / row metrics; an omitted key keeps its value and `null` clears
   *  `defaultColumnWidthChars` / `defaultRowHeightPt`. A value outside its range or a fractional base column width
   *  fails with `StatusCode.InvalidArgument` and writes nothing.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  updateFormatDefaults(patch: SheetFormatDefaultsPatch): void;

  /** Rectangle covering the inclusive cell range, in points from the top-left of A1.
   *  Hidden rows and columns contribute zero extent. `mode` defaults to `Display`; one outside
   *  `GeometryMode` fails with `StatusCode.InvalidArgument` and a non-number throws `TypeError`. */
  getCellRectPt(range: CellRect | string, mode?: GeometryMode): RectPt;
  /** Effective column width in points under `mode` (default `Display`); zero when hidden. A `mode` outside
   *  `GeometryMode` fails with `StatusCode.InvalidArgument` and a non-number throws `TypeError`. */
  getColumnWidthPt(col: number, mode?: GeometryMode): number;
  /** `getColumnWidthPt` for the A1 column `a1` (`"B"`); a span of several columns fails with
   *  `StatusCode.InvalidArgument`. */
  getColumnWidthPt(a1: string, mode?: GeometryMode): number;
  /** Effective row height on screen in points; zero when hidden. */
  getRowHeightPt(row: number): number;
  /** `getRowHeightPt` for the A1 row `a1` (`"3"`); a span of several rows fails with `StatusCode.InvalidArgument`. */
  getRowHeightPt(a1: string): number;
  /** The character-unit to point conversion model for the workbook's Normal font under `mode` (default
   *  `Display`). A `mode` outside `GeometryMode` fails with `StatusCode.InvalidArgument` and a non-number
   *  throws `TypeError`. */
  getWidthModel(mode?: GeometryMode): WidthModel;
  /** Converts a stored column width (padding included) to points under `mode` (default `Display`), snapped to
   *  whole screen pixels (whole points under a Mac profile). A `mode` outside `GeometryMode` fails with
   *  `StatusCode.InvalidArgument`; a non-number throws `TypeError`. */
  convertColumnCharsToPt(chars: number, mode?: GeometryMode): number;
  /** Inverse of `convertColumnCharsToPt`: the stored width Excel writes for a column of `pt`, under `mode`
   *  (default `Display`). A `mode` outside `GeometryMode` fails with `StatusCode.InvalidArgument`; a non-number
   *  throws `TypeError`. */
  convertColumnPtToChars(pt: number, mode?: GeometryMode): number;

  /** The format the cell at `(row, col)` shows: number format, font, fill, border, alignment and protection of
   *  its effective XF (cell, then row, then column, then the default). Conditional formatting is not applied. */
  getCellFormat(row: number, col: number): CellFormat;
  /** `getCellFormat` at the A1 address `a1`. */
  getCellFormat(a1: string): CellFormat;
  /** Merges `patch` into the format of every cell of `range` and keeps every key it omits; `null` clears a key
   *  the read record reports as nullable. `ws.getCellFormat(cell)` passes as the patch and copies that format. A whole-column,
   *  whole-row or whole-sheet range (`B:B`, `3:3`, `A:XFD`) formats the column, row or sheet, so cells entered
   *  there later take the format too. Equal formats share one style record. Every argument is checked before
   *  anything is written; the sheet changes in one step at the end, but an engine failure on the way can leave
   *  unused style records behind (`Workbook.ooxml.listCellXfs()`). Fails with `StatusCode.InvalidArgument` for an empty
   *  `numberFormat`, a new `numberFormat` Excel does not accept (see `Workbook.ooxml.addNumberFormat`), an enum
   *  value outside its table, `indent` outside 0..255, or `textRotation` outside 0..180 and 255 unless every cell of
   *  the range holds it, and with `StatusCode.PreconditionFailed` for a number format
   *  `Workbook.ooxml.addNumberFormat` refuses at a full table.
   *
   *  @example
   *  ```ts
   *  ws.updateCellFormat('A1:C1', { font: { bold: true }, numberFormat: '#,##0.00' });
   *  ``` */
  updateCellFormat(range: CellRect | string, patch: CellFormatPatch): void;

  /** Adds a merge range to the sheet and returns it as stored. Covered cells keep their values and stay writable;
   *  clear them first to match Excel's Merge. A range that intersects an existing merge (an identical one included)
   *  fails with `StatusCode.AlreadyExists`; one that intersects a table, pivot table, array formula or data table
   *  fails with `StatusCode.PreconditionFailed`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addMerge(range: CellRect | string): CellRect;
  /** Removes every merge that overlaps `range` (inclusive); `StatusCode.NotFound` when nothing overlaps.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeMerge(range: CellRect | string): void;
  /** Drops every merge on the sheet.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearMerges(): void;
  /** Returns every merge range on the sheet as a JS array. */
  listMerges(): readonly CellRect[];
  /** The cells on this sheet that sit in an unresolved circular reference, in row-major order; a sheet with no
   *  unresolved cycle gives an empty list. Under automatic calculation the read recalculates first; under iterative
   *  calculation no cell is listed. Read it when the list is shown, not on every render. */
  listCircularReferences(): readonly CellAddress[];
  /** Returns the merge ranges on the sheet that intersect `range`, in storage order. */
  getMergesInRange(range: CellRect | string): readonly CellRect[];

  /** Returns the cell comment at `(row, col)`; `null` when none is anchored there. The `*Comment` family is Excel
   *  365's Notes (legacy comments); Excel's comments are the `*ThreadedComment` family. */
  getComment(row: number, col: number): Comment | null;
  /** `getComment` at the A1 address `a1`. */
  getComment(a1: string): Comment | null;
  /** Returns every comment on the sheet (notes), including comments anchored on
   *  cells that carry no value. */
  listComments(): readonly SheetComment[];
  /** Sets / replaces the cell comment (an Excel note), or with `null` removes it (doing nothing when there is
   *  none); an empty `text` writes a note with no text. Fails with `StatusCode.AlreadyExists` when the cell holds a
   *  threaded comment: a cell carries a note or a thread, never both. */
  setComment(row: number, col: number, comment: CommentInput | null): void;
  /** `setComment` at the A1 address `a1`. */
  setComment(a1: string, comment: CommentInput | null): void;
  /** Whether the note at `(row, col)` is shown without hovering; `null` when no note is anchored there. */
  getCommentVisible(row: number, col: number): boolean | null;
  /** `getCommentVisible` at the A1 address `a1`. */
  getCommentVisible(a1: string): boolean | null;
  /** Shows or hides the note at `(row, col)`; its box geometry is kept. */
  setCommentVisible(row: number, col: number, visible: boolean): void;
  /** `setCommentVisible` at the A1 address `a1`. */
  setCommentVisible(a1: string, visible: boolean): void;

  /** Returns the picture the cell at `(row, col)` holds (Excel's Place in Cell), or `null` when it holds none.
   *  Reports a picture a formula produced or a spill member holds as well as a placed one. */
  getCellPicture(row: number, col: number): CellPicture | null;
  /** `getCellPicture` at the A1 address `a1`. */
  getCellPicture(a1: string): CellPicture | null;
  /** Places `picture` in the cell as a write of a picture value (a formula in the cell is replaced), or with `null`
   *  removes a picture placed in the cell and empties the cell (doing nothing when it holds none, or when a formula or
   *  spill produces it). PNG and JPEG are stored as given;
   *  fails with `StatusCode.IoImageUnsupported` for empty or any other image data, `StatusCode.SecurityResourceLimit`
   *  when `bytes` is longer than 32 MiB, `StatusCode.IoFeatureNotWritable` when the workbook keeps its rich values as
   *  stored, which cannot take a new picture. A formula that reads the cell returns the picture (`ValueKind.Picture`).
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCellPicture(row: number, col: number, picture: CellPictureInput | null): void;
  /** `setCellPicture` at the A1 address `a1`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCellPicture(a1: string, picture: CellPictureInput | null): void;
  /** Lists the sheet's protected ranges; a range's position, or its name, is the `protectedRange` argument of the other
   *  protected-range methods. */
  listProtectedRanges(): readonly ProtectedRange[];
  /** Reads the protected range `protectedRange`; `null` when the sheet has none. A file can hold ranges that share one
   *  name; a position addresses that range even when names repeat, and a name names the first match in list order. */
  getProtectedRange(protectedRange: ProtectedRangeRef): ProtectedRange | null;
  /** Appends a protected range and returns its name. `name` must be 1..255 UTF-16 units (`StatusCode.InvalidArgument`) and unique
   *  on the sheet (`StatusCode.AlreadyExists`); `ranges` must hold at least one rectangle. More than 8191 ranges fail with
   *  `StatusCode.InvalidArgument`; above 16384 the call fails with `StatusCode.SecurityResourceLimit`. */
  addProtectedRange(input: ProtectedRangeInput): string;
  /** Updates the protected range `protectedRange` with the keys `patch` names; the others keep their value.
   *  Leaving `ranges` out keeps the stored ranges. See {@link ProtectedRangePatch}. A `name` outside 1..255 UTF-16 units or more than 8191 ranges fail with
   *  `StatusCode.InvalidArgument`; above 16384 ranges the call fails with `StatusCode.SecurityResourceLimit`. A `name`
   *  that changes the range's name to one another range has fails with `StatusCode.AlreadyExists`. A position
   *  addresses that range even when names repeat; a name names the first match in list order. */
  updateProtectedRange(protectedRange: ProtectedRangeRef, patch: ProtectedRangePatch): void;
  /** Removes the protected range `protectedRange`. A position addresses that range even when names repeat; a name
   *  names the first match in list order. */
  removeProtectedRange(protectedRange: ProtectedRangeRef): void;

  /** Sets the hyperlink covering exactly `link.range`: a link on that same range is replaced in place, otherwise
   *  `link` is appended. Links on other ranges are kept, overlapping ones included. For an in-workbook link, pass a
   *  `null` `target` and the A1 destination as `location`. `display` is the hyperlink's stored display attribute.
   *  An empty top-left cell of `link.range` receives `link.display`, else the normalised address
   *  (`<address> - <fragment>` when a fragment was split off), else `link.location` as text; a cell that holds a
   *  value keeps it.
   *  An http, https or ftp target without userinfo is stored the way Excel stores it: scheme and host lowercased, an
   *  empty path becomes `/`, percent-escapes of unreserved characters decoded, and a `#fragment` split off into
   *  `location` (a given `location` is kept). A mailto: target has only its scheme lowercased. A local path is held
   *  absolute: an absolute POSIX path becomes a `file:///` URL, a drive path `file:///C:/...` and a UNC path
   *  `file:////server/share/...`, each with a `#fragment` split off into `location` as for a URL; a POSIX path
   *  holding `%` stays a plain path with only `%20` decoded to a space; a relative path is resolved against the folder
   *  of {@link Workbook.getLocation} when one is set (a `..` above the root keeps it as written). Any other target is
   *  stored as written. With no `display`, a top-left cell that holds other text gets the stored target as `display`,
   *  and a location-only link gets its location. A saved file writes a local target relative to the location's folder
   *  when the two share at least one folder (compared case-sensitively), with that relative text as the saved
   *  `display` (followed by ` - <location>` when there is one) unless the link has its own; a stray `%` in a plain path
   *  (one not starting a `%XX` escape) is written `%25`. A space in an external target is written as `%20` in a saved file.
   *  Every cell of the range takes Excel's Hyperlink cell style: its font
   *  is replaced (Normal font, underlined, theme colour 10) and fill, number format, border, alignment and
   *  protection are kept; blank and merged-away cells are formatted too, and a whole-column range formats the
   *  column. Text for the top-left cell over 32,767 characters fails with `StatusCode.InvalidArgument`; a range over
   *  134,217,728 cells that is not a whole column or row fails with `StatusCode.SecurityResourceLimit` (the engine's
   *  own ceiling, not an Excel limit). Either refusal changes nothing.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  After the edit, calculation runs only if the link writes a cell value. */
  setHyperlink(link: HyperlinkInput): void;
  /** Reads the earliest-added hyperlink whose range contains the cell `(row, col)`; `null` when none does. */
  getHyperlink(row: number, col: number): Hyperlink | null;
  /** `getHyperlink` at the A1 address `a1`. */
  getHyperlink(a1: string): Hyperlink | null;
  /** Returns every hyperlink on the sheet in the order they were added (file order after a load); a link's place in
   *  this list is its `hyperlinkIndex` for `insertHyperlinkAt` and `removeHyperlinkAt`. */
  listHyperlinks(): readonly Hyperlink[];
  /** Inserts `link` at position `hyperlinkIndex` of the list `listHyperlinks()` returns. Nothing is replaced: a
   *  link on the same range is kept (unlike `setHyperlink`). `hyperlinkIndex` equal to the count appends; above it
   *  fails with `StatusCode.IndexOutOfRange` and changes nothing. A missing `link.range` is a `TypeError`. Edits
   *  the list only: no cell values or formats are written or reset, and the target is stored verbatim, without the
   *  normalisation `setHyperlink` applies, so a caller undoing {@link Sheet.removeHyperlink} restores the cell
   *  formats itself. Pairs with {@link Sheet.removeHyperlinkAt} for a lossless undo. */
  insertHyperlinkAt(hyperlinkIndex: number, link: HyperlinkInput): void;
  /** Removes every hyperlink whose range intersects `range` (inclusive), each one whole; `StatusCode.NotFound` when
   *  none does. Resets every cell of each removed hyperlink's range to the default format, including cells another
   *  remaining hyperlink still covers; values stay. Formatting added before or after the link is lost. Fails with
   *  `StatusCode.SecurityResourceLimit`, nothing removed, when a removed link covers more than 134,217,728 cells and
   *  is not a whole column or row; {@link Sheet.removeHyperlinkAt} removes such a link without touching formats. */
  removeHyperlink(range: CellRect | string): void;
  /** Removes the hyperlink at position `hyperlinkIndex` of the list `listHyperlinks()` returns. A position at or
   *  above the count fails with `StatusCode.IndexOutOfRange`. Edits the list only: no cell values or formats are
   *  written or reset, so a caller undoing {@link Sheet.removeHyperlink} restores the cell formats itself. */
  removeHyperlinkAt(hyperlinkIndex: number): void;
  /** Drops every hyperlink on the sheet. Resets every cell of each removed hyperlink's range to the default format,
   *  including cells another remaining hyperlink still covers; values stay. Formatting added before or after the
   *  link is lost. Fails with `StatusCode.SecurityResourceLimit`, nothing removed, when a removed link covers more than
   *  134,217,728 cells and is not a whole column or row; {@link Sheet.removeHyperlinkAt} removes such a link without
   *  touching formats.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearHyperlinks(): void;
  /** Lists the sheet's data-validation rules; a rule's place in this list is its position, its `id` the stable key. */
  listValidations(): readonly DataValidation[];
  /** Reads the rule `validation`; `null` when the sheet has none. */
  getValidation(validation: ValidationRef): DataValidation | null;
  /** Appends a data-validation rule to the sheet. A non-empty `formula1` / `formula2`
   *  that does not parse fails with a parser status (1000-1014; `FormulonError.parseError` gives the position).
   *  Returns the new rule's id; an `id` on `validation` is ignored. More than 16384 ranges fail with `StatusCode.SecurityResourceLimit`. */
  addValidation(validation: DataValidationInput): ValidationId;
  /** Updates the rule `validation` with the keys `patch` names; see {@link DataValidationPatch}. A formula that does
   *  not parse fails with a parser status and the rule is unchanged. More than 16384 ranges fail with `StatusCode.SecurityResourceLimit`. */
  updateValidation(validation: ValidationRef, patch: DataValidationPatch): void;
  /** Removes the validation rule `validation`. */
  removeValidation(validation: ValidationRef): void;
  /** Drops every validation rule on the sheet. */
  clearValidations(): void;
  /** Lists the sheet's conditional-format rules in flattened order: its blocks in model order, each block's rules
   *  in turn. A load leaves the blocks in the order Excel gives them on open, by position, and a save writes that
   *  order. A rule's position, or its id, is the `cfRule` argument of `removeCfRule`. */
  listCfRules(): readonly ConditionalFormat[];
  /** Reads the CF rule `cfRule`; `null` when the sheet has none. A file can hold rules that share one id; an id names the first of them in list order, and a later one is addressed by its position. */
  getCfRule(cfRule: CfRuleRef): ConditionalFormat | null;
  /** Appends a new single-rule `<conditionalFormatting>` block to
   *  the sheet, including visual rules when their payload object is supplied.
   *  The result is the id the rule is stored under (a {@link CfRuleId}); it stays valid while the rule exists.
   *  A non-empty `formula1` / `formula2` that does not parse fails with its parser status and
   *  `FormulonError.parseError`. `id` is a brace-wrapped GUID
   *  (`{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`, hex digits in either case), stored upper case; omitted, the engine
   *  generates one; an id already used on the sheet fails with `StatusCode.AlreadyExists`; an empty string or
   *  anything else fails with `StatusCode.InvalidArgument`. More than 16384 ranges fail
   *  with `StatusCode.SecurityResourceLimit`. */
  addCfRule(rule: ConditionalFormatInput): CfRuleId;
  /** Adds back a rule `listCfRules` returned: as it is to another sheet, or to the same sheet with `id` cleared (the
   *  sheet refuses its held id with `StatusCode.AlreadyExists`). More than 16384 ranges fail with
   *  `StatusCode.SecurityResourceLimit`. */
  addCfRule(rule: ConditionalFormat): CfRuleId;
  /** Updates the CF rule `cfRule` with the keys `patch` names; see {@link ConditionalFormatPatch}. A key equal to the
   *  rule's current value changes nothing, so a rule `getCfRule` read passes back unchanged. More than 16384 ranges fail with `StatusCode.SecurityResourceLimit`. A file can hold rules that share one id; an id names the first of them in list order, and a later one is addressed by its position. */
  updateCfRule(cfRule: CfRuleRef, patch: ConditionalFormatPatch): void;
  /** Removes the CF rule `cfRule`. When the containing block becomes empty it is removed too. A file can hold rules that share one id; an id names the first of them in list order, and a later one is addressed by its position. */
  removeCfRule(cfRule: CfRuleRef): void;
  /** Gives the CF rule `cfRule` the priority `priority`; every other rule whose priority is `priority` or more,
   *  one a loaded file keeps outside the model included, moves up by one. Rules that tie at or above `priority`
   *  shift together and keep their order; the rule takes `priority` even when it already held it, and the
   *  other rules at or above `priority` still move up by one. Its old priority is not renumbered, and a
   *  `priority` above the current maximum shifts nothing. After `addCfRule`, `priority` 1 puts
   *  the new rule first, as Excel's Manage Rules dialog does. A `priority` below 1, or a shift past
   *  2147483647, fails with `StatusCode.InvalidArgument`; a retained rule that cannot be read or shifted fails with
   *  `StatusCode.PreconditionFailed`. Nothing changes on a failure. */
  setCfRulePriority(cfRule: CfRuleRef, priority: number): void;
  /** Drops every CF block on the sheet. */
  clearCfRules(): void;

  /** Returns the cells that `(row, col)` directly reads
   *  (1-step precedents) when `depth <= 1`, or every cell reached
   *  within `depth` BFS steps otherwise (default 1). `depth` is capped at 32 to
   *  avoid runaway expansion in cyclic graphs. An invalid row or
   *  column throws `FormulonError`. */
  getPrecedents(row: number, col: number, depth?: number): readonly CellNode[];
  /** `getPrecedents` at the A1 address `a1`. */
  getPrecedents(a1: string, depth?: number): readonly CellNode[];
  /** Returns the cells that read `(row, col)` directly
   *  (1-step dependents). Same depth semantics as `getPrecedents`. */
  getDependents(row: number, col: number, depth?: number): readonly CellNode[];
  /** `getDependents` at the A1 address `a1`. */
  getDependents(a1: string, depth?: number): readonly CellNode[];

  /** Returns dynamic-array spill info for `(row, col)`.
   *  When the cell is part of a spill region (anchor or phantom), `range` is the region; the per-cell values
   *  are read via `getValue`, which is already spill-aware. A blocked formula anchor reads `blocked: true` with
   *  the rectangle it attempted, clipped to the grid, and its `cause`. A PivotTable report's anchor (see
   *  {@link Pivot}) reads what `Pivot.getSpill()` returns; the report's other cells are ordinary cells. `null`
   *  when the cell is none of these, and on every cell of a legacy array block, which is not a spill. */
  getSpill(row: number, col: number): Spill | null;
  /** `getSpill` at the A1 address `a1`. */
  getSpill(a1: string): Spill | null;

  /** Returns the legacy array (CSE, `<f t="array">`) formula covering `(row, col)`, the same
   *  value for every cell of the block; `null` outside any block. A dynamic-array
   *  spill is not a legacy array formula; read that through `getSpill`. */
  getArrayFormula(row: number, col: number): ArrayFormula | null;
  /** `getArrayFormula` at the A1 address `a1`. */
  getArrayFormula(a1: string): ArrayFormula | null;

  /** Enters `arrayFormula.formula` as one legacy array formula over `arrayFormula.range`, whose top-left cell
   *  anchors it; a
   *  1 x 1 block is allowed. Every cell of the rectangle loses its value and formula
   *  (styles are kept) and the next recalc distributes the result, filling `#N/A` where a smaller
   *  result cannot reach. Refused, changing nothing, when the rectangle partially overlaps another
   *  array (one wholly inside is replaced), intersects a merged area, a data table or a PivotTable,
   *  or, for more than one cell, a table. Writing a value, blank or formula to a block's top-left
   *  cell replaces the whole block, which is how a block is cleared; a write to any other cell of
   *  a block is refused. A block of more than 10,000,000 cells fails with `StatusCode.SecurityResourceLimit`.
   *  Unlike `setFormula`, it never sets a number format. A 1 x 1 block grows a table as `setValue` does. Entered into a
   *  table's data cell, one in a column the growth adds included, whose column has no calculated formula and whose
   *  other data cells are all blank, it fills the column: the formula, moved to the first data row, becomes the
   *  column's calculated formula (`TableColumn.calculatedFormula`), kept as an array formula, and every other data cell
   *  takes it moved to its row as a 1 x 1 block. Otherwise only its cell changes. A larger block never grows a table.
   *  The top-left cell of the range decides for the whole range: when its number format is a text format (see
   *  `setFormula`), every cell receives the formula as text, with a leading `=` and unparsed, and no array formula is
   *  entered (text above 32,767 UTF-16 units fails with `StatusCode.InvalidArgument`); otherwise an array formula is
   *  entered, even over text-formatted cells.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setArrayFormula(arrayFormula: ArrayFormulaInput): void;
}
