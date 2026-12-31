/** One element of `WorkbookOoxml.listNumberFormats()`: a number format the workbook declares in `<numFmts>`. */
export interface NumberFormat {
  /** The number format id. */
  readonly numFmtId: number;
  /** The number format code, as `getNumberFormat` reads it. */
  readonly numberFormat: string;
}

/** The OOXML-level layer of a workbook, `Workbook.ooxml`: the style record tables (cell XFs, fonts, fills,
 *  borders, number formats, differential formats, `<cellStyleXfs>` records) and the parts carried through
 *  unchanged. The named styles themselves (`<cellStyle>`) are on `Workbook`.
 *  Most code formats cells with `Sheet.updateCellFormat` and never needs it. */
export interface WorkbookOoxml {
  /** Returns the resolved XF record at `xfIndex`. */
  getCellXf(xfIndex: number): CellXf;
  /** Returns the font record at `fontIndex`, including its Color selector. */
  getFont(fontIndex: number): Font;
  /** Returns the fill record at `fillIndex`, including its Color selectors. */
  getFill(fillIndex: number): Fill;
  /** Returns the border record at `borderIndex`, including its Color selectors. */
  getBorder(borderIndex: number): Border;
  /** Returns the number format code for `numFmtId` as a cell's number format reads back; `null` when no format maps to
   *  it. A built-in id with no record reads as Excel's NumberFormat reads it under the workbook profile, not as the
   *  profile renders it: id 14 reads `m/d/yy` under en-US and ja-JP alike and renders as `yyyy/m/d` under ja-JP. A code
   *  entered through the API reads back as entered for the life of the workbook, also where entry changes what renders
   *  and saves: a bare `$` or a quoted `"$"` is the locale currency, so `$0` entered under ja-JP reads `$0` while it
   *  renders and saves as `"¥"0`. An entered code that takes a built-in id reads as that id's code. A code a file holds
   *  reads as the file stores it, with its literals escaped as Excel writes them (`d,` is `d\,`, `$0` is `"¥"0` under
   *  ja-JP), except a record on a built-in id whose code is the one the profile's locale renders that id with, which
   *  reads as the id's code, as Excel reads it (a file saved by Excel under ja-JP with id 5 holding the locale's code
   *  reads `$#,##0_);($#,##0)`). The code a built-in id reads as renders through {@link Workbook.formatValue} as a cell
   *  on that id shows. */
  getNumberFormat(numFmtId: number): string | null;
  /** Lists the workbook's declared `<numFmts>` entries (custom ids and stored overrides) in ascending `numFmtId`;
   *  a built-in id without a stored code is not listed. */
  listNumberFormats(): readonly NumberFormat[];
  /** Returns the differential-format record referenced by CF `dxfIndex`. */
  getDxf(dxfIndex: number): Dxf;

  /** Adds a font (deduplicating against existing entries) and returns
   *  the resolved index. A size outside 1 to 409 points fails with `StatusCode.InvalidArgument`. */
  addFont(record: FontInput): number;
  /** Overwrites the font at `fontIndex` in place. Every `<xf>` naming that
   *  index restyles at once, so this is a bulk change rather than a local
   *  edit; `addFont` is the way to introduce a new appearance. The index
   *  must already exist (`StatusCode.IndexOutOfRange`) -- the table does not auto-grow; a size outside 1 to 409
   *  points fails with `StatusCode.InvalidArgument`. */
  setFont(fontIndex: number, record: FontInput): void;
  /** Adds a fill (deduplicating against existing entries). More than 1024 gradient stops fail with
   *  `StatusCode.SecurityResourceLimit`. */
  addFill(record: FillInput): number;
  /** Overwrites the fill at `fillIndex` in place, restyling every `<xf>` that names it; the {@link Fill} `getFill`
   *  returns passes as is. An index past the end fails with `StatusCode.IndexOutOfRange`, more than 1024 gradient stops with
   *  `StatusCode.SecurityResourceLimit`. */
  setFill(fillIndex: number, record: FillInput): void;
  /** Adds a border (deduplicating against existing entries). */
  addBorder(record: BorderInput): number;
  /** Overwrites the border at `borderIndex` in place, restyling every `<xf>` that names it; the {@link Border}
   *  `getBorder` returns passes as is. An index past the end fails with `StatusCode.IndexOutOfRange`. */
  setBorder(borderIndex: number, record: BorderInput): void;
  /** Adds a number format code and returns its id. The code is read as Excel reads one typed in the workbook's locale:
   *  each bare literal Excel narrows there becomes its ASCII or half-width form (under ja-JP `0、` reads as `0,`, `0％`
   *  as id 9, and `￥` as `\`), and a bare `$` or `＄`, or a quoted `"$"` or `"＄"`, is the locale currency, which reads
   *  back as a bare `$` and renders and saves as the quoted locale symbol (`"¥"0` under ja-JP). A built-in id with no
   *  record that Excel reads as that code (lowest id first) wins: the en-US code for ids 0-22 and 37-49 in every
   *  locale, and the locale's own codes for its ids; then an existing record whose read-back code and rendered code
   *  each equal, or save alike with, the code's (under ja-JP `$0`, a held `"¥"0` and a held `\$0` are three ids); else
   *  a custom code is appended at `max(existing_custom_id, 163) + 1`. A locale's rendering of an id never selects it:
   *  `m/d/yy` is id 14 in every locale, and under ja-JP `yyyy/m/d` is a custom format, as is the ECMA-376 spelling
   *  `mm-dd-yy` everywhere. `getNumberFormat(addNumberFormat(x))` returns `x` for a code with no narrowed character and
   *  no quoted or full-width currency sign, unless it takes a built-in id, which reads as that id's code, or the
   *  workbook holds a code that saves alike; its record is returned, and it reads as it stands. A workbook already
   *  holding 206 custom formats, as many as Excel takes, refuses a new one with `StatusCode.PreconditionFailed`; a
   *  built-in or registered code still resolves. A new code Excel does not accept when typed into a cell in the
   *  workbook's profile, such as a section mixing a date or time token with a number token, fails with
   *  `StatusCode.InvalidArgument`; a code whose reading the workbook already holds still resolves. A held code that
   *  reads differently when typed is judged by its reading: under ja-JP a typed `0￥` reads as `0\` and is refused even
   *  where the workbook holds a file-written `0￥`. The id is valid for the life of the workbook; a save may renumber
   *  the custom formats a file supplied, and every record using one follows. A code a file holds is kept, even one this
   *  call refuses as new; Excel itself asks to repair a workbook that holds such a code when it opens it. */
  addNumberFormat(numberFormat: string): number;
  /** Adds an `<xf>` record (deduplicating against existing entries).
   *  A font / fill / border index past its table fails with `StatusCode.IndexOutOfRange` and an unregistered
   *  `numFmtId` with `StatusCode.InvalidArgument`, rather than auto-growing the parallel tables. */
  addCellXf(record: CellXfInput): number;
  /** Overwrites the `<xf>` at `xfIndex` in place; the {@link CellXf} `getCellXf` returns passes as is. An index past
   *  the end and a font / fill / border index past its table fail with `StatusCode.IndexOutOfRange`, an
   *  unregistered `numFmtId` with `StatusCode.InvalidArgument`. A `textRotation` of 181 to 254, which a file can
   *  store, is taken when it equals the replaced record's. */
  setCellXf(xfIndex: number, record: CellXfInput): void;
  /** Adds a `<dxf> differential-format record for conditional formats and returns its `dxfIndex`. More than 1024 gradient stops in its
   *  fill fail with `StatusCode.SecurityResourceLimit`. A dxf no reference uses is not saved; indices are stable only
   *  within the live workbook. A number format `addNumberFormat` refuses fails here the same way. */
  addDxf(input: DxfInput): number;
  /** Overwrites the `<dxf>` at `dxfIndex` in place; the {@link Dxf} `getDxf` returns passes as is. An index past the
   *  end fails with `StatusCode.IndexOutOfRange`, more than 1024 gradient stops in its fill with
   *  `StatusCode.SecurityResourceLimit`. A number format `addNumberFormat` refuses fails here the same way. */
  setDxf(dxfIndex: number, input: DxfInput): void;

  /** Lists the font records; a record's position is its font index. */
  listFonts(): readonly Font[];
  /** Lists the fill records; a record's position is its fill index. */
  listFills(): readonly Fill[];
  /** Lists the border records; a record's position is its border index. */
  listBorders(): readonly Border[];
  /** Lists the resolved `<xf>` records; a record's position is its XF index. */
  listCellXfs(): readonly CellXf[];
  /** Lists the `<dxf>` records; a record's position is the CF `dxfIndex` naming it. */
  listDxfs(): readonly Dxf[];

  /** Lists the `<cellStyleXfs>` records — the named-style xf table referenced by `CellStyle.styleXfIndex`,
   *  independent of the per-cell `cellXfs` table; a record's position is its `cellStyleXfIndex`. */
  listCellStyleXfs(): readonly CellXf[];
  /** Returns the named-style xf record at `cellStyleXfIndex`. Output shape mirrors
   *  `getCellXf`. */
  getCellStyleXf(cellStyleXfIndex: number): CellXf;
  /** Appends (deduplicating) a named-style xf and returns its
   *  `<cellStyleXfs>` index, which is what `Workbook.setCellStyle` and
   *  `CellXf.styleXfIndex` reference. */
  addCellStyleXf(record: CellXfInput): number;
  /** Overwrites the named-style xf at `cellStyleXfIndex` in place; the {@link CellXf} `getCellStyleXf` returns
   *  passes as is. When the record changes the slot, every built-in style naming it gets `customBuiltin`. An index
   *  past the end fails with `StatusCode.IndexOutOfRange`, an invalid record with `StatusCode.InvalidArgument`. A
   *  `textRotation` of 181 to 254, which a file can store, is taken when it equals the replaced record's. */
  setCellStyleXf(cellStyleXfIndex: number, record: CellXfInput): void;

  /** Lists the paths of the parts the reader keeps as stored without modelling them. The original of a modelled
   *  part (an `.xlsb` styles part, or the parts of a PivotTable read into the model) is not listed. */
  listPassthroughs(): readonly string[];
  /** Reports whether an unmodelled part sits at `path` (no leading `/`), as `listPassthroughs()` lists it. */
  hasPassthrough(path: string): boolean;
}

/** The OOXML-level layer of a sheet, `Sheet.ooxml`: the cell, row and column XF indices, the range-XF remap,
 *  snapshot and restore that work on them, the effective style, and the raw XML of the worksheet elements the
 *  typed setters cover. Most code uses `Sheet.updateCellFormat`, which takes whole columns (`'B:B'`) and rows
 *  (`'3:3'`) too. */
export interface SheetOoxml {
  /** The cell XF index the columns of `col` carry (`setColumnXfIndex`); `null` when the column has none. */
  getColumnXfIndex(col: number): number | null;
  /** `getColumnXfIndex` for the A1 column `a1` (`"B"`); a span of several columns fails with
   *  `StatusCode.InvalidArgument`. */
  getColumnXfIndex(a1: string): number | null;
  /** The cell XF index row `row` makes effective (OOXML `customFormat="1"`, `setRowXfIndex`); `null` when
   *  the row has none. After a save that writes this row as a row format of XF 0, this reports no format until
   *  the workbook is reloaded, although the saved file records XF 0. */
  getRowXfIndex(row: number): number | null;
  /** `getRowXfIndex` for the A1 row `a1` (`"3"`); a span of several rows fails with `StatusCode.InvalidArgument`. */
  getRowXfIndex(a1: string): number | null;

  /** OOXML fragment for round trips; normally use `getAutoFilter`. Reads the complete worksheet-level
   *  `<autoFilter>` element; `null` when the sheet has no AutoFilter definition. */
  getAutoFilterXml(): string | null;
  /** OOXML fragment for round trips; normally use `setAutoFilter`. Replaces the worksheet-level `<autoFilter>`
   *  element; `null` clears it, and `""` fails with `StatusCode.InvalidArgument`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in Excel's unprefixed
   *  spelling; a root in another namespace fails with `StatusCode.InvalidArgument`. The fragment is kept as a
   *  reader would load it; only `setAutoFilter` refuses a filter Excel refuses to open. */
  setAutoFilterXml(xml: string | null): void;

  /** OOXML fragment for round trips; normally use `getPageSetup`. Reads the worksheet's `<pageSetup>` element;
   *  `null` when absent. */
  getPageSetupXml(): string | null;
  /** OOXML fragment for round trips; normally use `updatePageSetup`. Replaces `<pageSetup>`; `null` removes it and
   *  restores the defaults, and `""` fails with `StatusCode.InvalidArgument`. A fragment carrying `r:id` is rejected unless the sheet already has a
   *  printerSettings part, since the reference would otherwise dangle. A fragment over 4 KiB fails with `StatusCode.SecurityResourceLimit`. Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in Excel's unprefixed
   *  spelling; a root in another namespace fails with `StatusCode.InvalidArgument`. */
  setPageSetupXml(xml: string | null): void;
  /** OOXML fragment for round trips; normally use `getPageMargins`. Reads the worksheet's `<pageMargins>`
   *  element; `null` when absent. */
  getPageMarginsXml(): string | null;
  /** OOXML fragment for round trips; normally use `updatePageMargins`. Replaces `<pageMargins>`; `null` removes it, and `""` fails with
   *  `StatusCode.InvalidArgument`. A fragment over 4 KiB fails with `StatusCode.SecurityResourceLimit`. Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in Excel's unprefixed
   *  spelling; a root in another namespace fails with `StatusCode.InvalidArgument`. */
  setPageMarginsXml(xml: string | null): void;
  /** OOXML fragment for round trips; normally use `getPrintOptions`. Reads the worksheet's `<printOptions>`
   *  element; `null` when absent. */
  getPrintOptionsXml(): string | null;
  /** OOXML fragment for round trips; normally use `updatePrintOptions`. Replaces `<printOptions>`; `null` removes it, and `""` fails with
   *  `StatusCode.InvalidArgument`. A fragment over 4 KiB fails with `StatusCode.SecurityResourceLimit`. Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in Excel's unprefixed
   *  spelling; a root in another namespace fails with `StatusCode.InvalidArgument`. */
  setPrintOptionsXml(xml: string | null): void;
  /** OOXML fragment for round trips; normally use `getHeaderFooter`. Reads the worksheet's `<headerFooter>`
   *  element; `null` when absent. */
  getHeaderFooterXml(): string | null;
  /** OOXML fragment for round trips; normally use `updateHeaderFooter`. Replaces `<headerFooter>`; `null` removes it, and `""` fails with
   *  `StatusCode.InvalidArgument`. Header codes live in XML element text, so a hand-built fragment writes them escaped
   *  (`<oddHeader>&amp;C...</oddHeader>`); `updateHeaderFooter` takes the decoded text instead. A fragment over 64 KiB fails with `StatusCode.SecurityResourceLimit`. Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in Excel's unprefixed
   *  spelling; a root in another namespace fails with `StatusCode.InvalidArgument`. A section whose decoded text is over 255 UTF-16 code units and
   *  differs from the held text fails with `StatusCode.InvalidArgument`. */
  setHeaderFooterXml(xml: string | null): void;
  /** OOXML fragment for round trips; normally use `getPageSetup`, which reads its `fitToPage`. Reads the
   *  worksheet's `<sheetPr>` element; `null` when absent. It also carries the tab colour and VBA code name. */
  getSheetPrXml(): string | null;
  /** OOXML fragment for round trips; normally use `updatePageSetup`, which writes its `fitToPage`. Replaces
   *  `<sheetPr>`; `null` removes it, and `""` fails with `StatusCode.InvalidArgument`. A fragment over 8 KiB fails with `StatusCode.SecurityResourceLimit`.
   *  On a chartsheet the `<sheetPr published codeName>` attributes and the `<tabColor>` child take effect, and any other
   *  attribute or child fails with `StatusCode.InvalidArgument`, naming it. Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in Excel's unprefixed
   *  spelling; a root in another namespace fails with `StatusCode.InvalidArgument`. */
  setSheetPrXml(xml: string | null): void;
  /** Sets / replaces the cell XF on `[first, last]`; index 0 is the default XF. A value later entered into an unstyled
   *  cell of the span takes this XF, unless its row has one. An index not below `Workbook.ooxml.listCellXfs().length`
   *  fails with `StatusCode.IndexOutOfRange`. */
  setColumnXfIndex(first: number, last: number, xfIndex: number): void;
  /** `setColumnXfIndex` over the A1 column span `span` (`"B"`, `"B:D"`). */
  setColumnXfIndex(span: string, xfIndex: number): void;
  /** Resets columns `[first, last]` to the default XF by removing their cell XF, retaining other column
   *  attributes. */
  resetColumnXfIndex(first: number, last: number): void;
  /** `resetColumnXfIndex` over the A1 column span `span` (`"B"`, `"B:D"`). */
  resetColumnXfIndex(span: string): void;
  /** Sets / replaces the cell XF of the inclusive row span `first..last`; index 0 is the default XF. A value later
   *  entered into an unstyled cell of a covered row takes this XF. An index not below
   *  `Workbook.ooxml.listCellXfs().length` fails with `StatusCode.IndexOutOfRange`. Nothing changes when it throws. */
  setRowXfIndex(first: number, last: number, xfIndex: number): void;
  /** `setRowXfIndex` over the A1 row span `span` (`"3"`, `"3:5"`). */
  setRowXfIndex(span: string, xfIndex: number): void;
  /** Resets rows `first..last` to the default XF by removing their cell XF, retaining other row attributes. */
  resetRowXfIndex(first: number, last: number): void;
  /** `resetRowXfIndex` over the A1 row span `span` (`"3"`, `"3:5"`). */
  resetRowXfIndex(span: string): void;
  /**
   * Lists, ascending, every cell-XF index some cell of the selection resolves to: the XFs of
   * cells that carry their own, then the row, column or default (0) style of the rest. `range`
   * is a selection: all rows make it a column
   * selection, all columns a row selection, both the whole sheet.
   *
   * First step of an attribute-only change (say the font size) over a selection, the way
   * Excel applies it to a row, column, range or the whole sheet: read the bases here, build
   * each one's patched XF with `Workbook.ooxml.addFont` / `addCellXf`, then apply the pairs with
   * `remapRangeXfs`.
   */
  getRangeXfBases(range: CellRect | string): readonly number[];
  /**
   * Lists, row-major (row, then column, ascending), every cell inside `range` whose own cell XF is not 0:
   * styled blank cells and cells with content alike. A cell explicitly set to XF 0 is not listed, nor is a spill
   * cell, which has no stored record, nor a blank cell that only inherits a row or column format. An omitted or
   * `null` `range` covers every cell of the sheet, so a formatted cell outside {@link Sheet.getUsedRange} is listed.
   * Complements `Sheet.listCells`, which lists cells with content only; for flag-only cells see
   * `Sheet.listShowPhoneticCells`. A rectangle outside the grid fails with `StatusCode.InvalidArgument`. The result
   * is as large as the number of formatted cells, which a large range makes area-sized; there is no cell ceiling, so
   * read a large sheet range by range.
   */
  listCellXfIndices(range?: CellRect | string | null): readonly XfCell[];
  /**
   * `getRangeXfBases` over the selection less the cells of `excluded` (each a {@link CellAddress} or an A1
   * cell): an excluded cell contributes no XF, neither its own nor the row, column or default style
   * beneath it. Use it when the host resolves those cells itself (say, a pending edit overrides
   * their style). Excluded cells outside the selection and repeats are ignored; excluding every
   * cell yields an empty list.
   */
  getRangeXfBasesExcluding(range: CellRect | string, excluded: readonly (CellAddress | string)[]): readonly number[];
  /**
   * Second step of the attribute patch: every cell of the selection ends at `mapping.get(xf)` where
   * it resolved to the XF `xf` before; an XF not listed is kept. Covered row and column
   * styles are rewritten and existing cells remapped; a blank cell gets its own format only where
   * row-over-column precedence would otherwise resolve differently (for a plain range, every
   * cell). A range of whole rows or whole columns is written as row or column formats and adds no cells; a blank
   * cell that ends at the default XF keeps a record only where that overrides a row or column format. Values and
   * formulas are untouched. `mapping` must be a `Map` (a plain object throws `TypeError`).
   * Fails with `StatusCode.IndexOutOfRange`, changing nothing, when a target XF is past the cell-XF table (checked
   * first), and with `StatusCode.SecurityResourceLimit` when the range covers more than 134,217,728 cells and is
   * not a whole row or column selection (the engine's own ceiling, not an Excel limit).
   */
  remapRangeXfs(range: CellRect | string, mapping: ReadonlyMap<number, number>): void;
  /** Captures the XF state of a selection (covered column or row XFs and the XF of every cell with its own format),
   *  and the fonts inside each text formatted in parts, as opaque, versioned bytes for `restoreRangeXfs`; use it to
   *  undo a `remapRangeXfs`. Neither call has a cell ceiling. */
  snapshotRangeXfs(range: CellRect | string): Uint8Array<ArrayBuffer>;
  /** Puts a `snapshotRangeXfs` capture back; captures of earlier versions are accepted. Captured axis styles and cell
   *  XFs are restored exactly; a cell of the captured range that was not captured loses its own format. A captured
   *  default format on a blank cell comes back only where it overrides a row or column format after the restore.
   *  The fonts inside a text formatted in parts come back while the cell still holds that text formatted in parts.
   *  Values, formulas, phonetic runs and comments are not touched. Bytes that are not a valid capture (an unknown
   *  version, bytes cut short or left over, a row outside the captured rectangle or out of order, entries out of
   *  order or overlapping, a column outside the rectangle, a span whose first column is past its last, a flag or tag
   *  with an unknown value, an XF past the cell-XF table, a list of texts formatted in parts that is empty, out of
   *  order or outside the rectangle, or a text whose parts no cell can hold) fail with `StatusCode.InvalidArgument`;
   *  nothing changes when it throws. */
  restoreRangeXfs(bytes: Uint8Array): void;
  /** The formatting a cell shows: the XF chosen from cell, row, column or the default, with its colours
   *  resolved. Conditional formatting is not applied. */
  getEffectiveStyle(row: number, col: number): EffectiveStyle;
  /** `getEffectiveStyle` at the A1 address `a1`. */
  getEffectiveStyle(a1: string): EffectiveStyle;

  /** Returns the cell XF index of the cell at `(row, col)`; `null` when the address has neither content nor a format
   *  of its own (a blank cell that only inherits a row or column format is `null`). A cell with content and no
   *  style of its own reads 0, and so does a cell with an explicit 0. */
  getCellXfIndex(row: number, col: number): number | null;
  /** `getCellXfIndex` at the A1 address `a1`. */
  getCellXfIndex(a1: string): number | null;
  /** Persists `xfIndex` on the cell at `(row, col)`; a cell without content takes it as its own format. Setting 0 on
   *  a blank cell leaves a cell only where it overrides a row or column format. An index not
   *  below `Workbook.ooxml.listCellXfs().length` fails with `StatusCode.IndexOutOfRange`. */
  setCellXfIndex(row: number, col: number, xfIndex: number): void;
  /** `setCellXfIndex` at the A1 address `a1`. */
  setCellXfIndex(a1: string, xfIndex: number): void;
  /**
   * Resets the cell at `(row, col)` to its inherited XF by removing its direct assignment, so a blank cell
   * inherits its row / column XF again and stops being counted. Value, formula and comments are kept; an absent
   * cell stays absent. A non-blank cell keeps owning the default xf. Use `getEffectiveStyle().source` to tell an
   * unassigned cell (`Row` / `Column` / `Default`) from a direct Normal (`Cell`).
   */
  resetCellXfIndex(row: number, col: number): void;
  /** `resetCellXfIndex` at the A1 address `a1`. */
  resetCellXfIndex(a1: string): void;
  /** Applies `xfIndex` across the cells of `range`; blank cells take it as their own format so an empty ruled box
   *  renders, and cells with content keep their content. Whole rows or whole columns are written as row or column
   *  formats and add no cells. Setting 0 leaves a blank cell only where it overrides a row or column format. Saves
   *  one call per cell. An index not below `Workbook.ooxml.listCellXfs().length` fails with
   *  `StatusCode.IndexOutOfRange` (checked first); a range over 134,217,728 cells that is not a whole row or column
   *  selection fails with `StatusCode.SecurityResourceLimit` (the engine's own ceiling, not an Excel limit), changing
   *  nothing. */
  setRangeXfIndex(range: CellRect | string, xfIndex: number): void;
}
