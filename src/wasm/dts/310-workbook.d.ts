/** Workbook handle: the workbook-scope operations, the `Sheet` handles that carry the sheet-scope ones, and the
 *  `PivotCache` handles of its pivot caches.
 *  Release it with `dispose()` (or a `using` declaration) when finished: `dispose()` frees the handle at once. A
 *  workbook that is dropped without it may be freed when the garbage collector reclaims it, in both packages;
 *  that is best-effort, so rely on `dispose()` for a timely release. Create one with the static factories of
 *  `Formulon.Workbook`; `new Workbook()` throws `TypeError`.
 *
 *  Rows, columns and every index are 0-based; a row / column pair is `(row, col)`.
 *
 *  A method that cannot complete throws {@link FormulonError}, whose `code` is a `StatusCode`; a
 *  "fails with" note below names that code by its `StatusCode` key. An argument of the wrong type throws
 *  `TypeError`, and a fractional, non-finite or beyond-32-bit number where an integer is required throws
 *  `RangeError`, both before any engine work. A negative or past-the-end position is
 *  `StatusCode.IndexOutOfRange` (`StatusCode.SheetIndexOutOfRange` for a sheet), and a negative coordinate (row,
 *  column) or quantity (count, depth, thread count) fails with `StatusCode.InvalidArgument`. An argument that is
 *  well formed but that the engine rejects fails with `StatusCode.InvalidArgument`; a setter given a value outside
 *  an Excel limit (row height, column width, font size, zoom, text length) fails the same way. A name or id that is
 *  already taken fails with `StatusCode.AlreadyExists`, and a refusal caused by the workbook's state (the last sheet,
 *  the last visible sheet, a table overlapping an object, a pivot cache still in use) with
 *  `StatusCode.PreconditionFailed`.
 *  A handle that belongs to another workbook fails with `StatusCode.InvalidArgument`.
 *
 *  Name identity. Wherever a name must be unique (sheets, tables, table columns, defined names, cell styles,
 *  custom table styles, protected ranges and pivot tables), a name being added, renamed or copied collides with an
 *  existing one when the two are equal under Excel's text comparison, which also folds letter case, full- and
 *  half-width forms and hiragana / katakana (`Data`, `ＤＡＴＡ`, `ﾃﾞｰﾀ` and `データ` pairs included). Person ids are
 *  GUIDs and compare by letter case only.
 *
 *  A lookup by name resolves in this order: an exact match; else the one entry equal under Unicode simple case
 *  folding; else the single entry equal under the full comparison above. Two or more such entries with no exact or
 *  case-only match resolve nothing (`null`, or `StatusCode.NotFound` where the lookup fails). A file that holds
 *  names colliding only under the full comparison loads as it is and keeps both entries (only letter case makes a
 *  loaded duplicate); each is reached by its exact name, and a new name that collides with either is refused.
 *
 *  Lookups follow one rule. A getter keyed by a natural key (`getDefinedName`, ...) returns `null` when nothing
 *  has that key. An entry to a handle or a result (`sheet()`, `table()`, `pivot()`, `pivotCache()`, the
 *  `drawing()` family, `Chart.getData`) fails with `StatusCode.NotFound`. An index past the end fails with
 *  `StatusCode.IndexOutOfRange`.
 *
 *  An `update<X>` method is always a partial update: it takes an `<X>Patch`, a key left out is unchanged, and the
 *  whole patch is validated before anything changes. A `set<X>` method replaces the whole value: it takes the
 *  record its getter returns (or an `<X>Input` with defaults), and where the value can be absent `null` removes
 *  it, doing nothing when it is already absent. A `remove<X>` fails with `StatusCode.NotFound` when there is
 *  nothing to remove; a `clear<X>` empties a collection and does nothing when it is empty; a `reset<X>` returns
 *  one property to its default.
 *
 *  Under `CalcMode.Auto` (the default) a value read or a save first computes the cells a change left dirty,
 *  so a read after a write sees the new value without a `recalc()`. Such a read may invoke the
 *  iterative-progress callback and may report a calculation error. Under `CalcMode.Manual` a read returns the
 *  values as of the last recalc, or of its entry for a formula entered since. A workbook loads with every
 *  formula dirty only when Excel would recalculate it on open; any other opens with its stored values, apart
 *  from the formulas the file marks for recalculation and those without a cached value. Call `setCalcMode(CalcMode.Manual)` right after `load` to read the cached values a file
 *  that loads dirty carries. `hasDirtyCells()` tells whether any cell is dirty, and `recalcFull()` recomputes every
 *  formula.
 *
 *  **Counted edits** can calculate before returning in automatic mode when the workbook has
 *  circular-reference state, including edits made through sheet, table and pivot handles. Calculation may call
 *  a progress or host-function callback on the calling thread.
 *  `StatusCode.GraphRecalcReentrant` means the edit was refused and did not take effect. A calculation
 *  failure leaves an applied edit in place and includes `edit=applied` in the error's context.
 *
 *  A workbook is used from one thread at a time: the JavaScript thread that created it. `recalcParallel` and
 *  `recalcFullParallel` may start workers inside the call and return after they have joined.
 *
 *  The XF-level style tables and the XML passthrough parts are reached through `ooxml`; the named styles are on
 *  the workbook itself.
 *
 *  Tables, pivots, pivot caches and drawing objects are handles (`Table`, `Pivot`, `PivotCache`, `Drawing`): the
 *  parent (the sheet for tables, pivots and drawing objects, the workbook for pivot caches) adds, removes, lists
 *  and looks them up, and every other operation is a method of the handle; `Workbook.table(name)` also finds a
 *  table by name across the workbook. One object
 *  has one handle, so every lookup of it returns the same handle. Tables, pivots, conditional-format rules and
 *  protected ranges are addressed by position, key or handle (`TableRef`, `PivotRef`, `CfRuleRef`,
 *  `ProtectedRangeRef`). Validations and sparkline groups are addressed by position or by id (`ValidationRef`,
 *  `SparklineGroupRef`); an id stays valid while the workbook is open, and removing one shifts the positions
 *  after it down by one.
 *
 *  Each `createFormulon()` result has its own `Workbook` and `Sheet` classes, so `instanceof` holds only within one
 *  result; code handling workbooks from several results tells them apart by `constructor.name`, as
 *  `FormulonError` is told apart by `name`. */
export interface Workbook {
  /** `true` once `dispose()` has run. The only member that still answers after disposal. */
  readonly disposed: boolean;
  /** Deterministically releases the native workbook handle. Idempotent; every later call, on the workbook or on one of
   *  its `Sheet` handles, throws `FormulonError` with `StatusCode.BindingInvalidHandle`. Throws `FormulonError` with
   *  `StatusCode.GraphRecalcReentrant`, and leaves the handle intact, if called from inside this workbook's own
   *  iterative-progress callback or another active method call. */
  dispose(): void;
  /** Same as `dispose()`, so `using wb = ...` releases the handle. */
  [Symbol.dispose](): void;
  /** Iterates the sheets' handles in sheet order, as `listSheets()` lists them. */
  [Symbol.iterator](): IterableIterator<Sheet>;
  /** The number of sheets. */
  readonly sheetCount: number;
  /** Whether `ref` addresses a sheet of this workbook: `false` for a name no sheet has (by name
   *  identity, see {@link Workbook}), a position past the end or a `Sheet` of another workbook. A value that is not a
   *  {@link SheetRef} throws `TypeError`. */
  hasSheet(ref: SheetRef): boolean;
  /** The OOXML-level layer of the workbook: the style record tables addressed by index and the passthrough parts.
   *  Always the same object. */
  readonly ooxml: WorkbookOoxml;

  /** Serialises the workbook to an in-memory byte stream in `format` (default `WorkbookFormat.Xlsx`). Dirty
   *  cells are computed first unless the mode is `CalcMode.Manual` with `calcOnSave` off, which writes the
   *  cached values. Saving does not schedule a pass for clean iterative cycles. An archive or writer failure
   *  throws with one of the `StatusCode.Io*` codes, memory that runs out while the file is packed with
   *  `StatusCode.OutOfMemory`, and an unknown `format` value with `StatusCode.InvalidArgument`.
   *  Saving fails with `StatusCode.IoWriteFailed` while a pivot uses a
   *  cache without a worksheet source (see `addPivotCache`); a cache no pivot or slicer uses is not written.
   *  A save can leave out a feature its container or this writer has no form for, such as a PivotTable the `.xlsb`
   *  records cannot hold, and still succeed; `saveWithDiagnostics` counts it in `deferredFeatureCount`. An
   *  `.xlsb` save of a workbook holding a feature that is refused rather than left out, or a save to the other format
   *  of rich-value metadata kept as stored that does not convert while a cell names it, fails with
   *  `StatusCode.IoFeatureNotWritable` and writes nothing; the error context's `kind=` names the feature and, for a
   *  sheet-scoped one, `sheet_index=` the sheet. A save of an icon set with an `AutoMin` / `AutoMax` threshold or
   *  floor, or an `.xlsb` save of a colour scale with one (only a loaded file holds either), fails with
   *  `StatusCode.InvalidArgument` and writes nothing. Saving does not wait for pending ASYNC calls or later STREAM
   *  values. To include first deliveries, use {@link Workbook.hasPendingHostCalls} and
   *  {@link Workbook.setHostResultListener}. Recalculate, then wait and recalculate again while the query returns
   *  `true`. The loop covers calls started by a later pass. A recalculating save includes the latest stream
   *  value accepted before its recalculation starts. A save without recalculation writes the cached values.
   *
   *  @example
   *  ```ts
   *  const xlsx = wb.save(); // Uint8Array; write it to a file or upload it
   *  const xlsb = wb.save(formulon.WorkbookFormat.Xlsb);
   *  ``` */
  save(format?: WorkbookFormat): Uint8Array<ArrayBuffer>;
  /** Serialises like `save`, failing in the same cases, and reports the loss / defer counters of the write. */
  saveWithDiagnostics(format?: WorkbookFormat): SaveDiagnostics;
  /** Returns the loss counters captured when this handle was loaded. */
  getDiagnostics(): ReadDiagnostics;
  /** The handle of one sheet, by `SheetRef`. The workbook keeps one `Sheet` per sheet, so every lookup of the same
   *  sheet returns the same object. A name no sheet has fails with `StatusCode.NotFound`, an index past the last
   *  sheet with `StatusCode.SheetIndexOutOfRange`, and a `Sheet` handle of another workbook with
   *  `StatusCode.InvalidArgument`; a negative index fails with `StatusCode.SheetIndexOutOfRange` and a fractional
   *  one throws `RangeError`.
   *
   *  @example
   *  ```ts
   *  const ws = wb.sheet('Sheet1'); // or wb.sheet(0)
   *  ``` */
  sheet(key: SheetRef): Sheet;
  /** Every sheet's handle, in sheet order; a new array on each call. */
  listSheets(): readonly Sheet[];
  /** Adds a sheet before `options.insertBefore` (a `Sheet`, an index or a name; omitted, `null` or
   *  `listSheets().length` appends) and returns its handle. An omitted or `null` `name` takes `<base><N>`: the
   *  profile's first sheet name without its trailing `1` (`Sheet`, `Tabelle`, `Feuil`, ...) and the smallest free
   *  number N, taken as a sheet name is: a sheet whose name is equal under name identity (see {@link Workbook}) makes N
   *  used. An unknown `insertBefore` name fails with `StatusCode.NotFound`. Fails with `StatusCode.InvalidSheetName`
   *  when the name is empty, longer than 31 UTF-16 units, contains one of `: \ / ? * [ ]`, begins or ends with an
   *  apostrophe or is `History` in any case, with `StatusCode.AlreadyExists` when it collides with an existing sheet
   *  under name identity (see {@link Workbook}), and with `StatusCode.SecurityResourceLimit` at the maximum sheet
   *  count.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  addSheet(name?: string | null, options?: AddSheetOptions): Sheet;
  /** Removes `sheet`; its handle then throws `StatusCode.NotFound`, and the handles after it move down one place.
   *  References to it are rewritten to `#REF!` at the affected subexpression (cell formulas, defined names,
   *  conditional-format, validation and table formulas); sheet-scoped names and tables owned by the sheet are
   *  dropped. A pivot cache sourced from the sheet is kept with its records, as are the pivot tables on other sheets
   *  that draw from it; its `refresh()` then fails with `StatusCode.PreconditionFailed`. Fails with
   *  `StatusCode.PreconditionFailed` when only one sheet remains or the sheet is the only visible one, and leaves
   *  the workbook unchanged.
   *
   *  The slicers on the removed sheet go with it. A slicer on another sheet connected to a pivot table on the removed
   *  sheet loses that connection and stays over its pivot cache; one held in an `.xlsb` book's binary parts is left as
   *  read.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeSheet(sheet: SheetRef): void;
  /** Copies the worksheet `source` into the workbook before `options.insertBefore` (a `Sheet`, an index or a name;
   *  omitted, `null` or `listSheets().length` appends) and returns the copy's handle. Without `options.newName`
   *  (omitted or `null`) the copy is named `Src (2)`; an explicit name follows the `addSheet` rules. References
   *  qualified with the source sheet are re-pointed at the copy, tables are renamed, and the active sheet does not
   *  change. Fails with
   *  `StatusCode.SheetIndexOutOfRange`, `StatusCode.InvalidSheetName`, `StatusCode.AlreadyExists` (the name is taken),
   *  `StatusCode.SecurityResourceLimit` (the workbook is full), `StatusCode.PreconditionFailed` (very hidden source) or
   *  `StatusCode.NotImplemented` (slicers, shapes, pivot charts and other content the copy cannot model). These
   *  refusals leave the workbook unchanged.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  copySheet(source: SheetRef, options?: CopySheetOptions): Sheet;
  /** Returns the sheet the first `<workbookView>` marks active (`activeTab`); the first sheet without workbook
   *  views. Tab selection is not consulted. A load follows Excel's open rule: a hidden active sheet is unhidden,
   *  and a very hidden one passes activation to the first visible sheet. Removing or hiding the active sheet
   *  activates the next visible sheet, else the previous one. */
  activeSheet(): Sheet;
  /** Marks `sheet` active so a save records it, creating a minimal `<bookViews>` when the workbook has none.
   *  Other `<workbookView>` attributes survive; `firstSheet` is lowered to the sheet's index when larger. The
   *  sheet becomes the only tab-selected one. A hidden sheet fails with `StatusCode.PreconditionFailed`. */
  setActiveSheet(sheet: SheetRef): void;
  /** Renders `value` under the number format code `numberFormat`; empty means General. A code that takes a built-in
   *  id when typed into a cell, with no record of the workbook's own on that id, renders as a cell on that id shows
   *  (under ja-JP `m/d/yy` renders as id 14's `yyyy/m/d`); any other code renders as given. A code
   *  {@link WorkbookOoxml.getNumberFormat} returns for a custom record is the entered form, not always the stored one
   *  (`$0` entered under ja-JP is stored as `"¥"0`). `value` is a native value (`null` is blank), a `Date` (read
   *  through its local getters under the workbook's date system), an {@link ExcelError} or a tagged {@link Value};
   *  `undefined` or an array throws `TypeError`. A picture value ({@link ExcelPicture} or `ValueKind.Picture`) fails
   *  with `StatusCode.InvalidArgument`. */
  formatValue(value: CellValueInput, numberFormat: string): DisplayText;

  /** Computes dirty cells and advances every iterative cycle, serially on the caller thread, whatever the
   *  calc mode. It settles pending work first in an automatic mode when the workbook has circular-reference
   *  state. The explicit calculation uses the configured iteration limit and tolerance even with no pending edits.
   *  Under `CalcMode.Auto` a read computes dirty cells without scheduling a pass for clean cycles.
   *  It evaluates the dirty cells and the cells that read them, every volatile cell, and every formula whose last
   *  evaluation read a volatile cell or such a formula (the formulas Excel marks always-calculate, `ca`). A formula that
   *  reads a volatile cell only through a position it did not resolve to (`=INDEX(B1:B4,{4})` over `B4 = NOW()`)
   *  keeps its value until a change reaches it or `recalcFull()` runs, as in Excel.
   *  See `recalcFull()` to recompute every formula.
   *
   *  Any calculation, one that a value read starts included, fails with `StatusCode.OutOfMemory` when memory runs
   *  out. A calculation refused for lack of heap has `part=heap` in the error's `context` and computes nothing:
   *  dirty cells stay dirty, and a later calculation can succeed. What the same call calculated before it stays.
   *
   *  When an installed `IterativeProgressCallback` throws, the pass stops and this call rethrows
   *  that same exception.
   *
   *  @example
   *  ```ts
   *  wb.setCalcMode(formulon.CalcMode.Manual);
   *  ws.setFormula('B1', '=SUM(A1:A3)');
   *  wb.recalc();
   *  const total = ws.getValue('B1');
   *  ``` */
  recalc(): void;
  /** Computes every formula in every sheet now, serially on the caller thread, whether or not it is dirty
   *  (Excel's "calculate full"), under any calc mode. `recalc()` advances iterative cycles and updates dirty
   *  cells. A workbook saved under the current Excel calculation engine opens with its stored values. Use
   *  this to compute all of them afresh. Data tables follow the calc mode as in `recalc()`: under `CalcMode.AutoNoTable` call
   *  `recalcDataTables()` for them. If settling pending work fails, the call stops before marking every
   *  formula dirty for the full calculation, and so does a call refused for lack of heap (`StatusCode.OutOfMemory`
   *  with `part=heap` in the `context`). When an installed `IterativeProgressCallback` throws, the
   *  calculation stops and this call rethrows that same exception. */
  recalcFull(): void;
  /**
   * Recalculates dirty cells and advances every iterative cycle using the parallel SCC scheduler, even with no
   * pending edits. It evaluates the same cells as `recalc`. As with `recalc`, it settles pending work first in an automatic mode when the workbook has
   * circular-reference state. Returns per-call telemetry after all workers have joined.
   * `threadCount` is an integer: 0 (the default) selects
   * automatic detection (capped at 8), 1 keeps evaluation on the caller and
   * starts no workers, and 2..8 set the worker upper bound. `threadCount` is optional (0 = automatic, capped
   * at 8); a non-number is `TypeError`, a fractional or non-finite number `RangeError`, a negative number
   * `StatusCode.InvalidArgument`, one above 8 `StatusCode.SecurityResourceLimit`.
   * The 64-bit counters in `stats` are JavaScript numbers and are exact
   * through `Number.MAX_SAFE_INTEGER` (2^53 - 1).
   * As with `recalc`, an exception thrown by an `IterativeProgressCallback` is
   * rethrown from this call.
   * With iterative calculation off, a recalculation that holds a circular reference at its prior cached values runs
   * serially on the calling thread whatever the `threadCount`.
   * Only `@libraz/formulon/threads` starts workers. The default
   * `@libraz/formulon` build has no pthreads, so the same pass runs
   * serially with `workerThreadsStarted` at 0.
   */
  recalcParallel(threadCount?: number): ParallelRecalcStats;
  /**
   * As `recalcFull()`, scheduled as `recalcParallel`: recalculates every formula whether or not it is dirty and
   * returns per-call telemetry. If settling pending work fails, the call stops before marking every formula
   * dirty for the full calculation, and so does a call refused for lack of heap (`StatusCode.OutOfMemory` with
   * `part=heap` in the `context`). This call is synchronous: it returns after all workers have joined.
   * `threadCount` is optional (0 = automatic, capped at 8); a non-number is `TypeError`, a fractional or
   * non-finite number `RangeError`, a negative number `StatusCode.InvalidArgument`, one above 8
   * `StatusCode.SecurityResourceLimit`; a call refused for its `threadCount` marks nothing dirty.
   * The 64-bit counters in `stats` are JavaScript numbers and are exact
   * through `Number.MAX_SAFE_INTEGER` (2^53 - 1).
   * As with `recalc`, an exception thrown by an `IterativeProgressCallback` is
   * rethrown from this call.
   * With iterative calculation off, a recalculation that holds a circular reference at its prior cached values runs
   * serially on the calling thread whatever the `threadCount`.
   * Only `@libraz/formulon/threads` starts workers. The default
   * `@libraz/formulon` build has no pthreads, so the same pass runs
   * serially with `workerThreadsStarted` at 0.
   */
  recalcFullParallel(threadCount?: number): ParallelRecalcStats;
  /** `true` while any cell is dirty: a change (a cell, a defined name, the profile, a row or column
   *  insert / delete, a sheet removal) has left its value uncomputed, until a read under `CalcMode.Auto` or
   *  a recalc (`recalc`, `recalcParallel`, `recalcFull`, `recalcFullParallel`) computes it. Volatile formulas do
   *  not count, and neither does a freshly created workbook. A loaded workbook holds every formula dirty when Excel
   *  would recalculate it on open (the file sets `<calcPr fullCalcOnLoad>`, or does not carry the current calculation
   *  engine's `<calcPr calcId>`, and the calculation mode is not manual); otherwise it holds dirty only the formulas its
   *  file marks for recalculation and those without a cached value. `recalcViewport`
   *  does not clear it, and a recalc that throws leaves it set. */
  hasDirtyCells(): boolean;

  /** Updates the iterative-calculation settings; an omitted key keeps its value. When disabled (the default), circular
   *  components and cells that read their values keep their prior cached values (0 if none), including spills.
   *  `maxIterations` is `1..32767`, or the value `getIterative` reports (a count a file stored outside that range
   *  runs verbatim, 0 included, which runs no pass): any other value fails with `StatusCode.InvalidArgument`
   *  (Excel's own setter ignores out-of-range values silently), and a fractional one throws `RangeError`. To bound
   *  the work install the iterative progress callback, consulted after every pass; a single-threaded WASM build
   *  with no callback spins, as Excel does. `maxChange` is the absolute convergence
   *  threshold, and a negative or non-finite value fails with `StatusCode.InvalidArgument`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  An empty patch performs no calculation. */
  updateIterative(patch: IterativeSettingsPatch): void;
  /** Reads back the stored iterative-calculation settings. The count and
   *  threshold are the stored values even while `enabled` is false, so a
   *  host can render Excel's iterative-calculation dialog before the user
   *  has switched iteration on. The count runs verbatim, 0 meaning no pass. */
  getIterative(): IterativeSettings;
  /** Installs (or, when passed `null`, clears) a JS callback invoked
   *  after each Gauss-Seidel sweep. The callback belongs to this
   *  `Workbook`: installing one on another instance leaves this one's
   *  registration alone.
   *
   *  A value that is neither a function nor `null` is rejected here with
   *  `TypeError` and leaves the installed callback in place. */
  setIterativeProgress(callback: IterativeProgressCallback | null): void;

  /** Workbook-level calc mode (`<calcPr calcMode>`): when dirty cells are computed (see {@link CalcMode}). */
  getCalcMode(): CalcMode;
  /** Sets the calc mode. Fails with `StatusCode.InvalidArgument` for a value outside `CalcMode`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *  Switching to manual mode performs no calculation. Selecting an automatic mode can calculate even when
   *  that mode was already set. If calculation fails, the selected mode remains in effect and the error context
   *  includes `edit=applied`. */
  setCalcMode(mode: CalcMode): void;
  /**
   *  The Compatibility Version the workbook evaluates under: its stored value. A new workbook reads
   *  `Version2`; a loaded workbook whose file carries none reads `Version1`, as Excel computes it. A stored
   *  `Version3` evaluates as `Version2`. A larger number, written by a later Excel, reads as stored,
   *  evaluates as `Version2` and is written back unchanged.
   */
  getCompatibilityVersion(): CompatibilityVersion | number;
  /**
   *  Sets the Compatibility Version. Setting the current value changes nothing. `Version3` is stored and
   *  written as given and evaluates as `Version2`. A change marks every formula dirty only when it moves
   *  between `Version1` and `Version2` or `Version3`; a change between `Version2` and `Version3` marks
   *  nothing. A value outside `CompatibilityVersion` (a number above 3 read from the getter included) fails
   *  with `StatusCode.InvalidArgument` and leaves the workbook unchanged.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setCompatibilityVersion(version: CompatibilityVersion): void;
  /** `<calcPr fullPrecision>`; `false` is "set precision as displayed". Metadata only. */
  getFullPrecision(): boolean;
  /** In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setFullPrecision(fullPrecision: boolean): void;
  /** `<calcPr calcOnSave>` (default `true`). Under `CalcMode.Manual`, `false` makes `save` write the cached
   *  values without computing dirty cells. */
  getCalcOnSave(): boolean;
  setCalcOnSave(calcOnSave: boolean): void;
  /** `<calcPr refMode>` as a `RefMode` code. */
  getRefMode(): RefMode;
  /** Fails with `StatusCode.InvalidArgument` for a value outside `RefMode`. */
  setRefMode(mode: RefMode): void;
  /** The 1904 date system flag (`<workbookPr date1904>`). */
  getDate1904(): boolean;
  /** Switches the date system without converting stored serials, so every date shifts by 1462 days.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setDate1904(date1904: boolean): void;

  /**
   * The workbook's pinned wall-clock reading as `now`, or `now: null` when
   * it follows the host clock (the default).
   *
   * Pinning gives `NOW()`, `TODAY()` and the pivot relative-period filters
   * ("this month", "year to date", ...) one instant to agree on. Without a
   * pin each reads the clock independently, which makes a recalc internally
   * inconsistent across a midnight boundary and makes any such result
   * untestable.
   *
   * Local civil fields are carried rather than a timestamp so the reading has
   * no residual timezone interpretation: the same values reproduce the same
   * results in any zone. This is model state, not file state — `save()` does
   * not record it and a reloaded workbook comes back unpinned.
   *
   * Setting or clearing the pin invalidates every formula.
   *
   * `setPinnedNow` fails with `StatusCode.InvalidArgument` unless `year` is in
   * `[1900, 9999]`, `month` in `[1, 12]`, `day` within that month's real
   * length, `hour` in `[0, 23]`, and `minute` / `second` in `[0, 59]`. The
   * pin is a calendar instant, not a normalising constructor: a month of 13
   * is rejected rather than rolled into the next year.
   */
  getPinnedNow(): CivilTime | null;
  /** Pins the workbook clock to a local civil instant (see `getPinnedNow` for the accepted ranges), or with `null`
   *  releases the pin so the clock follows the host again; releasing an unpinned workbook does nothing. A `Date`
   *  pins its local wall clock (see {@link DateInput}).
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setPinnedNow(time: DateInput | null): void;

  /** The workbook's Excel profile id. Defaults to `win-365-en_US`.
   * Pick another locale or host with any {@link ProfileId}.
   */
  getProfileId(): ProfileId;
  /** Selects the Excel profile; `StatusCode.InvalidArgument` for an id that is not a {@link ProfileId}.
   *  A change invalidates every formula.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setProfileId(profileId: ProfileId): void;
  /** Where the workbook is saved, its folder and file name; `null` when the workbook has no location, as for a book
   *  that has not been saved. Loading from bytes leaves it unset.
   *  The location is metadata only: it is never read from or written to a file system. It drives
   *  `CELL("filename")`, `CELL("address")` for other sheets, the `[0]!Name` spelling, the saved absolute folder path, and the
   *  relative form of local hyperlink targets in a saved file. `INFO("directory")` is Excel's current directory: the
   *  `Documents` folder of the Mac Excel container (`.../Library/Containers/com.microsoft.Excel/Data`) the folder lies in,
   *  with a trailing `/`, and `/` for a folder outside it or no folder. Under a Mac profile, a quoted sheet span before a
   *  name (`'S1:S2'!nm`) links a file of that name in that directory.
   *  While a file name is set, every formula getter spells a reference to the workbook's own defined name (stored
   *  `[0]!Name`) as `Book.xlsx!Name`, quoted when needed (`'My Book.xlsx'!Name`); unset, it reads `[0]!Name`. */
  getLocation(): WorkbookLocation | null;
  /** Sets `getLocation()`; `null` unsets it. Set the location to the destination before saving to a new place, as
   *  Excel's Save As does; relative targets in the saved file are computed against it.
   *  The directory is stored in its canonical form (see {@link WorkbookLocation}), so `setLocation(getLocation())`
   *  changes nothing. Entered formulas then read `Book.xlsx!Name` and `[Book.xlsx]Sheet1!A1` as this workbook and
   *  create no external link. When a folder first appears, every relative local hyperlink target is resolved against
   *  it. Values that read the location (`CELL`, `FORMULATEXT`) refresh at the next recalculation, as Excel's do
   *  after Save As; a save writes them as computed.
   *  `undefined`, or a record without `fileName`, throws `TypeError`. `StatusCode.InvalidArgument`, changing
   *  nothing, when `fileName` is empty, lacks a workbook extension, holds one of `[ ] : / \ ? *`, is longer than 218
   *  bytes, or equals an external link's book name; when `directory` is `""` (use `null`), is not absolute in one of
   *  the three forms, holds `[` or `]`, or has a `.`, `..` or empty inner segment. `StatusCode.SecurityResourceLimit`
   *  when the directory and file name together are longer than 1,024 bytes. */
  setLocation(location: WorkbookLocationInput | null): void;

  /** Lists the defined names, workbook- and sheet-scoped alike, in file order. */
  listDefinedNames(): readonly DefinedName[];
  /** Reads the defined name `name` (resolved by name identity, see {@link Workbook}) in the sheet scope `scope`, or the
   *  workbook scope when `scope` is omitted or `null`; `null` when the scope has no such name. `name` also resolves
   *  as `setDefinedName` stores it (an ordinary entry of that spelling in the scope first), so `Print_Area` finds
   *  `_xlnm.Print_Area`; the scope stays part of the key, and `resolveDefinedNameKey` gives the key a set would use. */
  getDefinedName(name: string, scope?: SheetRef | null): DefinedName | null;
  /** Removes the defined name `name` in scope `scope` (resolved as `getDefinedName` resolves it, so `Print_Area`
   *  finds `_xlnm.Print_Area`; the scope is part of the key); `StatusCode.NotFound` when the scope has no such name.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeDefinedName(name: string, scope?: SheetRef | null): void;
  /** Adds a defined name, or replaces every attribute of an existing one in the same scope: an omitted `comment` /
   *  `hidden` returns to its default. A macro name read from an `.xlsb` stays one (an `.xlsx` save leaves it out);
   *  remove it first to set a plain name. An empty `formula` fails with `StatusCode.InvalidArgument`, and one that does
   *  not parse with a parser status (1000-1014; `FormulonError.parseError` gives the position). A name that matches
   *  a table fails with `StatusCode.AlreadyExists`, a malformed one with `StatusCode.InvalidArgument`, and a
   *  `scope` past the last sheet with `StatusCode.SheetIndexOutOfRange`; `removeDefinedName` removes a name.
   *  A new name that is, or starts with, a reference in the profile locale's R1C1 letters (de `Z1S1`) is refused; redefining an existing name stays allowed. The check uses the profile at the time of the call, so a loaded name is never re-checked.
   *  A name that is the profile locale's spelling of a built-in name is stored as that built-in (`Print_Area` under
   *  en-US is stored as `_xlnm.Print_Area`); en-US keeps the letter case typed (`PRINT_AREA` is stored as
   *  `_xlnm.PRINT_AREA`), every other locale stores the canonical case; another locale's spelling is an ordinary name
   *  (`Print_Area` under de-DE). An existing ordinary entry of the given spelling in `scope` is addressed before that,
   *  so an ordinary name spelled as the locale's built-in stays reachable by its spelling.
   *  A new `Print_Area` or `Print_Titles` (the locale spelling or `_xlnm.`) in workbook scope, with no such entry
   *  there, is stored on the active sheet when it is a worksheet, whatever the formula names, and stays in workbook
   *  scope when the active sheet is a chartsheet: that is the one way to give a chartsheet a print area or print
   *  titles, since `setPrintArea` / `setPrintTitles` refuse one. With any other kind of sheet active (dialog sheet,
   *  macro sheet) it fails with `StatusCode.InvalidArgument`, as does a new one scoped to a sheet that is not a
   *  worksheet. One asked for in a sheet's scope stays there, and an existing entry is updated where it is.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setDefinedName(definedName: DefinedNameInput): void;
  /** Resolves the key `setDefinedName` would store `definedName` under, without changing the workbook: the spelling
   *  (a locale spelling of a built-in becomes `_xlnm.<name>`) and the scope (a new `Print_Area` / `Print_Titles` in
   *  workbook scope moves to the active worksheet). It succeeds exactly when `setDefinedName` with the same argument
   *  would, and fails with the same status; `comment` and `hidden` are ignored. A read record is accepted.
   *
   *  @example
   *  // Edit a name and keep the attributes `setDefinedName` would otherwise reset.
   *  const key = wb.resolveDefinedNameKey(input);
   *  const prev = wb.getDefinedName(key.name, key.scope);
   *  wb.setDefinedName({ ...input, comment: prev?.comment ?? null, hidden: prev?.hidden ?? false }); */
  resolveDefinedNameKey(definedName: DefinedNameInput): DefinedNameKey;
  /** The handle of the table named `name` on any sheet, resolved by name identity (see {@link Workbook}); a table's
   *  stored display name, when a loaded file gives it one, also resolves. The one workbook-wide table lookup (tables
   *  are added, listed and removed on their `Sheet`). A name no table has fails with `StatusCode.NotFound`. */
  table(name: string): Table;
  /** Lists the workbook's persons. */
  listPeople(): readonly Person[];
  /** Appends a person to the workbook's person list and returns the id as stored; the id is a brace-wrapped GUID in
   *  either letter case, stored uppercase, and an omitted one is generated. Fails with `StatusCode.InvalidArgument`
   *  when the id is not a GUID, `StatusCode.AlreadyExists` when it is already listed (in any case) and
   *  `StatusCode.InvalidArgument` when the display name is empty. */
  addPerson(person: PersonInput): string;
  /** Fails with `StatusCode.PreconditionFailed` while a threaded comment or mention still names the person. */
  removePerson(id: string): void;
  /** Reads the person with `id`; `null` when the list has none. */
  getPerson(id: string): Person | null;
  /** Registers a function for this workbook and returns its name as registered. Pass the callback as the second
   *  argument. A missing or non-callable callback throws `TypeError`. A {@link HostFunction} from a read passes
   *  unchanged as the first argument. An invalid name or parameter declaration fails with
   *  `StatusCode.InvalidArgument`. A registered host function or a name the evaluator already gives a meaning
   *  fails with `StatusCode.AlreadyExists`, compared as defined names collide: case, width and kana type fold,
   *  NFC equals NFD, accents count. A visible defined name with the same spelling still takes precedence in
   *  formulas. Callback execution starts synchronously on the calculation thread. `mode` defaults to
   *  `HostFunctionMode.Sync`. `Async` accepts a `PromiseLike` result. `Stream` delivers values through
   *  {@link HostCall.emit} and {@link HostCall.end}. `recalcAlways: true` is valid only for SYNC functions;
   *  with `Async` or `Stream` it fails with `StatusCode.InvalidArgument`. A `mode` or parameter `kind` that is
   *  not a number throws `TypeError`, a fraction throws `RangeError`, and a number outside its enum fails with
   *  `StatusCode.InvalidArgument`.
   *
   *  A settled promise is accepted as the call's result, and a stream's values are accepted as they are
   *  emitted; the next calculation publishes them. A promise that never settles leaves its call pending until
   *  it is cancelled, by removing the function, clearing the host functions or disposing the workbook, so a
   *  wait on {@link Workbook.hasPendingHostCalls} must be bounded by the host.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`).
   *
   *  @example
   *  ```ts
   *  wb.addHostFunction(
   *    { name: 'LOOKUP_ASYNC', mode: HostFunctionMode.Async, params: [{ name: 'key' }] },
   *    (_call, key) => Promise.resolve(String(key)),
   *  );
   *  ```
   *
   *  @example
   *  ```ts
   *  wb.addHostFunction(
   *    { name: 'LIVE_VALUE', mode: HostFunctionMode.Stream },
   *    (call) => {
   *      const timer = setInterval(() => call.emit(10), 1000);
   *      call.setCancelListener(() => clearInterval(timer));
   *      return undefined;
   *    },
   *  );
   *  ``` */
  addHostFunction(input: HostFunctionInput | HostFunction, callback: HostFunctionCallback): string;
  /** Removes the host function `name` resolves to, as a typed defined name resolves. An unknown name fails with
   *  `StatusCode.NotFound`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removeHostFunction(name: string): void;
  /** Removes every host function registered in this workbook.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  clearHostFunctions(): void;
  /** Reads the host function `name` resolves to, as a typed defined name resolves. Returns `null` for an
   *  unknown name. */
  getHostFunction(name: string): HostFunction | null;
  /** Lists the host functions registered in this workbook, in registration order. */
  listHostFunctions(): readonly HostFunction[];
  /** Whether a created ASYNC or STREAM call has yet to receive its first value, end, failure or cancellation.
   *  A stream stops contributing to this query after its first value. Host callbacks can call this method.
   *
   *  To wait for first deliveries before saving, install a listener and repeat `recalc()` while this returns
   *  `true`, waiting for the listener between passes. The loop covers calls started by later passes.
   *  A recalculating save includes the latest stream value accepted before that recalculation starts.
   *  A save without recalculation writes the cached values. A promise that never settles leaves the call
   *  pending: the cell keeps `#BUSY!` and `hasPendingHostCalls()` stays `true`, so the loop below does not
   *  finish. Bound the wait or remove the function.
   *
   *  @example
   *  ```ts
   *  async function saveAfterFirstResults(wb: Workbook): Promise<Uint8Array<ArrayBuffer>> {
   *    let wake: (() => void) | undefined;
   *    wb.setHostResultListener(() => wake?.());
   *    try {
   *      while (true) {
   *        const notified = new Promise<void>(resolve => { wake = resolve; });
   *        wb.recalc();
   *        if (!wb.hasPendingHostCalls()) break;
   *        await notified;
   *      }
   *      return wb.save();
   *    } finally {
   *      wb.setHostResultListener(null);
   *    }
   *  }
   *  ``` */
  hasPendingHostCalls(): boolean;
  /** Installs or clears the JavaScript result notification listener. `null` clears it. Any other non-function
   *  value throws `TypeError`. After one or more facade-posted results are accepted in a microtask turn, the
   *  listener is called once in a fresh microtask with no arguments. Only posts made by this JavaScript binding
   *  trigger it. It is read when that microtask runs, so a replacement or clear made first takes effect.
   *  Listener errors go to the log sink as `binding.host_result_listener.failed`, with no `function` field.
   *  The listener may call any workbook method, including `recalc()` and `dispose()`. Disposal takes effect at
   *  once, clears the listener and drops queued notifications.
   *
   *  @example
   *  ```ts
   *  wb.setHostResultListener(() => console.log('Host result delivered'));
   *  ``` */
  setHostResultListener(listener: (() => void) | null): void;
  /** The picture the id names, or `null` when this workbook has none with that id. `pictureId` is a
   *  {@link PictureValue.pictureId} or {@link ExcelPicture.pictureId} a read of this workbook returned; an id whose
   *  last cell was cleared still names its picture. */
  getCellPicture(pictureId: number): CellPicture | null;

  /** Recomputes every data table now, whatever the calc mode. `recalc()` does the same after a pass that had a dirty
   *  cell or a volatile formula, except under `CalcMode.AutoNoTable`, which leaves it to this call; `recalcViewport()`
   *  never computes tables. Data-table calculations do not schedule a pass for clean iterative cycles. */
  recalcDataTables(): void;

  /** Estimated heap bytes the workbook occupies: the cell store, shared strings, passthrough parts and workbook
   *  metadata. An estimate, not an allocation ledger. The native package also reports it to V8 as external
   *  memory when a workbook is created, loaded, recalculated or disposed, and this call refreshes that report. */
  getMemoryUsage(): number;

  /** Lists the external-link records in `bookNumber` order (by first use after a load, see
   *  {@link ExternalLink.bookNumber}); empty for a workbook with no external links. A formula, name,
   *  conditional-format rule or data validation that names an unregistered book (bracket or path spelling)
   *  appends a record without renumbering; a book already present, in any letter case, adds none. */
  listExternalLinks(): readonly ExternalLink[];

  /** Lists the handles of the pivot caches the workbook owns. A new array on each call. */
  listPivotCaches(): readonly PivotCache[];
  /** The handle of the pivot cache `cacheId`; `StatusCode.NotFound` when the workbook has no such cache. */
  pivotCache(cacheId: PivotCacheRef): PivotCache;
  /** Creates a new empty pivot cache and returns its handle; its id is `requestedId` when given, else one the engine
   *  assigns. A cache id is never 0: an explicit 0 fails with `StatusCode.InvalidArgument`, and omission or `null` asks
   *  the engine to assign one; an id already in use fails with `StatusCode.AlreadyExists`. A new cache has no worksheet
   *  source: call `PivotCache.setWorksheetSource` before a pivot uses it. Saving fails while a pivot uses a cache
   *  without a worksheet source. A cache no pivot or slicer uses is not written. */
  addPivotCache(requestedId?: number | null): PivotCache;
  /** Removes the pivot cache `cacheId`; its handle then fails with `StatusCode.NotFound` until a cache with the
   *  same id is added. The slicers over the cache go with it, with their `Slicer_*` defined names, except those held
   *  in an `.xlsb` book's binary parts. Fails with `StatusCode.PreconditionFailed` if any pivot table still
   *  references it.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  removePivotCache(cacheId: PivotCacheRef): void;

  /** Declares the workbook's default font: font 0, the record an unstyled
   *  cell resolves to. A new workbook seeds it with Excel's Calibri 11 and
   *  `addFont` can only append beside it, so this is the way to change what
   *  a never-styled cell is saved as. Read it back with `getDefaultFont()`.
   *  To get Excel's rename result, pass the name without `charset` and `family`; a record that names the current
   *  face still replaces the whole record. */
  setDefaultFont(record: FontInput): void;
  /** Reads the workbook's default font (font 0), the record an unstyled cell resolves to. */
  getDefaultFont(): Font;

  /** Lists the named cell styles (`<cellStyle>` entries) in file order. */
  listCellStyles(): readonly CellStyle[];
  /** Reads the named cell style `name` (resolved by name identity, see {@link Workbook}; a built-in style also answers
   *  to its name in the workbook profile's locale); `null` when there is none. */
  getCellStyle(name: string): CellStyle | null;
  /** Adds or replaces the `<cellStyle>` entry named `record.name` (names collide by name identity, see {@link
   *  Workbook}; a built-in style also answers to its name in the workbook profile's locale). A custom style the name
   *  resolves to is replaced whole; a built-in one keeps its `builtinId` and `outlineLevel`, even under a custom
   *  record, and takes the record's `name`, `styleXfIndex`, `hidden` and `customBuiltin`. A `builtinId` or
   *  `outlineLevel` past its range, which a file can store, is taken when it equals the resolved style's. Fails with
   *  `StatusCode.AlreadyExists` when the name resolves to a built-in style while the record carries a different
   *  `builtinId`, or when it collides with another style under the wide fold. Absent fields default to
   *  `styleXfIndex` 0, a custom style (`0xFFFFFFFF`), level 0 and both flags false. */
  setCellStyle(record: CellStyleInput): void;
  /** Removes the `<cellStyle>` named `name` (resolved as {@link Workbook.getCellStyle} does); cell formats that used
   *  it are repointed at the Normal style. A name no style has, or that two styles match only under the wide fold,
   *  fails with `StatusCode.NotFound`. */
  removeCellStyle(name: string): void;

  /** Lists the custom table / PivotTable styles (`<tableStyles>`) in file order. */
  listTableStyles(): readonly TableStyle[];
  /** Reads the custom table style `name` (by name identity, see {@link Workbook}); `null` when there is none. */
  getTableStyle(name: string): TableStyle | null;
  /** Adds a custom table style, or replaces the one with the same name
   *  (by name identity, see {@link Workbook}). The name may not be a built-in style name (table, PivotTable or
   *  slicer); a loaded file's custom style with such a name is dropped. Each
   *  element type may appear once and `size` must be at least 1; a `dxfIndex` not below `listDxfs().length` fails
   *  with `StatusCode.IndexOutOfRange`. A first style also sets the
   *  defaults to `TableStyleMedium2` / `PivotStyleLight16`. A name that is already in use cannot take flags that
   *  exclude a kind of its users: replacing a style that a table, a PivotTable or the default of that kind still
   *  uses with `table` or `pivot` false fails with `StatusCode.PreconditionFailed` and changes nothing. */
  setTableStyle(style: TableStyleInput): void;
  /** Removes the custom table style `name` (by name identity, see {@link Workbook}).
   *  Every table using it takes the default table style and every PivotTable using it takes the default
   *  PivotTable style. A default naming it first reverts to the built-in default (`TableStyleMedium2` /
   *  `PivotStyleLight16`). */
  removeTableStyle(name: string): void;
  /** Reads the default table and PivotTable style names. */
  getTableStyleDefaults(): TableStyleDefaults;
  /** Sets the default style names; `""` fails with `StatusCode.InvalidArgument`, an
   *  omitted field keeps its default and `null` removes it. */
  updateTableStyleDefaults(patch: TableStyleDefaultsPatch): void;

  /** The theme's major and minor typefaces; the default theme's when the part is absent or unparseable
   *  (`getThemeColors().source` tells the cases apart). */
  getThemeFonts(): ThemeFonts;
  /** The 12 theme colours in `clrScheme` order, and where they came from: the default theme is reported when
   *  the part is absent or unparseable. */
  getThemeColors(): ThemeColors;
  /** Rewrites the 12 scheme colours (`clrScheme` order, alpha ignored). A
   *  workbook without a theme part first gets a minimal one. */
  setThemeColors(colors: ThemeColorsInput): void;
  /** Rewrites the theme's major and minor typefaces.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setThemeFonts(fonts: ThemeFonts): void;
  /** Sets one script's typeface in the major (`FontScheme.Major`) or minor (`FontScheme.Minor`) font set;
   *  other scripts are unchanged and an unknown script is appended. `Jpan` also
   *  changes `ThemeFonts.*EastAsian`. A workbook without a theme part first gets
   *  one with the full default set. `script` must be four ASCII letters and
   *  `typeface` non-empty, else the call fails with `StatusCode.InvalidArgument`.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  setThemeScriptFont(font: ThemeScriptFontInput): void;
  /** Reads the typeface of `key.script` in the major (`FontScheme.Major`) or minor (`FontScheme.Minor`) font set;
   *  `null` when the set does not list the script. */
  getThemeScriptFont(key: ThemeScriptFontKey): ThemeScriptFont | null;
  /** Lists the script typefaces of the major (`FontScheme.Major`) or minor (`FontScheme.Minor`) font set in file
   *  order; without a theme part (after `resetTheme`, for one) the default Office theme's script typefaces.
   *  `FontScheme.None` fails with `StatusCode.InvalidArgument`. */
  listThemeScriptFonts(scheme: FontScheme): readonly ThemeScriptFont[];
  /** Restores the default Office theme by removing the theme part, so the workbook reports the default theme
   *  (`source` is `Default`). Excel adds a theme part again when it saves the file.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  resetTheme(): void;
  /** Applies a theme file (`.thmx`) as Excel's Page Layout > Themes > Browse does: the theme part is replaced
   *  together with the images the theme uses, and the previous theme's images are dropped. A variant in the file
   *  is ignored (the default theme is applied). Fonts that follow the theme switch to the new theme's faces, and
   *  formulas are recalculated when the theme's font faces change. Refusing the theme leaves the workbook
   *  unchanged. Empty bytes fail with `StatusCode.InvalidArgument`, bytes that are not a zip archive with
   *  `StatusCode.IoZipCorrupt`, a package without a theme with `StatusCode.IoRelationshipBroken`, an unparseable
   *  theme with `StatusCode.IoXmlParse` and an archive over 64 MiB with `StatusCode.SecurityResourceLimit`. When
   *  memory runs out while the package is unpacked or its XML is parsed, it fails with `StatusCode.OutOfMemory`.
   *  Windows Excel's behaviour is unmeasured.
   *
   *  In automatic calculation mode, this edit can calculate before returning and throws
   *  `FormulonError` if calculation fails. A calculation callback cannot call this method
   *  (`StatusCode.GraphRecalcReentrant`). */
  applyTheme(bytes: BytesInput): void;
  /** Writes the current theme as a theme file (`.thmx`) that `applyTheme` accepts: the theme part (the default
   *  Office theme when the workbook has none) and the images it uses, without a thumbnail. Fails with
   *  `StatusCode.IoXmlParse` when the workbook's theme part cannot be parsed, and with `StatusCode.OutOfMemory`
   *  when memory runs out while it is parsed or the file is packed. */
  saveTheme(): Uint8Array;
  /** Resolves a colour specification to ARGB against the theme and the
   *  indexed palette; `context` decides what an automatic colour means. The tint applies to every kind but
   *  none, auto and indexed 64, quantised as a stored spreadsheet tint is. */
  resolveColor(spec: ColorFieldsInput, context: ColorContext): ResolvedColor;

  /** Reads the workbook's `<workbookProtection>`; `null` when the workbook has none (one with every lock off is
   *  a record). */
  getWorkbookProtection(): WorkbookProtection | null;
  /** Replaces the modelled `<workbookProtection>` attributes; `null`, like a record with nothing set, removes the
   *  element. */
  setWorkbookProtection(protection: WorkbookProtectionInput | null): void;

  /** Parses `text` as `INDIRECT` reads a reference under the workbook's Excel profile: A1, or R1C1 with the
   *  Excel profile's letters when `options.r1c1` is set. Accepts an optional local sheet qualifier, `$` markers, a
   *  range in either order and whole columns / rows. Anything else (3D, external, named, structured or
   *  multi-area references, surrounding whitespace, a sheet name over 31 characters, an R1C1 relative axis
   *  without a base) fails with `StatusCode.ParserInvalidReference`, its `parseError` covering the whole text.
   *  Throws `TypeError` when only one of `baseRow` / `baseCol` is given; a base outside the grid fails with
   *  `StatusCode.InvalidArgument`. */
  parseReference(text: string, options?: ReferenceNotationOptions): ParsedReference;
  /** Writes the inclusive rectangle as A1 reference text: `A1`, `$A$1:$B$2`, `B:D` (every row), `2:11`
   *  (every column), with the sheet name quoted as a stored formula quotes it. A coordinate outside the
   *  grid or an unordered rectangle fails with `StatusCode.InvalidArgument`. `range` is an A1 range, a
   *  {@link CellRect} or a {@link ParsedReference} (which brings its `sheetName`). */
  formatReference(range: ParsedReference | CellRect | string, options?: FormatReferenceOptions): string;
}
