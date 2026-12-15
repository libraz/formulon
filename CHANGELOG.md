# Changelog

All notable changes to Formulon are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### BREAKING

- C: `fm_sheet_format_defaults_t` grew to carry the field below, so callers
  compiled against the earlier header rebuild.
- C: `fm_shape_info_t`, `fm_shape_spec_t` and `fm_shape_patch_t` grew to carry
  the shape text keys below; callers compiled against the earlier header
  rebuild.
- **Shapes.** An inserted shape carries the style, default text body and
  default name Excel writes. A filled preset gets the themed fill, line and
  light text; open presets (arcs, brackets, braces) and connectors get the
  line-only style. A shape inserted with only a fill or only a line now also
  has the other from its style; pass `fill: { none: true }` or
  `line: { none: true }` to draw nothing. Text boxes, connectors and the shapes
  of Excel's gallery are named with the locale's word and the object id less
  one, so on the default profile an inserted rectangle is `Rectangle 1` where
  it was `Shape 2`; any other preset stays `Shape <id>`.

### Added

- `SheetFormatDefaults.effectiveVisibleRowHeightPt` (Python
  `effective_visible_row_height_pt`, C `effective_visible_row_height_pt`): the
  height a row with no height of its own takes when it is shown. It equals
  `effectiveDefaultRowHeightPt` unless the sheet hides rows by default
  (`zeroHeight`).
- Shape text-body keys, readable, settable on insert and patchable or
  clearable in every binding: `textAnchor`, `textAlign`, the four insets
  (`textInsetLeftPt` ... `textInsetBottomPt`, in points), `fontSizePt`
  (1..4000) and `fontColor` (Python `text_anchor` ... `font_color`; C
  `fm_shape_text_anchor_t`, `fm_shape_text_align_t`; JS `ShapeTextAnchor`,
  `ShapeTextAlign`). Writing back what a shape reads changes nothing; a
  connector or group refuses a text key that differs from what it reads
  (`InvalidArgument`).
- `Shape.getEffectiveStyle()` (Python `Shape.get_effective_style()`, C
  `fm_sheet_get_shape_effective_style`): the fill, line, font scheme, font
  colour and font size a shape is drawn with after its style references are
  resolved against the theme.

### Changed

- Setting `defaultRowHeightPt` (`default_row_height_pt`) without `customHeight`
  (`custom_height`) also sets `customHeight`, and clearing it clears
  `customHeight`; a stated `customHeight` wins.
- `ShapeInput.textVert: null` (and the Python and C equivalents) states no
  vertical text direction instead of raising.

### Fixed

- Pasting or duplicating a shape that still has its default name renumbers the
  name as Excel does.
- The default theme carries the format scheme Excel writes.
- On Mac profiles a stated default row height without `customHeight` gives way
  to the Normal font's row height on screen, as Excel does. This is the value
  of `effectiveDefaultRowHeightPt` (`effective_default_row_height_pt`) and of
  `getRowHeightPt` (`get_row_height_pt`, `fm_sheet_get_row_height_pt`) for rows
  without their own height; print layout keeps the stated height.

## [0.20.0] - 2026-12-13

0.20 lets a program register its own functions for use in formulas, in C,
both JavaScript packages and Python. A workbook that holds a circular
reference now calculates as Excel does: with iterative calculation off its
cells keep their previous values, and in automatic mode an edit calculates
before it returns. A program whose workbooks have no circular references meets
only the new default row height of sheets that declare none.

Upgrading from 0.19: see [Upgrading from 0.19 to 0.20](docs/releases/upgrading-0.20.md).

### BREAKING

- **Calculation.** With iterative calculation off, the cells of a circular
  reference and the formulas that read them keep their previous values, or 0,
  instead of reading `#REF!`
  ([iterative calculation off](docs/releases/upgrading-0.20.md#circular-references-with-iterative-calculation-off)).
- In a workbook that holds a circular reference, an edit calculates before it
  returns while the calculation mode is automatic, can report a calculation
  error with the edit applied, and is refused inside a callback
  ([edits that calculate](docs/releases/upgrading-0.20.md#edits-that-calculate)).
- An explicit recalculation advances every iterating circular reference by one
  solve even when nothing is dirty, and in automatic mode first calculates
  pending edits as a separate calculation
  ([explicit recalculation](docs/releases/upgrading-0.20.md#explicit-recalculation)).
- **Geometry.** A sheet that declares no default row height reports the
  profile's Normal-font row height on screen instead of 102/7 pt, and saving
  it to `.xlsb` writes that height
  ([default row height](docs/releases/upgrading-0.20.md#default-row-height)).

### Added

- **API.** Host functions: register a workbook-scoped function for formulas
  with `fm_workbook_add_host_function`, `addHostFunction` or
  `add_host_function`, read and list the registrations, and remove one or all
  of them (`removeHostFunction`, `clearHostFunctions` and their C and Python
  forms). A callback receives scalars, arrays, references and omitted
  arguments, and a synchronous call from a cell can identify that cell.
- A host function answers synchronously, asynchronously (a promise, a future
  or a C token) or as a stream (`HostCall.emit`, `HostCall.end`); a pending
  cell reads `#BUSY!` until a recalculation publishes the result, and C ends a
  token with an error through `fm_workbook_post_host_failure`. Callbacks run
  on the calculating thread, or on parallel workers for C functions marked
  `thread_safe`; results may be posted from any thread.
- **Files.** A formula that calls a host function is saved in `.xlsx` and
  `.xlsb` in the form Excel keeps, with its cached result. Excel keeps that
  result on open unless the function is registered with `recalc_always`
  (`recalcAlways`), which saves the formula as always-calculate.
- A workbook Formulon creates carries Excel 365's file version for the
  profile's host, calculation ID and calculation-feature list in `.xlsx` and
  `.xlsb`. A loaded workbook keeps what its file held, absent values included.

### Changed

- **Files.** Saving writes the always-calculate mark (`ca="1"` in `.xlsx`, the
  always-calculate flag in `.xlsb`) on stale formulas whenever the file would
  keep its cached values on open, and on the cells of a circular reference and
  the cells that read them.
- A loaded workbook holds its circular references from those marks before any
  recalculation, so `listCircularReferences` and `list_circular_references`
  report them at once. A workbook Formulon created, calculated and saved
  reloads with no pending formulas, and Excel opens it with its cached
  values.

### Fixed

- **Calculation.** With iterative calculation on, an ad-hoc formula and a
  conditional-format, validation or filter formula read a cell of a circular
  reference at its stored value instead of running one iteration ahead.
- A formula rewritten by a row or column insert or delete or a sheet or table
  rename, or moved by a range move, keeps its cached value until the next
  recalculation instead of reading blank in manual calculation, and an
  iterating circular reference continues from its last value.
- **Formulas.** A call to a name in a linked workbook, as in `[1]!name(...)`,
  is accepted on entry, saves to `.xlsx` with its link index and to `.xlsb`
  as a formula, and evaluates to `#NAME?` unless a host function of that name
  is registered.
- **Files.** Saving to `.xlsb` keeps calls to add-in functions and to functions
  without a built-in ID, where it kept only the cached value. A call with more
  than 254 arguments still saves as its cached value.
- Defined-name bodies are stored and saved without a leading `=`, including
  bodies loaded from `.xlsx` with one; Excel refuses to open a file whose name
  body starts with `=`.
- External links to Windows drive and UNC paths are saved with the targets
  Excel on Windows writes for a book on the same drive, in the same folder, on
  another drive or on a UNC share. The book's absolute-path record uses
  backslashes for such paths, and UNC paths display correctly in formula text.

## [0.19.0] - 2026-11-23

0.19 makes the C ABI, the two JavaScript packages and the Python package one
interface with the same names, records and error model, and brings file output,
calculation and formula entry closer to Excel. Almost every 0.18 program needs
changes, most of them renames, and a C caller must recompile.

Upgrading from 0.18: see [Upgrading from 0.18 to 0.19](docs/releases/upgrading-0.19.md).

### BREAKING

- **Bindings.** Names follow one convention in C, JavaScript and Python, and
  the former names are removed with no aliases
  ([name migration](docs/releases/upgrading-0.19.md#name-migration)).
- Sheet-scoped calls move to a `Sheet` handle (`wb.sheet(key)`), and `Table`,
  `Pivot`, `PivotCache` and `Drawing` are handle classes that `list*` calls
  return ([sheet handles](docs/releases/upgrading-0.19.md#sheet-handles)).
- Failures throw `FormulonError` in JavaScript and raise `FormulonError` or a
  subclass in Python, sorted by what the argument addresses; there are no
  status envelopes ([every binding](docs/releases/upgrading-0.19.md#every-binding)).
- Status codes are renumbered, retired or removed and named `FM_STATUS_*` /
  `StatusCode`; several failures change status, and engine ceilings, `.xlsb`
  loads included, report `SecurityResourceLimit` with a `part=` context
  ([every binding](docs/releases/upgrading-0.19.md#every-binding)).
- `CellRect` replaces the per-feature range records, absent reads `null`, units
  are named by suffix, collections use one `list*` method and `update<X>(patch)`,
  and several enums are merged or renumbered
  ([method shape changes](docs/releases/upgrading-0.19.md#method-shape-changes), [enums](docs/releases/upgrading-0.19.md#enums)).
- Strings: an empty string is no longer an absent value, so it is refused where
  Excel cannot store it, and a lone UTF-16 surrogate fails with
  `BindingUtf8EncodingError` instead of being stored as U+FFFD
  ([empty strings](docs/releases/upgrading-0.19.md#empty-strings), [every binding](docs/releases/upgrading-0.19.md#every-binding)).
- C ABI: sheet functions take `size_t sheet_index`, counts come through
  out-parameters, input records are `const` with `struct_size`, and
  `fm_workbook_load` and the chart and shape records change. Recompile
  ([C ABI changes](docs/releases/upgrading-0.19.md#c-abi-changes)).
- JavaScript: `createFormulon()` resolves to `Formulon`, a value is a union on
  `kind`, `setValue` reads a leading `=` as a formula, malformed arguments throw
  `TypeError`, and the declarations need TypeScript 5.7
  ([JavaScript and TypeScript callers](docs/releases/upgrading-0.19.md#javascript-and-typescript-callers)).
- Python: tuple results are frozen dataclasses, some signatures take a record
  in place of keywords, positions are code points, `FormulonError` carries
  `.code`, and Python 3.10 is required
  ([Python callers](docs/releases/upgrading-0.19.md#python-callers)).
- A cell holding an in-cell picture reads as a new value kind,
  `ValueKind.Picture` (C `FM_VALUE_KIND_PICTURE`), where it read `#VALUE!`; a
  `switch` over every kind needs a new case
  ([picture values](docs/releases/upgrading-0.19.md#picture-values)).
- Setters refuse what Excel refuses to store or open: overlapping or colliding
  merges, tables and names, names outside Excel's syntax, format defaults,
  protected ranges, sparkline sources and chartsheet page settings
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- Setters also refuse excluded style kinds, a changed cell-style id, repeated
  conditional-format ids, colour-scale automatic thresholds, colours without a
  kind, repeated pivot names, bad `sortByField` targets and numeric date groups
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- Row and column edits take `(first, last)`; an insert that would push content
  off the grid fails, and conditional formats and validations grow over cells
  inserted next to them
  ([method shape changes](docs/releases/upgrading-0.19.md#method-shape-changes)).
- Cell storage: a blank cell exists only while it has a format of its own,
  `setRangeXfIndex` over whole rows or columns writes row or column formats,
  and `snapshotRangeXfs` writes capture version 2
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- Hyperlinks are keyed by their range: `setHyperlink(link)` takes a required
  `range`, overlapping links coexist, setting one applies the Hyperlink cell
  style and the target is stored as Excel stores it
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- Reads and defaults follow Excel: fonts report their theme face, family and
  charset, format codes use the profile's vocabulary, validation booleans
  default to true, and `activeSheet()` follows Excel's open rule
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- **Formulas.** Formula entry refuses what Excel refuses, among them argument
  counts, the newer error literals, non-reference `:` endpoints and a typed
  `ANCHORARRAY` call; stored formulas still load
  ([formula entry](docs/releases/upgrading-0.19.md#formula-entry)).
- Formula text takes Excel's spelling on entry and `.xlsx` load (`=sum(a1)`
  reads `=SUM(A1)`), with a leading `=` and `@` structured references, and a
  sheet qualifier naming no sheet adds an external link
  ([formula entry](docs/releases/upgrading-0.19.md#formula-entry)).
- A loaded workbook keeps its cached values when Excel would: a manual book, or
  an automatic one saved by the current Excel, recomputes only what its file
  marks stale. `recalcFull()` recomputes everything
  ([calculation on load](docs/releases/upgrading-0.19.md#calculation-on-load)).
- `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count characters by the
  workbook's Compatibility Version, so under the default Windows profile a new
  workbook counts a character outside the BMP once
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- **Files.** An `.xlsb` save of a feature the binary records cannot hold fails
  with `IoFeatureNotWritable` and writes nothing, where it left the feature
  out, and so does `setCellPicture` on a book keeping its rich values as stored
  ([`.xlsb` saves that fail](docs/releases/upgrading-0.19.md#xlsb-saves-that-fail)).
- **PivotTables and tables.** A pivot report growing over occupied cells is
  left blocked with `#SPILL!`, `setAnchor` acts as cut and paste, a
  `refreshOnLoad` cache refreshes on open, and a deleted source keeps its cache
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- `addTable` numbers blank and repeated column names instead of refusing them,
  typing into a header renames the column, and the header and totals toggles
  write and delete their cells
  ([behaviour changes](docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name)).
- **Command line.** `dump --view` replaces the per-view flags, plain output
  escapes only newline, carriage return, tab and backslash, `paginate` prints
  new keys, and a usage error exits 64 and a formula syntax error 65
  ([command-line users](docs/releases/upgrading-0.19.md#command-line-users)).

### Added

- **API.** Typed and native reads (`getTypedValue`, `getTypedValues`,
  `getDate`, `getUsedRange`, `iterRows`, `evaluateTypedFormula`), `*Input`
  records that accept what the getters return, and `Workbook.dispose()`.
- `parseReference` / `formatReference` convert reference text,
  `localizeFormula` / `canonicalizeFormula` handle the profile's R1C1 spelling,
  and `FormulonError.parseError` reports where a formula fails to parse.
- `localizeDefinedName` and `resolveDefinedNameKey` give the spelling and
  scope a defined name is shown and stored under.
- `convertCivilToSerial` / `convertSerialToCivil` convert dates in the 1900
  and 1904 systems, and `listProfileIds()` lists the behaviour profiles.
- `Workbook.load(bytes, { profileId })` loads under a profile, and a workbook
  location (`getLocation` / `setLocation`) gives `CELL("filename")`, link
  targets and formula text the folder and file name Excel would use.
- `getCompatibilityVersion` / `setCompatibilityVersion` read and set Excel's
  Compatibility Version, which `.xlsx` and `.xlsb` read and write.
- `recalcFull()` / `recalcFullParallel()` recompute every formula,
  `Sheet.isCellStale` reports a formula not computed since its inputs changed,
  and `listCircularReferences()` lists the cells in an unresolved cycle.
- `applyTheme(bytes)` / `saveTheme()` apply and save a `.thmx` theme.
- `Workbook.copySheet` duplicates a worksheet as Excel's Move or Copy does,
  with its names, tables, PivotTables, pictures and charts.
- `Sheet.insertCells` / `deleteCells` shift a band of cells in a `CellShift`
  direction, and rows inserted inside a table take its calculated columns.
- Chartsheets load, save and convert between `.xlsx` and `.xlsb`; `Sheet.kind`
  tells them apart, `Sheet.getChart()` reads the chart, and their protection,
  view, page setup, margins and header and footer are readable and settable.
- In-cell pictures (Excel's Place in Cell): `getCellPicture` / `setCellPicture`
  read and set them, a formula carries the picture as a value (`TYPE` is 128),
  and `ExcelPicture` stores one through `setValue`.
- `insertHyperlinkAt` / `removeHyperlinkAt` edit the hyperlink list by
  position, and `removeHyperlink(range)` removes every link it intersects.
- `listCellXfIndices` and `listShowPhoneticCells` list formatted blanks, and
  `setRowAutoHeight` and `getArrayFormula` / `setArrayFormula` are added.
- `getSpill` reports a spill blocked with `#SPILL!`, with `Spill.cause` and
  `Spill.anchor`, and `Pivot.getSpill()` reports the range a pivot report needs.
- **Formulas.** `ECMA.CEILING`; `GROUPBY` takes its field relationship argument,
  and `GROUPBY` / `PIVOTBY` accept a total depth beyond 2 and a relative-to
  argument.
- **Files.** Saved `.xlsx` and `.xlsb` files carry Excel's rich error values
  (`#SPILL!`, `#CALC!`, a `#VALUE!` with a reason), and loading reads them back.
- `.xlsb` gains what only `.xlsx` had: pictures and charts, PivotTables read
  into the model, notes and threaded comments, AutoFilter and sort state, print
  and phonetic settings, named cell styles and custom table styles.
- Custom views survive a save between `.xlsx` and `.xlsb`, AutoFilter included.
- **PivotTables and tables.** `PivotCache.refresh()` rebuilds a cache from its
  source and re-projects its pivots, moving cell formats with their items, and
  `getWorksheetSourceRange()` reports what the source resolves to.
- Pivot grouping as Excel's Group command does it: `setFieldNumericGroup`,
  date groups with labels in every UI locale and the Japanese calendar, read
  back through `getFieldDateGroup` / `getFieldNumericGroup`.
- Pivot report options (subtotals, blank rows, repeated labels, `showDetail`,
  sorting, captions, `showAll`), calculated fields and items, loaded filters of
  every type, `Pivot.showDetails` and `PivotCell.expansion` for the buttons.
- `Table.renameColumn`, `Table.insertRows` / `insertColumns`, and
  `Table.update({ columns })` for totals and calculated columns.
- **Conditional formatting and styles.** `setCfRulePriority` places a rule at a
  priority, rule calls take a `CfRuleRef` (an id or a list position),
  `getCellFormat` reports a format's source, and a rule takes a `format` patch.
- **Drawings and charts.** Chart paint reads a `DrawingColor` with its base
  colour and transforms; chart and plot area paint, line ends and the system and
  long dash presets are readable and settable.
- Shapes read and write connector glue, preset adjust values, text direction
  and flips; pictures read and write rotation and flips.
- Every drawing has `hidden`, `description` and `name`; shapes and slicers take
  a z-order, chart patches gain minor units and gridlines, label position, style
  and "Show #N/A as an empty cell", and sparkline groups carry `rightToLeft`.

### Changed

- **API.** Error messages name the call and the parameter path first, and
  Python runs one WebAssembly instance per process, so calls are serialised.
- **Formulas.** `SIN`, `COS`, `TAN`, `EXP`, `LN`, `LOG`, `POWER` and their
  relatives no longer use the host math library: a result can differ from
  0.18.0 in the last bit and is the same on macOS, Linux and WebAssembly.
- A 3-D span is recognised in Excel's shapes and quoted as one unit, and moving
  a sheet past the other endpoint shrinks the span as Excel does.
- A built-in defined name (`Print_Area`, `_FilterDatabase`) is reached and
  stored as Excel does when typed without its prefix or in the profile's
  language, and `getFunctionMetadata` reports the argument counts entry accepts.
- **Files.** Saves write styles as Excel does: unused and duplicate cell formats
  and dxfs are dropped and renumbered, built-in styles take the profile
  language's names, and rule blocks follow Excel's order.
- Opening a file merges conditional-format rules and rewrites their ranges as
  Excel does on open, so a sheet can list fewer rules than the file holds.
- A save writes only the external links something references, numbered by
  first use, and a cached sheet with no data reads `#REF!`.
- A save under a `ja_JP`, `zh_CN`, `zh_TW` or `ko_KR` profile gives each sheet
  without phonetic settings the locale's phonetic font, as Excel does.
- Threaded comments are saved with their legacy note in the profile's UI
  language, CRLF line breaks and replies by creation time, and `created` in UTC.
- A PivotTable cache saves whether its source was edited since the last refresh
  (`dataSourceClean`), and edited or new pivots are saved with their row and
  column items instead of asking Excel to rebuild them on open.
- `listPassthroughs()` and the dropped-part counts report only what a save
  loses, and `deferredFeatureCount` / `skippedFeatureCount` count every
  feature a save or load leaves out.
- Opening an `.xlsb` whose workbook part points outside the package fails with
  the zip-path status, and a protected range's security descriptor reads back
  in Excel's spelling.
- **Tables and styles.** A column inserted inside a table is named from its
  left neighbour, writing a totals-row cell updates the column's totals
  setting, and `removeTableStyle` re-points its users to their default style.
- `getCellStyle` and its siblings find a built-in style by its name in the
  profile language, and `updateCellFormat` merges a patch the same way in every
  binding.
- Under a Mac profile, column geometry and pagination use Mac Excel's widths for
  the Normal font; `win-*` profiles are unchanged.
- **Drawings and charts.** Chart type changes and new charts over dates follow
  Excel, chart and shape colours take theme references, a glued connector is
  re-routed when its shapes move, and default drawing ids count per sheet from 2.
- **Command line.** The tools apply `--profile` at load and set the workbook
  location from the input path.
- The WASM size ceiling is 6 MiB uncompressed and 1920 KiB Brotli, up from
  4.5 MiB and 1280 KiB.

### Removed

- **API.** `fm_cf_color_t`, the `*_argb` fields, `CfColor`, `fillRgb` /
  `lineRgb`, `EvalArrayResult`, `fm_workbook_evaluate_formula` and the other
  replaced C functions
  ([C ABI changes](docs/releases/upgrading-0.19.md#c-abi-changes)).
- The singleton `remove*` / `clear*` methods, `addHyperlink`,
  `setTableColumnTotals`, sheet protection's `enabled`, `DrawingObject.mediaPath`
  and the raw cell-count and cell-at exports of the JavaScript packages.
- `FilterOperator`, `ChartBlanksAs`, `SparklineEmptyCells`, Python
  `Value.to_python()` and `FormulonError.status`, and the `todaySerial`
  argument of `evaluateCfRange`.
- The CLI-only statuses 7005 to 7007, and the `--formulas`, `--values`,
  `--sheets` and `--metadata` flags.
- **Files.** Smart tags and a sheet view's `<pivotSelection>` are no longer kept
  through a save, as Excel's own save drops them.

### Performance

- Both WebAssembly builds are smaller: the link and the bundled third-party
  libraries are optimised for size, and helpers are shared.
- Text criteria (`COUNTIF`, `SUMIFS`), non-ASCII lookups, `TEXT` over many
  cells and cross-sheet reads of formula cells are faster.
- A range format costs memory in proportion to its rows, not its cells.

### Fixed

- **API.** In JavaScript an in-workbook hyperlink reads `target: null`, several
  flags no longer read true when false was stored, and Python reads `NOW()` and
  the other unpinned clocks in local time instead of UTC.
- **Formulas.** `OFFSET`, `INDIRECT`, `INDEX`, `XLOOKUP`, `TAKE`, `DROP`, `IF`,
  `CHOOSE`, `LET` and lambda calls return the reference they select, so
  `SUBTOTAL`, `COUNTIF`, `ISREF` and the like read it as the range itself.
- 3-D references give the results Excel gives under `:`, intersection, union,
  parentheses, `INDEX` and the arms of `IF`, `CHOOSE`, `IFS` and `SWITCH`.
- Lookup functions (`VLOOKUP`, `HLOOKUP`, `MATCH`, `LOOKUP`, `XLOOKUP`,
  `XMATCH`, `INDEX`, `CHOOSE`, `INDIRECT`) return what Excel returns for blank
  lookup values, wildcards, array indices, whole columns and sheet names.
- Conditional aggregates and database functions match error criteria, read
  their sum ranges and report field errors as Excel does.
- Financial functions (`AMORDEGRC`, the coupon and price family, `IRR`,
  `MIRR`, `XIRR`, `XNPV`, `NPV`, `YEARFRAC`, `SERIESSUM`) follow Excel's date
  rules, argument coercion and error order.
- Statistical and matrix functions (`PERCENTILE`, `QUARTILE`, `PERCENTRANK`,
  `FREQUENCY`, `LINEST` and its family, `MMULT`, `MODE`, `ERROR.TYPE`) coerce
  and check their arguments as Excel does.
- When several arguments fail, a call reports the error Excel reports, and
  date, text and lookup functions evaluate per element over arrays.
- `TEXT`, `TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`, omitted arguments of
  `SEQUENCE`, `TEXTJOIN` and the like, and Mac ja-JP text comparison of
  prolonged sound and voiced marks give Excel's results.
- Spills, implicit intersection and one-cell arrays read as Excel reads them,
  and `GROUPBY` / `PIVOTBY` give `#VALUE!` for an array-returning function.
- Structured references and references into other workbooks evaluate as the
  ranges they denote, and `LET` and `LAMBDA` names follow Excel's rules.
- Data-validation formulas read a range under an operator as its top-left
  cell, structural edits spell deleted references as Excel does, and deleting a
  sheet keeps the sheet-scoped names other sheets use.
- **Files.** Excel refused to open an `.xlsb` with formulas over a table or
  re-saved with PivotTables or custom views, a table column with a header
  format, and an `.xlsx` with a second window's pivot selection.
- Saved files opened in Excel with columns hidden, custom row heights scaled
  or the view scrolled down, and a theme edit was lost on Mac; columns, sheet
  views, `.xlsb` row records and the theme version are now written as Excel does.
- In-cell pictures and other rich values survive a save; they came back as
  `#VALUE!`.
- An `.xlsb` save stored a CSE array formula or a validation formula with a
  range under an operator so that Excel computed a different result, and stored
  the later criteria ranges of `MAXIFS` / `MINIFS` with the wrong class.
- `.xlsb` loads keep Fit to page, outline settings, page setup, margins and
  validation input modes, and saves to `.xlsx` keep the
  header, footer and page breaks, cell watches, ignored errors and scenarios.
- An `.xlsb` save writes a data bar's formula minimum or maximum, keeps a
  drawing holding form controls and survives renaming or deleting a sheet with
  extension rules; an `.xlsx` save of an `.xlsb` chartsheet is a valid package.
- Saves keep the stored codes of the built-in currency and accounting number
  formats, a colour-only dxf fill, and a font with no colour as automatic.
- Conditional formats and validations referring to another sheet load from
  `.xlsx` and `.xlsb`, and `.xlsb` keeps a qualified `#REF!`.
- Loads read an `.xlsx` date with fractional seconds as the exact serial, show
  a listed row on a sheet whose rows default to hidden, and let formulas read a
  macro sheet's values, whose shared strings an `.xlsx` save now keeps.
- Row and column edits move form controls and OLE objects with their legacy
  shapes, and a delete covering a move-and-size object removes it.
- **PivotTables.** Row and column grand totals were swapped when a PivotTable
  was read from or saved to `.xlsx`.
- A field with a numeric range grouping on itself shows Excel's ranges, a
  field sorted by a value field keeps that sort, and a page field showing one
  of several items reads "(Multiple Items)".
- Data fields keep their base field and item through a save, a cache read from
  `.xlsb` loads its dates as dates, and API-built caches carry the shared-item
  hints Excel needs, so it no longer asks to repair the file.
- Pivot layout for numeric label filters, column-only pivots and the classic
  layout without row fields matches Excel.
- **Conditional formatting and validation.** Text rules (`containsText`,
  `beginsWith` and the like) format the cells their stored formula selects, and
  a data bar without an extension is drawn as Excel 2007 draws it.
- AutoFilter custom criteria with wildcards, a literal-comparison flag or empty
  text filter as Excel does, an icon filter with no icon opens, and an
  ascending slicer sort order no longer fails.
- A new workbook under a Windows profile states its Normal font's default row
  height, and a threaded-comment mention after a line break lands where Excel
  puts it.
- **Drawings and charts.** A bare `autoTitleDeleted` reads as true, so editing a
  pie adds no title, and a one-space chart title is kept.
- **Command line.** `formulon paginate` exits with the library status when
  reading page breaks fails.

## Earlier releases

Releases up to 0.18.0 are in the [changelog archive](docs/releases/changelog-archive.md).

[Unreleased]: https://github.com/libraz/formulon/compare/v0.20.0...HEAD
[0.20.0]: https://github.com/libraz/formulon/compare/v0.19.0...v0.20.0
[0.19.0]: https://github.com/libraz/formulon/compare/v0.18.0...v0.19.0
