# Changelog

All notable changes to Formulon are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.22.0] - 2026-12-29

0.22 brings the API into line with Excel's own rules: records, flags and
formulas that Excel would refuse or repair are refused when they are set, and
values read back the way Excel stores them. Many C structs change layout, so
a C caller recompiles and edits its code. Every binding has new refusals and
reshaped records.

Upgrading from 0.21: see [Upgrading from 0.21 to 0.22](docs/releases/upgrading-0.22.md).

### BREAKING

C ABI:

- **Conditional-format records.** The booleans of `fm_cf_rule_t` are
  `fm_tristate_t`, data-bar lengths need their `has_` flag, and the payload
  of `fm_cf_rule_patch_t` moves into the `color_scale`, `data_bar` and
  `icon_set` sub-patches
  ([conditional-format records](docs/releases/upgrading-0.22.md#conditional-format-records)).
- **Style records.** Alignment and protection are nested `fm_alignment_t` and
  `fm_cell_protection_t` records in `fm_cell_xf_t` and `fm_dxf_t`, and the
  `apply_*` fields are `fm_tristate_t`, so `1` now means false
  ([style records](docs/releases/upgrading-0.22.md#style-records)).
- **Flags and integer fields.** A 0/1 flag refuses any other value, the
  `fm_data_validation_patch_t` flags change from tristate to 0/1, and bounded
  settings, `fm_font_t.charset` and the outline levels are `int32_t`
  ([flags and integer fields](docs/releases/upgrading-0.22.md#flags-and-integer-fields)).
- **Date-group items.** `fm_date_group_item_t` grows from 12 to 24 bytes, so
  an array of them has a new stride
  ([AutoFilter](docs/releases/upgrading-0.22.md#autofilter)).
- **Error codes.** `fm_error_code_t` is an enum, and the error setters take an
  `int32_t`
  ([error code enum](docs/releases/upgrading-0.22.md#error-code-enum)).
- **Chart legend.** `fm_chart_spec_t.has_legend` moves before `legend` and
  must be 1 for `legend` to count
  ([chart records and references](docs/releases/upgrading-0.22.md#chart-records-and-references)).

Every binding:

- **Function catalogue.** `fm_get_function_metadata`, `fm_get_function_count`
  and `fm_get_function_name_at`, `getFunctionMetadata` / `listFunctionNames`
  and `get_function_metadata` / `list_function_names` take a profile id
  ([function catalogue](docs/releases/upgrading-0.22.md#function-catalogue)).
- **Print-area status.** `FM_STATUS_PRINT_INVALID_AREA` and its binding
  members are removed; an unusable print area reads as none
  ([print-area status](docs/releases/upgrading-0.22.md#print-area-status)).
- **Chart references.** Series and title references read back with a leading
  `=` and are stored sheet-qualified and absolute, `date1904` leaves the chart
  record, and chart patches refuse members the plot cannot hold
  ([chart records and references](docs/releases/upgrading-0.22.md#chart-records-and-references)).
- **Sheet index.** An out-of-range sheet index fails with
  `SheetIndexOutOfRange` on every entry point
  ([sheet index status](docs/releases/upgrading-0.22.md#sheet-index-status)).
- **Number formats.** A code Excel refuses is refused, a workbook holds at
  most 206 custom codes, and getters return codes as Excel reads them
  ([number formats](docs/releases/upgrading-0.22.md#number-formats)).
- **Conditional-format rules.** Thresholds that are not decimal literals are
  formulas, automatic icon-set thresholds and rules missing a required part
  are refused, and read records report fewer absent values
  ([conditional-format rules](docs/releases/upgrading-0.22.md#conditional-format-rules)).
- **AutoFilter.** Top 10 amounts are bounded and truncated, date groups follow
  Excel's open rule, and malformed or inverted inputs are refused
  ([AutoFilter](docs/releases/upgrading-0.22.md#autofilter)).
- **Sheet-qualified references.** Sparkline sources and date axes must name
  their sheet, and a pivot cache worksheet source must not
  ([sheet-qualified references](docs/releases/upgrading-0.22.md#sheet-qualified-references)).
- **Pivot tables.** Numeric grouping no longer adds a `<field>2` cache field,
  edits on a cache with invalid records are refused until a refresh, and day
  intervals and date groups are bounded
  ([pivot tables](docs/releases/upgrading-0.22.md#pivot-tables)).
- **New limits and refusals.** Selections, header and footer sections, font
  names, non-finite colours and fills, and control characters in sheet and
  table names are checked
  ([new limits and refusals](docs/releases/upgrading-0.22.md#new-limits-and-refusals)).

WASM-JS and native addon:

- **Records and required inputs.** `CellXf` nests `alignment` and
  `protection`, `Font.name` is nullable, `getThemeColors` returns `Color`
  records, and a required key left out or `null` is a `TypeError`
  ([JavaScript and Python callers](docs/releases/upgrading-0.22.md#javascript-and-python-callers),
  [required inputs](docs/releases/upgrading-0.22.md#required-inputs)).
- **Native addon.** A `Value` `errorCode` or `pictureId` that is not an
  integer in range is a `RangeError`, and `setThemeColors` refuses a colour
  that is not RGB
  ([JavaScript and Python callers](docs/releases/upgrading-0.22.md#javascript-and-python-callers)).

Python:

- **Argument types.** Floats in integer fields, sets, dicts, generators and
  strings in place of sequences, and non-bytes-like buffers raise `TypeError`;
  several record constructors require arguments they defaulted
  ([Python argument types](docs/releases/upgrading-0.22.md#python-argument-types)).
- **Conditional-format patches.** `update_cf_rule` takes `CfDataBarPatch`,
  `CfIconSetPatch` and `CfColorScalePatch`, and `ConditionalFormat` flags are
  `Optional[bool]`
  ([conditional-format rules](docs/releases/upgrading-0.22.md#conditional-format-rules)).
- **`format_reference`.** `sheet_name=None` with a `ParsedReference` writes no
  qualifier; omit `sheet_name` to keep the record's
  ([Python argument types](docs/releases/upgrading-0.22.md#python-argument-types)).

File behaviour:

- **Default paper and orientation.** A page setup that states no paper reads
  Letter (1), a worksheet with no page setup reads its locale's paper, and a
  chartsheet with none reads landscape
  ([default paper and orientation](docs/releases/upgrading-0.22.md#default-paper-and-orientation)).
- **Saves and loads that now fail.** Some `.xlsb` saves refuse what their
  fields cannot hold, an `.xlsx` save refuses automatic icon-set thresholds,
  and a font family or charset outside the 32-bit range fails a load
  ([saves and loads that now fail](docs/releases/upgrading-0.22.md#saves-and-loads-that-now-fail)).
- **Listing order.** Conditional-format rules list in Excel's block order
  after a load, and defined names list in record order after an `.xlsb` load
  ([listing order](docs/releases/upgrading-0.22.md#listing-order)).

Formula entry:

- **Formula entry refuses what Excel refuses.** Excel 4.0 macro calls, LAMBDA
  in rule formulas, duplicate LET names and other forms Excel will not enter
  are refused, with the new parse errors `EntryMacroCall` and
  `EntryLambdaInRule`; a formula naming a column its table lacks is refused
  too, where Excel leaves the cell blank
  ([formula entry](docs/releases/upgrading-0.22.md#formula-entry)).
- **Relative references in defined names.** A name's relative reference is
  read relative to the cell that uses the name, as Excel reads it; write `$`
  to keep one address
  ([relative references in names](docs/releases/upgrading-0.22.md#relative-references-in-names)).
- **Formulas set into text cells.** A formula set into a cell formatted as
  text (`@`) is stored as the text typed, as Excel stores it
  ([formulas in text cells](docs/releases/upgrading-0.22.md#formulas-in-text-cells)).

### Added

- `DATESTRING` and `NUMBERSTRING`. The Thai functions (`THAIDAYOFWEEK`,
  `THAIDIGIT` and the others) return `#VALUE!`, as Mac Excel does.
- Spill references are operands of `:` and of the intersection operator
  (`=SUM(H1#:J1)`), and a name over a spill stands as a range endpoint.
- A LET result or a parenthesised name can be called (`=(Fn)(1)`), names may
  contain `?`, and `INDIRECT` takes a defined name or a table reference.
- C: `fm_sheet_set_cell_block` writes a rectangle of values, formulas and
  dated numbers as one checked block, and `fm_workbook_begin_edit_batch` /
  `fm_workbook_end_edit_batch` group edits into one recalculation.
- C: `fm_error_code_t` names each error kind with an `FM_ERROR_CODE_*` member.
- Conditional formats: the x14-only icon sets (3 Stars, 3 Triangles, 5 Boxes)
  and formula-valued number, percent and percentile thresholds load, save,
  evaluate and can be set in every binding.
- Conditional formats take an inline format on add (`fm_cf_rule_t.format`,
  `addCfRule` `rule.format` as a `DxfInput`, Python `add_cf_rule` `format`).
- Python `CfDataBarPatch`, `CfIconSetPatch` and `CfColorScalePatch`: an
  omitted key keeps the value and `None` restores the default.
- `EffectiveStyle.protection` (`EffectiveProtection`) reports the locked and
  hidden state a cell is drawn with.
- Every alignment and protection patch key can be cleared.
- `fm_sheet_update_table` and `Table.update` resize a table to another width,
  as Resize Table does.
- Shared formulas are grouped on open and kept and saved as Excel saves them,
  in `.xlsx` and `.xlsb`.
- Python `Workbook.set_iterative_progress`, as `setIterativeProgress` in
  JavaScript.
- Python `format_reference` takes `sheet_name` to override a parsed
  reference's sheet, and `set_cell_picture` accepts any buffer-protocol
  object.
- Chart input record halves `ChartLegendFieldsInput`, `ChartTitleFieldsInput`,
  `ColorFieldsInput` and `ChartDataSourceFieldsInput`; a read marker or labels
  record passes back as a patch, a picture marker's symbol included.

### Changed

- Manual calculation: a formula entered with `fm_sheet_set_formula` or
  `fm_sheet_set_array_formula`, and the binding setters over them, is
  evaluated once at entry.
- A value or formula entered beside a table grows it as Excel's AutoExpand
  does, and a formula entered into an empty table column fills it as a
  calculated column
  ([table growth](docs/releases/upgrading-0.22.md#table-growth)).
- A formula entered into a General cell takes the number format of its
  result, as Excel gives it (`=TODAY()` reads `m/d/yy`)
  ([formats taken at entry](docs/releases/upgrading-0.22.md#formats-taken-at-entry)).
- `JIS` and `ENCODEURL` are `#NAME?` on `mac-*` profiles, which Mac Excel
  lacks; `win-*` profiles, the default included, still answer them
  ([Mac-only names](docs/releases/upgrading-0.22.md#mac-only-names)).
- A call spelled as a built-in function calls the built-in even where LET or
  LAMBDA binds that name
  ([built-in calls over LET names](docs/releases/upgrading-0.22.md#built-in-calls-over-let-names)).
- A plain recalculation reaches the readers of a volatile cell through the
  references they read in their last evaluation; a full recalculation still
  evaluates every formula
  ([volatile readers](docs/releases/upgrading-0.22.md#volatile-readers)).
- `setValues` / `set_values` write the grid as one block: a refused cell
  leaves the whole grid unwritten.
- A `<sheetProtection>` without `sheet="1"` does not protect the sheet, so
  table growth and range moves go through.
- C: a required string or array member left `NULL` in a record or patch
  returns `FM_STATUS_BINDING_NULL_POINTER` (7001) where some entry points
  returned `FM_STATUS_INVALID_ARGUMENT`.
- Error messages and contexts name the refused member by its public path,
  write non-finite numbers as `NaN` / `Infinity`, quote caller text, and lead
  with the call in the bindings.
- Some refusals change class: a negative enum value in a JS patch is a
  `FormulonError`, `Chart.update_axis` with a bad axis id is `NotFoundError`,
  and the native `addCfRule` with absent thresholds or colours is a
  `TypeError`.
- Data-bar `minLengthPct` / `maxLengthPct` above 100 are refused with
  `InvalidArgument` on every binding; read `CfDataBar.gradient` and
  `axisPosition` are never `null`, and the CF input flags default to `null` /
  `None`.
- A conditional-format update drops patch keys equal to the rule's current
  value and checks only the formulas it sets, so a read rule passes back.
- Pivot value filters accept a top or bottom percent above 100 and a count or
  sum of 0, and a stored AutoFilter top 10 amount can be set back as stored.
- Sheet XML fragment setters store prefixed SpreadsheetML in the unprefixed
  spelling, and `fm_sheet_set_page_setup_xml` reads a `pageSetup`
  relationship id under any prefix.
- A two-cell anchor whose end offset precedes its start inside one row or
  column is kept as given, as Excel keeps it; an anchor update whose end cell
  is before its start cell is refused.
- An empty or no-change `marker` or `labels` patch writes nothing, so
  `labels: {}` no longer turns labels on.
- `deferred_feature_count` and `skipped_feature_count` count more of what a
  save or load leaves out.
- Parser recovery reports one error per defect.
- Python reads of engine enums return the enum members.
- CLI: `eval --repeat`, `recalc --threads` and `dump --range` messages name
  the value they refuse, and a value-taking option given no value names what
  it takes. Exit codes are unchanged.
- Python: `wasmtime` may be any release from 49 up to, not including, 52.
- The bundled PCRE2 is 10.50.

### Removed

- C `FM_STATUS_PRINT_INVALID_AREA`, JavaScript `StatusCode.PrintInvalidArea`
  and Python `StatusCode.PRINT_INVALID_AREA`.
- `fm_chart_info_t.date1904` and `ChartProperties.date1904` (JavaScript and
  Python); charts use the workbook's date system.
- `fm_cf_rule_t.has_data_bar_gradient` and `has_data_bar_axis_position`, and
  `fm_dxf_t.alignment_xml` and `protection_xml`.

### Performance

- Loading and saving run faster and allocate less, most of all for books with
  many formulas, shared formulas, merges or pivot records.
- Long LET chains, conditional cycles, running totals over formulas and
  nested `@` no longer take quadratic or exponential time, and SUMPRODUCT
  over whole columns skips their blank cells.
- Listing slicers, row and column edits on sheets with drawings, and chart
  reads and saves over shared or multi-level categories are faster.

### Fixed

API and recalculation:

- **Subnormal numbers.** `fm_sheet_set_number` and `fm_sheet_set_value`, and
  the setters over them (`setNumber`, `setValue`, `setValues`; `set_number`,
  `set_value`, `set_values`), store a subnormal number as 0, as Excel does.
- **Stale results.** Formulas that read cells through a lambda, a LET alias,
  a spill or a range with a computed endpoint recalculate when those cells
  change, and row and column edits recalculate the formulas they move.
- **Parallel recalculation** places spills and writes results in the serial
  order, so its values match a serial recalculation.
- **A 3-D reference over whole sheets** is `#CALC!`; it used to stop the WASM
  module, failing every later call in the process.
- **Iteration.** A file's iteration count runs as stated, 0 included, and an
  iterating calculation solves every cycle and its readers together.

Formulas:

- **Financial.** Coupon, bond, odd-period and depreciation functions follow
  Excel at month ends, on 29 February and in 1904 books; VDB, IRR and MIRR
  over array constants, CUMIPMT, CUMPRINC and TBILL* match Excel.
- **Former Analysis ToolPak functions.** A range of several cells in a
  one-value argument is one `#VALUE!` (`=EDATE(A1:A3,1)`), where it spilled.
- **Analysis ToolPak arguments.** An omitted later argument of GCD, LCM,
  MULTINOMIAL, IMSUM and IMPRODUCT is dropped, BIN, OCT and HEX conversions
  refuse a fraction, and error order follows Excel.
- **Dates.** `DATE(1900,1,60)`, DATEDIF from serial 0, NETWORKDAYS on
  9999-12-31 and NOW's hundredths of a second match Excel.
- **Statistics.** The BINOM family above 2147483646 trials, T.INV, DEVSQ,
  HARMEAN, BETA.DIST at its bounds, Z.TEST, LINEST and its siblings with an
  empty known_x, FORECAST.ETS with array options and LARGE with an array k.
- **Lookup and reference.** MATCH reads match_type by its sign, array
  arguments answer every pair in XLOOKUP, XMATCH, VLOOKUP, HLOOKUP and MATCH,
  and INDEX checks its arguments in Excel's order.
- **References.** Spill references, intersections and unions read as the
  references they denote in ROW, COLUMN, CELL, OFFSET, SHEET, SHEETS, ISREF,
  AREAS, ISFORMULA and the reference operators.
- **Conditional aggregates over a computed array.** COUNTIF, SUMIF and their
  siblings give `#VALUE!` in the array's shape, as Excel does.
- **Criteria and database functions.** Whole-column criteria ranges include
  rows past the data, wildcards and database headers ignore case beyond
  ASCII, and D-functions evaluate formula criteria.
- **Whole columns.** SUMPRODUCT, TEXTJOIN, CONCAT, INDEX, FILTER and the
  lookups read a whole column given by a name, INDIRECT or OFFSET in full.
- **Text.** TEXTBEFORE and TEXTAFTER take an array of delimiters as one set,
  the REGEX functions answer over arrays of texts, VALUETOTEXT shows `λ`, and
  a result past 32767 characters is `#VALUE!`.
- **Number-format display.** Fractions, times separated by a point, formats
  with no digit before the point, `h a/p` and text sections draw as in Excel.
- **Dynamic arrays.** Blank cells picked by IF, IFS, IFERROR, SWITCH, CHOOSE
  or a lambda helper are 0; SORT, SORTBY, UNIQUE, WRAPROWS, EXPAND, SEQUENCE,
  REDUCE and SCAN answer array arguments as Excel does.
- **GROUPBY and PIVOTBY** take a filter that includes the header row, and a
  group holding an array reads as Excel reads it.
- **Names and LAMBDA.** LET and LAMBDA names match in any width or non-ASCII
  case, and CEILING.PRECISE and its siblings take an omitted significance as 1.
- **Information functions.** INFO("release"), INFO("origin"), INFO("recalc")
  and CELL("format") answer as Excel does.
- **Circular references.** ISFORMULA, FORMULATEXT, SHEETS and position-only
  readers over their own cell are not circular.

Files:

- **Loading `.xlsx`.** Namespace-prefixed parts, bad cached cell values,
  lower-case or `$` references, odd boolean and colour spellings and
  External or missing relationships load as Excel loads them.
- **Loading `.xlsb`.** Reversed or off-grid ranges, long hyperlinks, frozen
  panes, sheet format fields, rich-string cells and many records that were
  refused or dropped are kept or counted; a macro sheet loads its values.
- **Saved cells.** Merges, column spans, default rows and the used range are
  saved as Excel saves them.
- **Saved formulas.** Dynamic-array, `ca` and `aca` marks, `.xlsb` token
  classes and name order, function prefixes and stored formula text match
  Excel's saves; saved error details match Excel's.
- **Package parts.** Generated parts no longer collide with kept ones,
  calculation chains and other parts Excel rebuilds are never written, and
  kept macro sheets keep their shared strings.
- **Open-time recalculation.** A book keeps its cached values at open only
  where Excel trusts them, and recalculates when a cell calls a volatile
  function stored without `ca`.
- **Text and phonetic data.** Lone surrogates, `_xHHHH_` attributes,
  rich-value whitespace and phonetic properties survive a round trip.
- **Protection and print.** Non-hex legacy passwords save as Excel saves
  them, automatic page breaks are not written back, and the main sheet view
  is that of window 0.
- **Charts.** Linked titles refresh, a stored reference without its sheet
  shows its cached points, and number formats, colours, categories and
  malformed numbers read and save as in Excel.
- **Chart editing.** Changing the type of a literal series or an empty plot,
  filtering bubble charts and very large series indexes work as in Excel.
- **Drawings.** Moved, rotated, grouped and turned objects keep the frame
  Excel would, connectors in `mc:AlternateContent` re-route, and a snapshot
  without an object id is refused instead of crashing.

Pivots and tables:

- **Pivot loading.** A book with an unreadable or external-source pivot part
  loads, and `.xlsb` reads and writes captions, alternative text, mixed date
  and number caches and calculated fields naming no field.
- **Pivot values.** Date and number items stay distinct, date filters use
  their saved criteria, pivot formulas use the workbook locale, and item
  labels and refreshed items follow Excel.
- **Pivot edits.** Grouping resets a show-as base on that field, top filters
  of 0 keep the highest item, and edits recompute only the pivot's readers.
- **GETPIVOTDATA** answers partial paths, blocked reports through their
  anchor, and arrays in any field or item slot.
- **Tables.** Header formulas and constants become their displayed text,
  calculated columns save as shared groups with their format, and one-row
  tables resolve their structured references.

Formatting and print:

- **Styles.** Tints, font family and charset, font flags, differential
  borders, named-style include flags and custom table styles round-trip as
  Excel writes them.
- **Number formats.** Ids, codes, escapes and narrowing are saved and read
  back as Excel does in each locale.
- **Mac column widths and row heights.** Mac profiles snap column widths to
  whole pixels and open a default row height without `customHeight` at the
  height Mac Excel lays out.
- **Conditional formats.** Rule areas and order, data-bar lengths and bounds,
  above-average rules, blank and text rules, colour-scale steps and rules
  under row and column edits match Excel.
- **Data validation.** Ignore blank reads an empty cell as Excel does, and
  validations cut by row and column edits keep Excel's order.
- **Print.** Print areas and titles are evaluated as references, paper codes
  print on their own sizes, and Mac pagination follows Mac Excel's page body.

## [0.21.0] - 2026-12-15

0.21 makes an inserted shape the shape Excel inserts: it carries the style,
the default text body and the name Excel gives it in the workbook's locale.
Shapes also gain text-frame properties and a getter for the paint and
font they are drawn with. A C caller recompiles, and a program that relied on
`Shape <id>` names or on an unstyled inserted shape has changes to make.

Upgrading from 0.20: see [Upgrading from 0.20 to 0.21](docs/releases/upgrading-0.21.md).

### BREAKING

- **C structs.** `fm_sheet_format_defaults_t`, `fm_shape_info_t`,
  `fm_shape_spec_t` and `fm_shape_patch_t` grew, so C callers recompile
  ([C ABI callers](docs/releases/upgrading-0.21.md#c-abi-callers)).
- **Result records.** `ShapeProperties` and `SheetFormatDefaults` gained
  members in TypeScript, and Python's `ShapeProperties` gained fields; code
  that builds these records itself supplies them
  ([JavaScript and Python callers](docs/releases/upgrading-0.21.md#javascript-and-python-callers)).
- **Inserted shapes.** An inserted shape carries Excel's style and default
  text body, so a shape inserted with no fill or line is drawn with the
  themed ones, and a text box has a white fill and a grey outline and reads
  `textVert` as horizontal
  ([inserted shapes](docs/releases/upgrading-0.21.md#inserted-shapes)).
- **Shape names.** Text boxes, connectors and the shapes of Excel's gallery
  are named with the locale's word and the object id less one: on the default
  profile an inserted rectangle is `Rectangle 1` where it was `Shape 2`
  ([default shape names](docs/releases/upgrading-0.21.md#default-shape-names)).
- **Default row height.** Setting `defaultRowHeightPt`
  (`default_row_height_pt`) without `customHeight` (`custom_height`) also sets
  `customHeight`, and clearing it clears `customHeight`. On Mac profiles a
  stated default row height without `customHeight` gives way on screen to the
  Normal font's row height, as in Excel
  ([default row height](docs/releases/upgrading-0.21.md#default-row-height)).

### Added

- Shape text-frame keys, readable, settable on insert and patchable or
  clearable in every binding: `textAnchor`, `textAlign`, the four insets
  (`textInsetLeftPt` ... `textInsetBottomPt`), `fontSizePt` and `fontColor`
  (Python `text_anchor` ... `font_color`), with the enums `ShapeTextAnchor`
  and `ShapeTextAlign` (C `fm_shape_text_anchor_t`, `fm_shape_text_align_t`).
- `Shape.getEffectiveStyle()` (Python `Shape.get_effective_style()`, C
  `fm_sheet_get_shape_effective_style`): the fill, line, font scheme, font
  colour and font size a shape is drawn with after its style references are
  resolved against the theme.
- `SheetFormatDefaults.effectiveVisibleRowHeightPt` (Python and C
  `effective_visible_row_height_pt`): the height a row with no height of its
  own takes when it is shown. It differs from `effectiveDefaultRowHeightPt`
  only on a sheet that hides rows by default.

### Changed

- Updating a shape with the `text`, `textBox` or `textVert` it already reads
  writes nothing, so the runs of a loaded shape survive a read-then-update,
  and a connector or group accepts such an update where it was refused.
- Replacing a shape's text keeps the formatting of the last paragraph mark,
  and a shape that gets its first text takes Excel's default text body.
- JavaScript: `ShapeInput.textVert: null` states no vertical text direction
  instead of throwing.

### Fixed

- Pasting or duplicating a text box, connector or gallery shape that still
  has the default name Excel gave it renumbers the name as Excel does.
- The default theme, used when a workbook without a theme gets one, carries
  the format scheme Excel writes.
- Mac profiles: row heights and column widths are measured for more sizes of
  Arial, Courier New and MS PGothic and for Microsoft JhengHei as the Normal
  font.

## Earlier releases

Releases up to 0.20.0 are in the [changelog archive](docs/releases/changelog-archive.md).

[Unreleased]: https://github.com/libraz/formulon/compare/v0.22.0...HEAD
[0.22.0]: https://github.com/libraz/formulon/compare/v0.21.0...v0.22.0
[0.21.0]: https://github.com/libraz/formulon/compare/v0.20.0...v0.21.0
