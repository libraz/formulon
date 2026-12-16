# Changelog

All notable changes to Formulon are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Fixed

- **Subnormal numbers.** `fm_sheet_set_number` and `fm_sheet_set_value`, and
  the setters over them (`setNumber`, `setValue`, `setValues`; `set_number`,
  `set_value`, `set_values`), store a subnormal number as 0, as Excel does.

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

## Earlier releases

Releases up to 0.19.0 are in the [changelog archive](docs/releases/changelog-archive.md).

[Unreleased]: https://github.com/libraz/formulon/compare/v0.21.0...HEAD
[0.21.0]: https://github.com/libraz/formulon/compare/v0.20.0...v0.21.0
[0.20.0]: https://github.com/libraz/formulon/compare/v0.19.0...v0.20.0
