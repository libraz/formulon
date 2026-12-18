# Upgrading from 0.20 to 0.21

0.21 removes and renames nothing. Four C structs grew, so a C caller recompiles. The other breaking changes are in what an inserted shape looks like and is called, and in how a stated default row height behaves. A program that inserts no shapes and sets no default row height only recompiles its C code, if it has any.

Read [Overview](#overview), then the section for your binding. [Topics](#topics) explains each change with the conditions it applies under. The short list of what changed is in the [CHANGELOG](../../CHANGELOG.md).

## Overview

- `fm_sheet_format_defaults_t`, `fm_shape_info_t`, `fm_shape_spec_t` and `fm_shape_patch_t` grew. See [C ABI callers](#c-abi-callers).
- `ShapeProperties` and `SheetFormatDefaults` gained members. See [JavaScript and Python callers](#javascript-and-python-callers).
- An inserted shape carries the style and default text body Excel writes, so it is drawn with a themed fill and line unless told otherwise. See [Inserted shapes](#inserted-shapes).
- An inserted text box, connector or gallery shape is named with the locale's word, `Rectangle 1` where it was `Shape 2`. See [Default shape names](#default-shape-names).
- Setting a default row height also sets `customHeight`, and on Mac profiles a stated default without `customHeight` gives way on screen to the Normal font's row height. See [Default row height](#default-row-height).

## Steps by binding

### Every binding

- **Shapes that must draw no fill or no line:** state it. Pass `fill: { none: true }` or `line: { none: true }` (`ChartFill(none=True)`, `ChartLine(none=True)` in Python; the `none` member of the fill and line records in C) when inserting. An omitted fill or line now draws the style's.
- **Finding a shape by name:** code that looked up `Shape <id>` uses the name or id returned by the insert instead, or passes its own `name` when inserting. A stated name is kept as given.
- **Reading what a shape draws:** a shape's own `fill` and `line` are absent when the paint comes from its style. Read `getEffectiveStyle()` (`get_effective_style()`, `fm_sheet_get_shape_effective_style`) for the resolved fill, line and font.
- **Stored geometry on Mac profiles:** a program that keeps row heights, cell rectangles or drawing positions read from a Mac-profile workbook reads them again; see [Default row height](#default-row-height) for the sheets affected.

### C ABI callers

Recompile against the 0.21 header. A binary compiled against 0.20 passes the old `struct_size`, and the calls that take these structs return `FM_STATUS_INVALID_ARGUMENT`.

| Struct | 0.20 (64-bit) | 0.21 (64-bit) | New members, all at the end |
|---|---|---|---|
| `fm_sheet_format_defaults_t` | 64 | 72 | `effective_visible_row_height_pt` |
| `fm_shape_info_t` | 328 | 472 | text anchor, alignment, four insets, font size, font colour |
| `fm_shape_spec_t` | 408 | 552 | the same keys, each with its `has_*` flag |
| `fm_shape_patch_t` | 352 | 504 | the same keys, each with its `*_op` |

- A zero-initialised `fm_shape_spec_t` or `fm_shape_patch_t` states none of the new keys, so existing code needs no edit for them. What an insert produces still changes; see [Inserted shapes](#inserted-shapes).
- `fm_sheet_update_format_defaults`: setting `default_row_height_pt` sets `custom_height`, and clearing it clears `custom_height`, unless the same patch states `custom_height`.
- New: `fm_sheet_get_shape_effective_style` with `fm_shape_effective_style_info_t`, and the enums `fm_shape_text_anchor_t` and `fm_shape_text_align_t`.

### JavaScript and Python callers

- TypeScript: `ShapeProperties` has eight more members (`textAnchor`, `textAlign`, `textInsetLeftPt`, `textInsetTopPt`, `textInsetRightPt`, `textInsetBottomPt`, `fontSizePt`, `fontColor`) and `SheetFormatDefaults` has `effectiveVisibleRowHeightPt`. An object literal typed as one of these, such as a test double, supplies them. Values returned by the library already carry them.
- Python: `ShapeProperties` has the same eight fields (`text_anchor` ... `font_color`) without defaults, so code that constructs one supplies them. `SheetFormatDefaults.effective_visible_row_height_pt` has a default.
- `updateFormatDefaults({ defaultRowHeightPt })` (`update_format_defaults(default_row_height_pt=...)`) also sets `customHeight`; pass `customHeight: false` in the same call to keep it clear.
- JavaScript: `ShapeInput.textVert: null` no longer throws; it states no direction, as omitting it does.

```js
const shape = sheet.addShape({
  presetGeometry: 'rect',
  anchor: { kind: AnchorKind.TwoCell, fromRow: 1, fromCol: 1, toRow: 5, toCol: 4 },
  fill: { none: true },
  line: { none: true },
});
shape.getDrawingProperties().name; // 'Rectangle 1' on the default profile
```

```python
shape = sheet.add_shape(
    ShapeInput(
        preset_geometry="rect",
        anchor=DrawingAnchorInput(kind=AnchorKind.TWO_CELL, from_row=1, from_col=1, to_row=5, to_col=4),
        fill=ChartFill(none=True),
        line=ChartLine(none=True),
    )
)
shape.get_drawing_properties().name  # 'Rectangle 1' on the default profile
```

### Command-line users

Nothing changes on the command line.

## Topics

### Inserted shapes

Before: an inserted shape held its geometry and whatever fill, line and text the caller stated. With nothing stated it drew nothing and had no text body.

After: an inserted shape is what Excel's Insert command produces.

- A closed preset carries the style that draws the theme's accent fill, a darker outline and light text.
- An open preset (arcs, brackets, braces and the inverse line) and a connector carry the style that draws an outline only.
- A text box carries a white fill and a grey outline of its own, and reads `textVert` as horizontal where it read none.
- Every shape except a connector carries Excel's default text body, whose paragraph mark takes its language from the workbook profile's locale.

A stated fill or line replaces that member only: a shape inserted with a fill and no line now has the style's line as well. Loaded shapes and shapes inserted by an earlier version are not changed.

Text updates follow the same model. A shape that gets its first text takes the default body, and replacing text keeps the formatting of the last paragraph mark. An update that states the `text`, `textBox` or `textVert` the shape already reads writes nothing, so reading a shape's properties and passing them back leaves a loaded shape's runs as they were; 0.20 rebuilt the text as one run per line. A connector or group accepts such an update and still refuses a value that differs from what it reads.

### Default shape names

Before: an inserted shape without a stated name was `Shape <id>`, with the drawing object's id.

After: the name is the word Excel uses for that shape in the workbook profile's locale, a space, and the object id less one. On the default profile the first shape inserted into a sheet is `Rectangle 1`, an ellipse is `Oval 1`, a text box is `TextBox 1` and a straight arrow is `Straight Arrow Connector 1`; on a Japanese profile the rectangle is `正方形/長方形 1`. The `win-*` and `mac-*` profiles of a locale use the same word.

Presets outside Excel's Shapes gallery, such as the action buttons and gears, keep `Shape <id>` with the id unchanged.

Pasting or duplicating a shape whose name is still a default one gives the copy the word with its own number, as Excel does. This also applies to shapes in workbooks saved by Excel, which 0.20 copied with the name unchanged. A name of the form `Shape <id>` is copied as it is.

### Default row height

Two changes meet here.

**Setting the default.** Excel stores a default row height the user sets together with the `customHeight` flag. `updateFormatDefaults` now does the same: stating `defaultRowHeightPt` without `customHeight` sets the flag, and clearing the height clears it. A `customHeight` stated in the same call wins. A sheet saved after such a call carries `customHeight="1"`.

**Reading it on Mac profiles.** Excel for Mac lays rows out on screen at the Normal font's row height when a sheet states a default row height without `customHeight`. 0.21 does the same on the `mac-*` profiles when the Normal font is one with a measured row height; other fonts and all `win-*` profiles keep the stated height. The figure is the value of `effectiveDefaultRowHeightPt` (`effective_default_row_height_pt`), of the row height getter (`getRowHeightPt`, `get_row_height_pt`, `fm_sheet_get_row_height_pt`) for rows without their own height, of cell rectangles, and of the offsets that place cell-anchored drawings. Print layout keeps the stated height, and saving writes the stated height unchanged.

A new workbook is not affected: its stated default is already the Normal font's row height. The sheets that change are loaded Mac-profile workbooks whose default row height differs from the Normal font's and carries no `customHeight`. To keep a stated height on screen, set it through `updateFormatDefaults`, which now sets the flag.

The same release measures more Normal fonts on Mac profiles (further sizes of Arial, Courier New and MS PGothic, and Microsoft JhengHei), so a workbook whose Normal font is one of them reports Excel's row heights and column widths where it reported Calibri 11's.

`effectiveVisibleRowHeightPt` is new and reports the height a row without its own height takes when it is shown. It equals `effectiveDefaultRowHeightPt` except on a sheet that hides rows by default, where the latter is 0.

## Reference tables

### Name migration

No exported name is renamed or removed in 0.21.

<!-- migration-table:begin generated by tools/api/gen_migration_table.py; do not edit -->
#### C ABI

| Before | After |
|---|---|
| `FM_STATUS_PRINT_INVALID_AREA` | removed |
<!-- migration-table:end -->
