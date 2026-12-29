# Upgrading from 0.21 to 0.22

0.22 brings the API into line with what Excel accepts and stores. Several C structs change layout or meaning, so a C caller recompiles and edits the code that fills conditional-format and style records. Every binding gains refusals for input Excel would refuse, and several records read back the way Excel stores them. Formula entry refuses the forms Excel refuses, and a relative reference in a defined name now follows the cell that uses it.

Read [Overview](#overview), then the section for your binding. [Topics](#topics) explains each change with the conditions it applies under. The short list of what changed is in the [CHANGELOG](../../CHANGELOG.md).

## Overview

- `fm_cf_rule_t`, `fm_cf_rule_patch_t`, `fm_cell_xf_t`, `fm_dxf_t` and `fm_date_group_item_t` change layout; `fm_chart_spec_t`, `fm_chart_info_t` and `fm_font_t` change members at the same size. See [C ABI callers](#c-abi-callers).
- Several C functions change a parameter type or gain a parameter. See [C ABI callers](#c-abi-callers) and [Function catalogue](#function-catalogue).
- Cell formats nest alignment and protection, theme colours are `Color` records, and required inputs are checked. See [JavaScript and Python callers](#javascript-and-python-callers) and [Required inputs](#required-inputs).
- `FM_STATUS_PRINT_INVALID_AREA` is gone; an unusable print area reads as none. See [Print-area status](#print-area-status).
- Formula entry refuses what Excel refuses, with two new parse errors. See [Formula entry](#formula-entry).
- A relative reference in a defined name follows the using cell, and a formula set into a text cell is stored as text. See [Relative references in names](#relative-references-in-names) and [Formulas in text cells](#formulas-in-text-cells).
- A page setup that states no paper reads Letter, and some saves and loads now fail. See [Default paper and orientation](#default-paper-and-orientation) and [Saves and loads that now fail](#saves-and-loads-that-now-fail).

## Steps by binding

### Every binding

- **Function catalogue:** pass a profile id to every catalogue call; see [Function catalogue](#function-catalogue).
- **Print areas:** replace a branch on the print-area status with a check for an empty result; see [Print-area status](#print-area-status).
- **Sheet indexes:** catch `SheetIndexOutOfRange` where an out-of-range sheet index used to give `InvalidArgument`; see [Sheet index status](#sheet-index-status).
- **Chart references:** compare series and title references with the leading `=`, give a title reference its sheet, and read the date system from the workbook; see [Chart records and references](#chart-records-and-references).
- **Number formats:** expect a refusal for a code Excel refuses and for a 207th custom code, and do not expect `getNumberFormat(addNumberFormat(x))` to return `x`; see [Number formats](#number-formats).
- **Defined names:** write `$` in a name that must read one fixed address; see [Relative references in names](#relative-references-in-names).
- **Stored geometry and print:** a program that keeps paper sizes read from 0.21 reads them again; see [Default paper and orientation](#default-paper-and-orientation).
- **Hosts that keep an undo log:** an entry beside a table can grow the table and fill a calculated column, so read and restore the table's range too; see [Table growth](#table-growth).

### C ABI callers

Recompile against the 0.22 header and edit the code listed below. The installed shared library's soname carries the major and minor version, so the loader refuses a program linked against the 0.21 library. A program that loads the library by an unversioned path or links Formulon statically checks `FM_CHECK_VERSION()` before its first call: `struct_size` refuses only a record smaller than the library's layout, `fm_chart_spec_t` and `fm_chart_info_t` keep their size, and `fm_cell_xf_t`, `fm_dxf_t`, `fm_date_group_item_t` and `fm_font_t` carry no `struct_size` at all.

| Struct | 0.21 (64-bit) | 0.22 (64-bit) | What changed |
|---|---|---|---|
| `fm_cf_rule_t` | 416 | 432 | five booleans are `fm_tristate_t`; `has_data_bar_min_length_pct`, `has_data_bar_max_length_pct` and `format` added; `has_data_bar_gradient` and `has_data_bar_axis_position` removed |
| `fm_cf_rule_patch_t` | 544 | 552 | the colour-scale, data-bar and icon-set payloads move into `color_scale`, `data_bar` and `icon_set` |
| `fm_cell_xf_t` | 136 | 144 | flat alignment and `locked` / `hidden` replaced by `has_alignment` + `alignment` and `has_protection` + `protection`; `apply_*` are `fm_tristate_t` |
| `fm_dxf_t` | 464 | 544 | `alignment_xml` and `protection_xml` replaced by `has_alignment` + `alignment` and `has_protection` + `protection` |
| `fm_date_group_item_t` | 12 | 24 | `year`, `day` and `grouping` widened |
| `fm_chart_spec_t` | 176 | 176 | `has_legend` moves before `legend` and gates it |
| `fm_chart_info_t` | 584 | 584 | `date1904` removed |
| `fm_font_t` | 128 | 128 | `charset` is `int32_t` |

`fm_alignment_t` (72 bytes) and `fm_cell_protection_t` (16 bytes) are new.

- **Conditional formats.** Write `FM_TRISTATE_TRUE` (2) and `FM_TRISTATE_FALSE` (1) into `above_average`, `data_bar_show_value`, `data_bar_gradient`, `icon_set_show_value` and `icon_set_percent`; a zero record now takes Excel's default, and an old `1` now means false. Reads return 1 or 2, so `if (rule.data_bar_show_value)` is always true. Set `has_data_bar_min_length_pct` / `has_data_bar_max_length_pct` to 1 or the length is ignored. See [Conditional-format records](#conditional-format-records).
- **Styles.** Move alignment members to `alignment.*` with `has_alignment = 1`, and `locked` / `hidden` to `protection.*` with `has_protection = 1`. Write `apply_*` as tristates and compare reads with `== FM_TRISTATE_TRUE`. See [Style records](#style-records).
- **Flags.** Pass 0 or 1 to every 0/1 flag; `fm_data_validation_patch_t` flags are 0/1 now, while `fm_data_validation_t` keeps tristates. See [Flags and integer fields](#flags-and-integer-fields).
- **Retyped functions.** `fm_sheet_set_row_outline` and `fm_sheet_set_column_outline` take an `int32_t` level. `fm_sheet_set_error`, `fm_workbook_set_pivot_cache_record_error`, `fm_workbook_add_pivot_cache_field_shared_item_error` and `fm_get_error_display_name` take an `int32_t` error code; `fm_error_code_t` is an enum. See [Error code enum](#error-code-enum).
- **Changed signatures.** `fm_get_function_metadata`, `fm_get_function_count` and `fm_get_function_name_at` take a `profile_id`. See [Function catalogue](#function-catalogue).
- **Charts.** Set `fm_chart_spec_t.has_legend` to 1 for `legend` to count. Read `fm_workbook_get_date1904` instead of `fm_chart_info_t.date1904`.
- **Date groups.** Rebuild any code that walks an array of `fm_date_group_item_t` by a hand-written stride. See [AutoFilter](#autofilter).
- **NULL members.** A required string or array member left `NULL` returns `FM_STATUS_BINDING_NULL_POINTER` (7001) on every entry point.
- New: `fm_sheet_set_cell_block` with `fm_cell_entry_t` and `fm_cell_date_format_t`, `fm_workbook_begin_edit_batch` / `fm_workbook_end_edit_batch`, and the parse errors `FM_PARSE_ERROR_CODE_ENTRY_MACRO_CALL` and `FM_PARSE_ERROR_CODE_ENTRY_LAMBDA_IN_RULE`.

```c
fm_cell_xf_t xf = {0};
xf.has_alignment = 1;
xf.alignment.has_wrap_text = 1;
xf.alignment.wrap_text = 1;
xf.apply_alignment = FM_TRISTATE_TRUE; /* 1 would mean false */
```

### JavaScript and Python callers

- `CellXf`, `CellXfInput`, `Dxf` and `DxfInput` hold `alignment` and `protection` as nested records (`AlignmentInput`, `CellProtectionInput`; Python `Alignment`, `CellProtection`), `null` / `None` for none. Python `CellXf` and `CellXfInput` also change their positional field order; pass fields by keyword.
- `Font.name` is `string | null` (`Optional[str]`).
- `getThemeColors()` returns `colors` as `Color` records, not ARGB numbers; a read passes back to `setThemeColors` unchanged. `resolveColor` needs `kind`. See [Colours](#colours).
- `getFunctionMetadata` and `listFunctionNames` (`get_function_metadata`, `list_function_names`) take a profile id.
- `CfDataBar.gradient` and `axisPosition` are never `null` on a read; the conditional-format input flags default to `null` / `None`, so `CfDataBarInput().show_value` reads `None`. Python `ConditionalFormat.percent`, `bottom`, `above_average` and `equal_average` are `Optional[bool]`.
- TypeScript: `ShapeInput.fill` and `line` are `ChartFillInput` and `ChartLineInput`.
- Python: `update_cf_rule` takes `CfDataBarPatch`, `CfIconSetPatch` and `CfColorScalePatch` mappings or the read record for `data_bar`, `icon_set` and `color_scale`; an input dataclass there is a `TypeError`.
- Python: `format_reference(parsed, sheet_name=None)` writes no qualifier; omit `sheet_name` to keep the parsed one. See [Python argument types](#python-argument-types).
- Native addon only: a `Value` whose `errorCode` or `pictureId` is not an integer in range is a `RangeError` (was `TypeError`), and `setThemeColors` refuses a colour that is not RGB.

```js
const xf = wb.ooxml.addCellStyleXf({
  fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0,
  alignment: { horizontal: HorizontalAlign.Center, wrapText: true },
  protection: { locked: false },
});
formulon.getFunctionMetadata('XLOOKUP', 'win-365-en_US');
```

```python
xf = wb.ooxml.add_cell_style_xf(
    CellXfInput(
        font_index=0, fill_index=0, border_index=0, num_fmt_id=0,
        alignment=Alignment(horizontal=HorizontalAlign.CENTER, wrap_text=True),
        protection=CellProtection(locked=False),
    )
)
formulon.get_function_metadata("XLOOKUP", "win-365-en_US")
sheet.update_cf_rule(0, data_bar=CfDataBarPatch(show_value=False))
```

### Command-line users

Options, subcommands and exit codes are unchanged. `eval --repeat`, `recalc --threads` and `dump --range` messages now name the value they refuse.

## Topics

### Conditional-format records

Before: `fm_cf_rule_t` booleans were 0/1, a zero data-bar length meant Excel's default, and `fm_cf_rule_patch_t` held every payload member at the top level.

After:

- `above_average`, `data_bar_show_value`, `data_bar_gradient`, `icon_set_show_value` and `icon_set_percent` are `fm_tristate_t`. `FM_TRISTATE_DEFAULT` (0) takes Excel's default, `FM_TRISTATE_FALSE` is 1 and `FM_TRISTATE_TRUE` is 2.
- A data-bar length counts only with `has_data_bar_min_length_pct` or `has_data_bar_max_length_pct` set to 1. Above 100 is refused with `FM_STATUS_INVALID_ARGUMENT` on every binding.
- `has_data_bar_gradient` and `has_data_bar_axis_position` are gone: write `data_bar_gradient` directly, and read `data_bar_axis_position` directly (0 is automatic).
- `fm_cf_rule_t.format` adds a differential format with the rule; JavaScript `addCfRule` takes `format` as a `DxfInput`, and Python `add_cf_rule` takes it on the rule record.
- `fm_cf_rule_patch_t` members move into `color_scale` (`fm_cf_color_scale_patch_t`), `data_bar` (`fm_cf_data_bar_patch_t`) and `icon_set` (`fm_cf_icon_set_patch_t`): `data_bar_show_value_op` becomes `data_bar.show_value_op`, and `icon_set` becomes `icon_set.name`. `FM_PATCH_OP_CLEAR` restores Excel's default.

### Style records

Before: `fm_cell_xf_t` held `horizontal`, `vertical`, `wrap_text`, `indent` and the other alignment members flat, with `locked` and `hidden`; `fm_dxf_t` held `alignment_xml` and `protection_xml` text; `apply_*` were 0/1.

After: both structs hold `has_alignment` + `alignment` (`fm_alignment_t`) and `has_protection` + `protection` (`fm_cell_protection_t`). The `apply_*` fields of `fm_cell_xf_t` are `fm_tristate_t`, and reads are `FM_TRISTATE_FALSE` or `FM_TRISTATE_TRUE`. On `fm_workbook_add_cell_style_xf` and `fm_workbook_set_cell_style_xf` a zero `apply_*` includes the group in the named style; pass `FM_TRISTATE_FALSE` to keep it out. In JavaScript and Python, an `apply*` left out of `addCellStyleXf` / `add_cell_style_xf` likewise includes the group.

### Flags and integer fields

- Every 0/1 flag refuses any other value with `FM_STATUS_INVALID_ARGUMENT`, where 0.21 read a non-zero value as 1.
- The flags of `fm_data_validation_patch_t` are 0/1, not tristates; `fm_data_validation_t` keeps tristates.
- Bounded settings in `fm_alignment_patch_t`, `fm_pivot_options_t`, `fm_pivot_cache_options_t`, `fm_iterative_settings_info_t`, `fm_sheet_view_info_t`, `fm_page_setup_t` and `fm_cell_style_t`, and their patches, are `int32_t`; a negative value is refused. Offsets and sizes are unchanged.
- `fm_font_t.charset` is `int32_t`; a value outside 0..255 is refused, and 0 reads as absent.
- The outline level of `fm_sheet_set_row_outline` and `fm_sheet_set_column_outline` is `int32_t`.

### Error code enum

`fm_error_code_t` was `typedef int32_t`; it is now an enum with `FM_ERROR_CODE_NULL` and the other `FM_ERROR_CODE_*` members. C code compiles unchanged. C++ code that assigns an `int32_t`, such as a value's error-code member, to an `fm_error_code_t` casts. `fm_sheet_set_error`, `fm_workbook_set_pivot_cache_record_error`, `fm_workbook_add_pivot_cache_field_shared_item_error` and `fm_get_error_display_name` take an `int32_t`.

### Function catalogue

Before: `fm_get_function_metadata(name, out_present, out)`, `fm_get_function_count(out_count)` and `fm_get_function_name_at(index, out_name)` answered for one fixed catalogue.

After: each takes a `profile_id` after `name` (or first), and answers for that profile. `mac-*` profiles leave out the functions Mac Excel lacks. JavaScript `getFunctionMetadata(name, profileId)` and `listFunctionNames(profileId)`, and Python `get_function_metadata(name, profile_id)` and `list_function_names(profile_id)`, follow.

### Print-area status

Before: `fm_sheet_paginate`, `fm_sheet_get_print_area` and `fm_sheet_get_print_titles` returned `FM_STATUS_PRINT_INVALID_AREA` (9002) for a print area or title that resolved to no range.

After: they succeed with no area or titles: `*out_count` is 0, and the titles report no rows and no columns. The status is removed from C (`FM_STATUS_PRINT_INVALID_AREA`), JavaScript (`StatusCode.PrintInvalidArea`) and Python (`StatusCode.PRINT_INVALID_AREA`).

### Chart records and references

- Series and `Ref` title references read back with a leading `=`.
- An entered reference is stored sheet-qualified and `$`-absolute, so it reads back in that form; a title reference that names no sheet is refused.
- `fm_chart_info_t.date1904` and `ChartProperties.date1904` are removed. Read `fm_workbook_get_date1904`, `getDate1904` or `get_date1904`.
- `fm_chart_spec_t.has_legend` sits before `legend` and must be 1 for `legend` to be read. A zero spec inserts a legend at the bottom, where 0.21 put it on the right.
- Chart patches refuse `vary_colors` on stock and surface plots, `smooth` on radar, labels and points on surface, and `vary_colors` over more points than a sheet has rows.
- An empty or no-change `marker` or `labels` patch writes nothing; `labels: {}` no longer turns labels on. State a member, such as `showValue`, to turn labels on.
- A drawing-anchor update whose end cell is before its start cell is refused.

### Sheet index status

An out-of-range sheet index now fails with `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` (10), JavaScript `StatusCode.SheetIndexOutOfRange`, Python `IndexOutOfRangeError`, on every entry point. Some drawing, slicer and other paths returned `FM_STATUS_INVALID_ARGUMENT`.

### Number formats

- `fm_workbook_add_number_format` / `addNumberFormat` / `add_number_format`, the cell-format patch, the dxf setters, the pivot field setters and batch codes refuse a new code Excel refuses at entry with `FM_STATUS_INVALID_ARGUMENT`. A code the workbook already holds, one read from a file included, still resolves.
- A workbook takes at most 206 custom codes; one more is `FM_STATUS_PRECONDITION_FAILED`. A loaded workbook holding more keeps them all.
- Setters read the code as typed under the profile's locale: full-width entry characters narrow, and a bare `$` is the locale currency.
- `fm_workbook_get_number_format` / `getNumberFormat` / `get_number_format` and every read that reports a code return it as Excel reads it: an escape before a character that needs none is dropped (`0\T` reads `0T`). The saved code keeps every escape.

### Conditional-format rules

- A threshold value that is not a decimal literal is a formula, and reads back with a leading `=`.
- `AUTO_MIN` and `AUTO_MAX` on an icon-set threshold or floor are refused by the setters, and an `.xlsx` save of a loaded workbook holding one fails.
- A rule missing a part its type requires, a LAMBDA in a rule formula or threshold, and a non-finite `std_dev` are refused.
- An update drops patch keys equal to the rule's current value, so a read rule passes back unchanged.

### AutoFilter

- `fm_date_group_item_t` is 24 bytes; `year` and `grouping` are `int32_t` and `day` is `uint32_t`.
- A top 10 amount is truncated toward zero, as Excel stores it, and refused when NaN, infinite, below 1, or above 500 items. A value read from a file passes back unchanged.
- Date groups follow the rule Excel opens them by; empty text beside a date group, an inverted sort range and malformed UTF-8 are refused.

### Sheet-qualified references

`fm_sheet_add_sparkline_group` and `fm_sheet_update_sparkline_group`, and their bindings, refuse a source range or date axis that names no sheet. `fm_workbook_set_pivot_cache_worksheet_source` refuses a `ref` that names a sheet: the sheet goes in its own argument.

### Pivot tables

- Numeric grouping no longer adds a `<field>2` cache field; the grouped field holds the groups, as Excel saves it.
- Edits on a pivot whose cache holds invalid or unreadable records are refused until the cache is refreshed.
- `interval_days` of `fm_sheet_set_pivot_field_date_group` is 1..32767, and a date group holds at most 1,048,576 items.

### New limits and refusals

- A selection holds at most 16,384 ranges.
- A header or footer section holds at most 255 UTF-16 units.
- An empty font name, a non-finite tint and a non-finite gradient stop are refused.
- A control character (U+0000..U+001F) in an entered sheet or table name is refused; a loaded name keeps it.
- A defined name of a full-width backslash and one character is refused, as Excel refuses it.
- Setting a chart's category filter fails with `FM_STATUS_SECURITY_RESOURCE_LIMIT` when the stored category reference covers more cells than a range may expand to, as reading the chart's data already did.

### Required inputs

JavaScript and the native addon check required keys: an omitted or `null` required key is a `TypeError` "... is required". This covers `fontIndex`, `fillIndex`, `borderIndex` and `numFmtId` of `CellXfInput` (read as 0 before), the parts a conditional-format rule type needs, validation, AutoFilter, hyperlink and chart-source records, and a colour's `kind`. In the WebAssembly build `getCellPhonetic` reads `""` for a guide whose runs carry no kana, as the native addon and Python already did; `null` still means no guide. `setValues`, `listThreadedComments` and the range getters refuse an origin or range outside the grid.

### Colours

`ThemeColors.colors` (`getThemeColors`) holds `Color` records where it held ARGB numbers; `ThemeColorsInput.colors` takes `ColorInput` values. `resolveColor` and every colour input need `kind`. Python `set_theme_colors` with the wrong number of colours raises `TypeError` (was `ValueError`).

### Python argument types

- A `float` in an integer field is a `TypeError`, even when integral.
- A `set`, `dict`, generator or `str` where a sequence is expected is a `TypeError`; pass a list or tuple.
- A buffer argument accepts any bytes-like object and refuses anything else with `TypeError`.
- Record constructors that defaulted a required field now require it.
- `format_reference(parsed, sheet_name=None)` writes no qualifier. In 0.21 `sheet_name` could not be given with a `ParsedReference`, and its default `None` kept the parsed sheet. Now a string replaces the parsed sheet, `None` writes none, and the default, `UNCHANGED`, keeps it.

### Default paper and orientation

Before: every sheet read paper size 9 (A4) when nothing stated one, and every sheet read portrait.

After:

- A page setup that states no `paperSize` reads 1 (Letter).
- A worksheet with no page setup reads the profile locale's paper: Letter for en-US and A4 for ja-JP, as Excel reads them, and A4 in the other locales.
- A chartsheet with no page setup reads its locale's paper and landscape.

JavaScript `paperSizeStated` and Python `paper_size_stated` (C `has_paper_size`) tell a stated paper from a default one.

### Saves and loads that now fail

- An `.xlsb` save refuses a style index or dxf text that does not fit its field, a comment run it cannot write, and an empty sparkline group.
- An `.xlsx` save refuses a loaded icon-set threshold of `AUTO_MIN` or `AUTO_MAX`.
- A load fails on a font `family` or `charset` outside the 32-bit integer range, and on an `.xlsb` note outside the grid.

### Listing order

After a load, conditional-format rules and their flat indexes follow Excel's block order: by position of each block's first area, then priority. Defined names list in record order after an `.xlsb` load. A program that addressed a rule by its 0.21 index lists the rules again.

### Formula entry

Formula entry (cells, array formulas, table columns, defined names, rule formulas) refuses what Excel refuses. A refusal is a parse error in C and JavaScript, `FormulaSyntaxError` in Python, and `InvalidArgumentError` for a defined name.

| What is refused | Example | 0.21 result |
|---|---|---|
| Excel 4.0 macro functions (`EntryMacroCall`, 38) | `=GOTO(A1)`, `=FOPEN("x")`, `=SAVE()` | `#NAME?` |
| Names that open like an R1C1 reference | `=R1C1x`, `=C1A`, `=R2D2`, `=C2H5OH+1` | `#NAME?` |
| Calling the result of a built-in that cannot return a reference | `=SUM(1)(1)`, `=IFERROR(A1,0)(1)` | `#VALUE!` |
| A built-in's bare name at a range endpoint | `=A1:SUM`, `=INDEX:A1` | `#NAME?` |
| A trim operator next to a call or a parenthesised range | `=OFFSET(A1,1,1):.C3`, `=SUM((A1:A2):.B3)` | a value |
| A sheet name with `?` or `*` that names no sheet | `='S*'!A1` | `#REF!` |
| A column the table lacks: the one form Excel does not refuse, it leaves the cell blank ([still different](v0.22.0.md#still-different-from-excel)) | `=T[zzz]` | `#REF!` |
| LET binding one name twice, folding case and width | `=LET(a,1,A,2,a)` | 2 |
| LAMBDA parameters equal beyond ASCII case | `=LAMBDA(ä,Ä,1)(1,2)` | 1 |
| A sign on a logical or error in an array constant | `=SUM({-TRUE})`, `=SUM({+#N/A})` | 0, `#N/A` |
| A defined name of a full-width backslash and one character | `＼a` | accepted |
| LAMBDA in a conditional-format or validation formula or threshold (`EntryLambdaInRule`, 39) | | |

The same forms typed in R1C1 are refused too. A formula naming an absent table column returns `FM_STATUS_PARSER_INVALID_STRUCT_REF` and writes nothing. The parse errors are `ParseErrorCode.EntryMacroCall` and `EntryLambdaInRule` (Python `ENTRY_MACRO_CALL`, `ENTRY_LAMBDA_IN_RULE`). A loaded formula holding one of these forms is kept.

### Relative references in names

Before: a relative reference in a defined name read one fixed address wherever the name was used.

After: it is written as seen from A1 and read shifted by the cell that uses the name, as Excel reads it: a name `=Sheet1!A1` read from C3 is `Sheet1!C3`. `INDIRECT` of the name's text reads it as seen from A1. A name in a data-validation bound or formula is read from the cell being validated. Write `$` (`=Sheet1!$A$1`) to keep one address.

### Formulas in text cells

Before: setting a formula into a cell formatted as text (`@`) stored a formula.

After: the text is stored as typed, `=` included, as Excel stores what is entered into a text cell. Give the cell another format before entering the formula.

### Formats taken at entry

A formula entered into a cell showing General gives the cell the format Excel gives it: `=TODAY()` and `DATE` a short date (`m/d/yy` on the default profile), `=NOW()` a date and time, `=TIME(...)` a time, and a same-sheet reference passes its cell's format through `+`, `-`, `SUM`, `ROUND`, `AVERAGE`, `MAX`, `MIN` and `INT`. Array-formula entry is unchanged.

### Table growth

A value or formula entered in the row below a table or the column right of it grows the table, as Excel's AutoExpand does. A formula entered into a table column whose other data cells are blank, or all hold the current calculated formula, fills the column. A `<sheetProtection>` without `sheet="1"` does not protect the sheet, so such growth goes through.

### Mac-only names

On `mac-*` profiles `JIS` and `ENCODEURL` are unknown names and evaluate to `#NAME?`, as on Mac Excel. `win-*` profiles, the default `win-365-en_US` included, still answer them.

### Built-in calls over LET names

A call spelled as a built-in function calls the built-in even where LET or LAMBDA binds the same name: `=LET(T,LAMBDA(x,9),T(5))` calls `T`, which gives empty text, where 0.21 called the bound lambda and gave 9.

### Volatile readers

A plain recalculation reaches the readers of a volatile cell through the references they read in their last evaluation. A formula whose last evaluation did not read the volatile cell waits for the next full recalculation or an edit to its own inputs. A full recalculation still evaluates every formula.

## Reference tables

### Name migration

These C functions change type or signature in 0.22: `fm_get_error_display_name`, `fm_sheet_set_column_outline`, `fm_sheet_set_error`, `fm_sheet_set_row_outline`, `fm_workbook_add_pivot_cache_field_shared_item_error`, `fm_workbook_set_pivot_cache_record_error` (retyped), and `fm_get_function_count`, `fm_get_function_metadata`, `fm_get_function_name_at` (new parameter).

<!-- migration-table:begin generated by tools/api/gen_migration_table.py; do not edit -->
<!-- migration-table:end -->
