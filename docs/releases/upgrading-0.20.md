# Upgrading from 0.19 to 0.20

0.20 removes and renames nothing, and a C caller does not need to recompile. The breaking changes are in behaviour: how a workbook that holds a circular reference calculates, and the default row height of a sheet that declares none. A program whose workbooks never hold a circular reference meets only the row height change.

Read [Overview](#overview), then the section for your binding. [Topics](#topics) explains each change with the conditions it applies under. The short list of what changed is in the [CHANGELOG](../../CHANGELOG.md).

## Overview

- With iterative calculation off, the cells of a circular reference and the formulas that read them keep their previous values, or 0, where they read `#REF!`. See [Circular references with iterative calculation off](#circular-references-with-iterative-calculation-off).
- In a workbook that holds a circular reference, an edit calculates before it returns while the calculation mode is automatic. The call can fail with a calculation error after the edit was applied, and a C call made from inside a recalculation or a host function callback is refused. See [Edits that calculate](#edits-that-calculate).
- An explicit recalculation advances every iterating circular reference by one solve even when nothing is dirty, and in automatic mode first calculates pending edits. See [Explicit recalculation](#explicit-recalculation).
- A sheet that declares no default row height reports the profile's Normal-font row height on screen instead of 102/7 pt. See [Default row height](#default-row-height).

## Steps by binding

### Every binding

- **Detecting a circular reference:** code that tested a cell for `#REF!` to find a cycle reads the cycle list instead: `fm_sheet_get_circular_reference_count` and `fm_sheet_get_circular_reference_at` in C, `listCircularReferences()` on a `Sheet` in JavaScript, `list_circular_references()` in Python. A workbook loaded from a file lists its cycles before any recalculation.
- **Several edits in a row:** in a workbook that holds a circular reference, each edit in automatic mode is one calculation. To apply a group of edits as one calculation, save the calculation mode, set manual mode, apply the edits and restore the mode; restoring it calculates once. Bulk value writes (`setValues`, `set_values`) already do this per call. Building a pivot cache one record at a time is the case where this matters most.
- **Errors from an edit:** in that same workbook, an edit can fail with the status of the calculation that follows it. The context of such an error includes `edit=applied`: the change is in the workbook, and only the calculation failed. Treat it as a failed calculation, not as a refused edit.
- **Explicit recalculation with iterative calculation on:** each call advances the circular references by one solve. A program that called `recalc` as a no-op refresh now moves the iteration forward every time. Call it once per pass you want, or read values without it in automatic mode.
- **Row heights:** a layout that assumed 102/7 pt (about 14.57 pt) for a sheet with no declared default row height reads the height from the API instead. When a sheet must paginate the same after a save and reload, declare its default row height.

### C ABI callers

- An entry documented as `Counted edit` (see "Counted edits" under Status rules in `formulon_c.h`) returns the calculation's status when the change was applied and the calculation failed: an `FM_STATUS_EVAL_*` or `FM_STATUS_GRAPH_*` code, or `FM_STATUS_OUT_OF_MEMORY`. `fm_get_last_error_context` then includes `edit=applied`. Before 0.20 these entries returned only the statuses of their own checks.
- A counted edit called from inside a recalculation (an iterative progress callback) or a host function callback returns `FM_STATUS_GRAPH_RECALC_REENTRANT` (4005) in every calculation mode, after its argument checks, and applies nothing. In 0.19 such a call from a progress callback was applied. Move the edit out of the callback.
- A counted edit can run the iterative progress callback and host function callbacks on the calling thread before it returns.
- `fm_workbook_set_calc_mode` is a counted edit: in a workbook that holds a circular reference, selecting `FM_CALC_MODE_AUTO` or `FM_CALC_MODE_AUTO_NO_TABLE` calculates and can return a calculation status. Selecting `FM_CALC_MODE_MANUAL` does not calculate. The setters for iterative settings, profile, pinned time, date system, compatibility version and full precision calculate the same way while the mode is automatic.
- `fm_workbook_add_host_function` takes ownership of `user_data` whenever the registration is applied, including when the calculation after it fails.
- `fm_workbook_recalc_parallel` and `fm_workbook_recalc_full_parallel` report in `out_stats` the work of both calculations when pending edits are calculated first. With iterative calculation off, a recalculation that holds a circular reference runs on the calling thread whatever the `thread_count`.

```c
int32_t mode = 0;
fm_workbook_get_calc_mode(wb, &mode);
fm_workbook_set_calc_mode(wb, FM_CALC_MODE_MANUAL);
/* edits */
fm_status_t rc = fm_workbook_set_calc_mode(wb, mode); /* calculates once */
```

### JavaScript and Python callers

- An edit that fails in the calculation after it throws `FormulonError` with the calculation's code (`RecalcError` or another subclass in Python), and the error's `context` includes `edit=applied`. The binding has already updated its own state for the applied change: sheet, table, pivot and pivot cache handles, the sheet list and the date system stay in step with the workbook.
- JavaScript: a value thrown by the iterative progress callback during an edit's calculation is rethrown as is, after the same state update.
- A host function registered through `addHostFunction` or `add_host_function` stays registered when the calculation after the registration fails.
- Workbook methods called from a progress or host function callback were already refused with `StatusCode.GraphRecalcReentrant` (`StatusCode.GRAPH_RECALC_REENTRANT`); nothing changes there.

```js
const mode = wb.getCalcMode();
wb.setCalcMode(CalcMode.Manual);
try {
  // edits
} finally {
  wb.setCalcMode(mode); // calculates once
}
```

```python
mode = wb.get_calc_mode()
wb.set_calc_mode(CalcMode.MANUAL)
try:
    ...  # edits
finally:
    wb.set_calc_mode(mode)  # calculates once
```

### Command-line users

- `formulon recalc` on a file whose circular references iterate advances them once for the work pending when the file loads and once for the recalculation; `--iterative` adds one more step for the setting change.
- `formulon eval` exits with the calculation's status when switching the loaded workbook to automatic mode fails, instead of a generic failure.
- With iterative calculation off, `formulon recalc` saves the previous values of a circular reference where it saved `#REF!`.

## Topics

### Circular references with iterative calculation off

Before: every cell of a circular reference through two or more cells read `#REF!`, and the error propagated to every formula that read the cycle.

After: the cells of the cycle and the formulas that read them keep the values they had before the recalculation, or 0 when they had none. A spilled result, and the footprint of a spill that was refused, is held the same way. A formula inside the whole row or column it references is held too. Breaking the cycle releases the readers in the same recalculation. This matches Excel.

The cycle list (`fm_sheet_get_circular_reference_count`, `listCircularReferences()`, `list_circular_references()`) names the cells of the cycle, not the cells that only read it. A loaded workbook builds the list from the always-calculate marks in the file, so it is filled before the first recalculation. Saving writes that mark on the cells of every circular reference and on the cells that read them, in both formats.

### Edits that calculate

The rule applies when both hold:

- the workbook holds a circular reference, and
- the calculation mode the edit leaves is automatic (`Auto` or `AutoNoTable`).

Then each edit that changes the workbook calculates before it returns. The edits covered are cell and range writes, formulas and array formulas, row, column and cell inserts and deletes, merges and hyperlinks, sheet adds, copies, moves, renames and removals, defined names, tables and their filters, pivot caches and PivotTables, print areas and titles, outline and hidden rows, theme fonts, format defaults, data tables, slicers, drawing removal, host function registration, and the workbook settings named under [C ABI callers](#c-abi-callers). Excel calculates after each of these edits in automatic mode, and with a circular reference the number of calculations decides the values.

Pending edits can be calculated before the change, including when the change itself is then refused. In manual mode nothing calculates; the edits wait for an explicit recalculation. A workbook without a circular reference keeps its results, return values and number of calculations, apart from the C callback refusal above.

### Explicit recalculation

Before: `recalc` computed dirty cells only, so a recalculation of a clean workbook left an iterating circular reference where it was.

After: every explicit recalculation (`fm_workbook_recalc`, `recalc()`, `recalcFull()`, `recalc_full()` and the parallel forms, and the command line) gives each iterating circular reference one solve with the configured iteration limit and tolerance, even when nothing is dirty. In automatic mode, a workbook that holds a circular reference first calculates its pending edits as a separate calculation; if that fails, `recalc_full` returns before marking every formula dirty. Value reads, saves, viewport recalculation and data-table computation advance a cycle only when one of its cells is dirty.

Right after loading a file whose circular references iterate, or after a calculation that failed, one explicit recalculation therefore advances the cycles twice: once for the pending work and once for the recalculation.

### Default row height

Before: a sheet with no declared default row height laid rows out at 102/7 pt (about 14.57 pt) on screen and in print.

After, on screen: such a sheet uses the Normal font's row height on the profile's host, 15 pt for Calibri 11 on the Windows profiles. This is the value of `effective_default_row_height_pt` (`effectiveDefaultRowHeightPt`), the row height getter (`fm_sheet_get_row_height_pt`, `getRowHeightPt`, `get_row_height_pt`) for rows without their own height, cell rectangles and drawing anchors. A declared default row height still wins.

In print, such a sheet still uses 102/7 pt. Files carry the screen figure: the `.xlsb` writer always writes it as the sheet's default row height, and the `.xlsx` writer writes it whenever it writes `sheetFormatPr` for another reason, such as a default column width. A sheet saved that way and loaded again declares the figure, so its print layout uses it too and page breaks can move. Declare the default row height before saving when pagination must stay the same across a save and reload.

## Reference tables

### Name migration

No exported name is renamed or removed in 0.20.

<!-- migration-table:begin generated by tools/api/gen_migration_table.py; do not edit -->
<!-- migration-table:end -->
