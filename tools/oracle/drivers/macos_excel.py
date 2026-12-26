#!/usr/bin/env python3
"""Mac Excel 365 oracle driver.

Drives Excel.app through xlwings to evaluate Formulon oracle cases under
controlled options (manual calc / iterative off / per-workbook date system). The driver is
intentionally small — the caller (`oracle_gen.py`) handles case loading,
divergence filtering, and golden JSON emission.

macOS only. `xlwings.App()` is a thin wrapper around AppleEvents, so Excel
must be installed and the Terminal / iTerm / IDE that hosts Python must
have Automation permission for "System Events" + "Microsoft Excel".

## Options we pin

- `calculation = 'manual'` — we call `app.calculate()` after every batch
  ourselves, so formulas never race partial input.
- `screen_updating = False` — large batches are 10-20x faster without it.
- alerts off (`excel_alerts.alerts_off`) — suppresses dialogs that would
  otherwise block the AppleEvent thread; `close` turns them back on.
- `date_1904` is set and read back per workbook through the Mac
  AppleScript reference immediately after `books.add()`.
- `iteration = False` on the app. Iterative cases flip this locally and
  restore it.

## Batch layout

Each suite is written to one workbook with one worksheet per case. Setup
cells are written at their absolute A1 address (as given in the YAML), and
the formula under test is written to Z1 on that case's worksheet — or to
the case's `formula_cell` address when it declares one, which is how a
case probes placement-dependent behaviour such as whether a whole-column
spill still fits below the formula row.

After writing, a single `app.calculate()` resolves the whole sheet; results
are then read in a second pass and packaged into `CaseResult` records.
"""

from __future__ import annotations

import platform
import re
from contextlib import ExitStack
from typing import Any, Dict, List, Optional

from . import case_sheet, cell_result
from ._locale import detect_locale_from_app, detect_mac_excel_locale
from .base import (
    DEFAULT_FORMULA_CELL,
    MAX_CAPTURE_CELLS,
    CaseResult,
    EnvironmentInfo,
    OracleDriver,
    case_formula_cell,
    probe_spill_shape,
)
from .excel_alerts import alerts_off

# tools/oracle/driver.py and tools/dev scripts load this module as the top-level `drivers.macos_excel`, with
# tools/oracle on sys.path, where a parent-relative import does not resolve.
try:
    from ..workbook_case_schema import feature_blocks
except ImportError:
    from workbook_case_schema import feature_blocks  # type: ignore

try:
    import xlwings as xw  # type: ignore
except ImportError as exc:  # pragma: no cover - exercised on minimal CI hosts
    xw = None  # type: ignore[assignment]
    _XLWINGS_IMPORT_ERROR: Optional[ImportError] = exc
else:
    _XLWINGS_IMPORT_ERROR = None


def _ensure_darwin() -> None:
    if platform.system() != "Darwin":
        raise RuntimeError(
            "oracle-gen is macOS-only (xlwings drives Excel.app). Current platform: " + platform.system()
        )


def _get_iteration(app) -> bool:
    """Read Mac Excel's application-level iterative-calculation setting."""

    return bool(app.api.iteration.get())


def _set_iteration(app, enabled: bool) -> None:
    """Set Mac Excel's application-level iterative-calculation setting."""

    app.api.iteration.set(enabled)


def _set_date1904(wb, enabled: bool) -> None:
    """Set and verify a workbook's Mac Excel 1904 date-system flag.

    On macOS, ``wb.api.date_1904`` is an AppleScript reference rather than a
    normal Python attribute.  Assigning to it directly can leave the
    workbook's date system unchanged without raising, so use the reference's
    explicit ``set`` / ``get`` operations and reject a mismatched readback.
    Exceptions from either AppleScript operation deliberately propagate.
    """

    expected = bool(enabled)
    date_1904 = wb.api.date_1904
    date_1904.set(expected)
    actual = date_1904.get()
    if actual != expected:
        raise RuntimeError(f"Excel rejected workbook date_1904={expected!r}: read back {actual!r}")


class _FormulaRetentionError(RuntimeError):
    """Raised when Excel does not retain an assigned formula as written."""


# The AppleEvent formula setter enters only the first 255 characters and closes any open parentheses itself, so the
# readback is neither the input nor a prefix of it (Excel 16.118.1: a 515-character =SUM(1,...) read back as 256
# characters ending ",)"). Counted in UTF-16 units, Excel's own string unit.
APPLEEVENT_FORMULA_MAX_UNITS = 255


class _FormulaTooLongError(_FormulaRetentionError):
    """Raised before the set for a formula longer than the AppleEvent setter enters."""


def _formula_readback(cell) -> Optional[str]:
    """Returns a non-empty formula readback from ``cell``, if available.

    ``formula2`` is the preferred Mac Excel property, but older xlwings /
    AppleScript combinations may expose only ``formula``.  A formula readback
    is intentionally not compared with the input: Excel is allowed to
    canonicalise formulas while retaining them.
    """

    for attr in ("formula2", "formula"):
        try:
            value = getattr(cell, attr)
        except Exception:
            continue
        try:
            value = value() if callable(value) else value
        except Exception:
            continue
        if isinstance(value, str) and value.strip():
            return value
    return None


def _assign_formula(cell, formula: Any, *, context: str) -> None:
    """Assigns a formula and rejects Excel's silent non-retention failure modes.

    Assignment exceptions deliberately propagate unchanged.  Two distinct Mac
    failure modes are caught by reading the formula back:

    * Excel accepts the AppleEvent but leaves the cell empty.
    * The setter enters only the first ``APPLEEVENT_FORMULA_MAX_UNITS``
      characters and closes the open parentheses itself.  That readback
      is not a prefix of the input, so a longer formula is refused before
      the set instead of being detected after it.
    * The AppleEvent setter keeps only a prefix of a long formula.  The cut
      lands wherever the byte budget runs out, so a chain such as
      ``=A1+A2+...+A150`` comes back as ``=A1+...+A66`` -- still a valid
      formula, still evaluating, and therefore indistinguishable from a real
      Excel answer to anything downstream.  Capturing that as a golden would
      pin an observation Excel never made.

    A readback that merely differs from the input is fine: Excel is allowed to
    canonicalise a formula it retains in full.  Only a readback that is a
    strict prefix of the input is treated as truncation, because
    canonicalisation rewrites tokens rather than dropping the tail.

    The assignment goes through ``formula2`` and not ``formula_local``.
    That is not a preference: the localised route is **inert on this
    bridge**.  Assigning to ``formula_local`` leaves the cell blank and
    raises nothing, for every formula including a trivial control -- a
    third silent-non-retention mode, and the one this function cannot
    catch because it never gets a chance to read anything back.  It
    matters because ``formula_local`` is the route that carries localised
    function names, so it is the natural place to look when a function
    appears to be missing.  A blank read from it is a fact about the
    bridge and not an observation about Excel; anything investigating an
    apparently-unavailable function has to use ``formula2`` plus an
    in-Excel probe such as ``ERROR.TYPE(f(...))``.  Verified on Excel
    16.112 while establishing that FILTERXML is genuinely absent on Mac.
    """

    units = len(formula.encode("utf-16-le")) // 2 if isinstance(formula, str) else 0
    if units > APPLEEVENT_FORMULA_MAX_UNITS:
        raise _FormulaTooLongError(
            f"Formula for {context} is longer than the AppleEvent setter enters: "
            f"{units} UTF-16 units, limit {APPLEEVENT_FORMULA_MAX_UNITS}. "
            f"formula={formula!r}. Assign a formula this long through a saved workbook instead."
        )
    cell.formula2 = formula
    if not (isinstance(formula, str) and formula and formula.startswith("=")):
        return
    readback = _formula_readback(cell)
    if readback is None:
        raise _FormulaRetentionError(
            f"Excel silently rejected formula for {context}: formula={formula!r}; formula2/formula readback was empty"
        )
    if len(readback) < len(formula) and formula.startswith(readback):
        raise _FormulaRetentionError(
            f"Excel retained only a prefix of the formula for {context}: "
            f"sent {len(formula)} characters, read back {len(readback)}. "
            f"formula={formula!r}; readback={readback!r}. "
            "Assign a formula this long through a saved workbook instead of the AppleEvent setter."
        )


def _cell_displayed_text(cell) -> Optional[str]:
    """Returns the rendered string of a cell via the AppleScript bridge.

    On Mac, `cell.api.string_value` is the property that yields the
    displayed string (including `'#DIV/0!'` for errors whose Python-side
    `.value` has been coerced to `None`). We try a small list of names
    because the bridge attribute spelling varies across Excel releases;
    `string_value` is the canonical one on 16.x.
    """

    try:
        api = cell.api
    except Exception:
        return None
    for attr in ("string_value", "text", "displayed_value", "formatted_text"):
        try:
            obj = getattr(api, attr)
        except Exception:
            continue
        try:
            val = obj() if callable(obj) else obj
        except Exception:
            continue
        if isinstance(val, str) and val:
            return val
    return None


# Shared helpers re-exported under the names this driver has always carried.
_split_sheet_qualified_addr = case_sheet.split_sheet_qualified_addr
_get_or_add_sheet = case_sheet.get_or_add_sheet
_apply_merges = case_sheet.apply_merges
_apply_names = case_sheet.apply_names
_sanitize_sheet_name = case_sheet.sanitize_sheet_name
_error_constant = case_sheet.error_constant
_resolve_print_sheet = case_sheet.resolve_print_sheet
_normalise_print_area = case_sheet.normalise_print_area
_PRINT_ORIENTATIONS = case_sheet.PRINT_ORIENTATIONS

# Workbook-case feature blocks this driver captures; every other schema block has a refusal, so the generator skips
# such a case instead of writing a golden without that block's expect.
_MAC_WORKBOOK_BLOCKS = frozenset({"print"})
_MAC_BLOCK_REFUSALS = {
    # No PivotCaches API comparable to Windows COM.
    "pivot": "macOS Excel cannot reliably drive PivotTable automation",
    "roundtrip": "the macOS driver does not capture round-trip workbook cases",
}
_repaginate = case_sheet.repaginate
_classify_python_scalar = cell_result.classify_python_scalar
_array_cell_from_scalar = cell_result.array_cell_from_scalar


def _error_display_from_cell(cell, evaluate=None) -> Optional[str]:
    return cell_result.error_display_from_cell(cell, _cell_displayed_text, evaluate)


def _classify_value(cell, evaluate) -> CaseResult:
    """Classifies one cell; ``evaluate`` resolves an empty read-back to ``""`` or blank."""

    return cell_result.classify_value(cell, evaluate, _cell_displayed_text)


# Functions the shared result probes pass to Application.Evaluate.
_EVALUATE_FUNCTIONS = ("ROWS", "COLUMNS", "TYPE", "ERROR.TYPE")
_LOCAL_FUNCTION_NAMES: Dict[int, Dict[str, str]] = {}


def _record_local_function_names(app) -> None:
    """Records the name Mac Excel's UI language gives each probe function.

    Mac ``evaluate`` parses in the UI language (``ZEILEN`` under de-DE), unlike
    ``formula2``, so the names are read back once per app from a scratch book.
    """

    wb = app.books.add()
    try:
        cell = wb.sheets[0].range("A1")
        cell.formula2 = "=" + "+".join(f"{fn}(B1)" for fn in _EVALUATE_FUNCTIONS)
        local = re.findall(r"([^=+(]+)\(B1\)", str(cell.api.formula_local.get()))
    finally:
        wb.close()
    if len(local) != len(_EVALUATE_FUNCTIONS):
        raise RuntimeError(f"could not read localized probe function names: {local!r}")
    _LOCAL_FUNCTION_NAMES[id(app)] = dict(zip(_EVALUATE_FUNCTIONS, local))


def _app_evaluate(app):
    """Mac Application.Evaluate adapter shared by the result probes."""

    names = _LOCAL_FUNCTION_NAMES.get(id(app), {})
    pattern = re.compile(r"\b(" + "|".join(re.escape(fn) for fn in _EVALUATE_FUNCTIONS) + r")\(")

    return lambda expression: app.api.evaluate(
        name=pattern.sub(lambda m: names.get(m.group(1), m.group(1)) + "(", expression)
    )


def _evaluate_spill_shape(app, anchor, *, max_cells: Optional[int] = MAX_CAPTURE_CELLS) -> tuple[int, int]:
    """Mac adapter for the shared Application.Evaluate shape probe."""

    return probe_spill_shape(_app_evaluate(app), anchor, max_cells=max_cells)


def _classify_shape_result(app, sht, anchor_addr: str, samples: List[str]) -> CaseResult:
    """Records a spill as its shape plus the case's declared sample cells."""

    return cell_result.classify_shape_result(
        app,
        sht,
        anchor_addr,
        samples,
        displayed_text=_cell_displayed_text,
        app_evaluate=_app_evaluate,
        spill_shape=_evaluate_spill_shape,
    )


def _classify_case_result(app, sht, case: Dict[str, Any]) -> CaseResult:
    """Reads one case's result in whichever capture mode it declares."""

    return cell_result.classify_case_result(
        app, sht, case, shape_result=_classify_shape_result, result_cell=_classify_result_cell
    )


def _classify_result_cell(app, sht, anchor_addr: str = DEFAULT_FORMULA_CELL) -> CaseResult:
    """Classifies the anchor scalar or the full dynamic spill if present."""

    return cell_result.classify_result_cell(
        app,
        sht,
        anchor_addr,
        displayed_text=_cell_displayed_text,
        app_evaluate=_app_evaluate,
        spill_shape=_evaluate_spill_shape,
    )


class ExcelOracle(OracleDriver):
    """Thin wrapper over a single hidden Excel.app instance.

    The instance is reused across suites so we pay AppleEvents startup
    latency only once. Call :meth:`close` (or use as a context manager) to
    tear down.
    """

    def __init__(self, visible: bool = False) -> None:
        _ensure_darwin()
        if xw is None:
            raise RuntimeError("xlwings is not installed; run `make oracle-setup` first") from _XLWINGS_IMPORT_ERROR
        self._app = xw.App(visible=visible, add_book=False)
        self._app.calculation = "manual"
        self._app.screen_updating = False
        self._alerts = ExitStack()
        self._alerts.enter_context(alerts_off(self._app))
        # The iterative-calc setting is an app-level flag on Mac Excel.
        # Restore to False at construction time; per-suite overrides flip
        # and restore as needed.
        try:
            _set_iteration(self._app, False)
        except Exception:
            pass
        _record_local_function_names(self._app)

    def __enter__(self) -> "ExcelOracle":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()

    def close(self) -> None:
        self._alerts.close()
        try:
            self._app.quit()
        except Exception:
            pass

    def probe_environment(self) -> EnvironmentInfo:
        """Returns a snapshot of Excel's version / locale for logging.

        Prefer xlwings's top-level properties (`app.version`) over the raw
        `.api` applescript proxies — on Mac the proxies return reference
        objects whose `__repr__` leaks the applescript call expression.
        """

        version = ""
        # `App.version` is a Mac-safe string property on recent xlwings.
        try:
            version = str(self._app.version) if self._app.version else ""
        except Exception:
            version = ""
        # `App.api.build` is a property call on Mac appscript; invoking it
        # as a no-arg callable coerces the reference to its value.
        if not version:
            try:
                api = self._app.api
                v = api.version() if callable(api.version) else api.version
                b = api.build() if callable(api.build) else api.build
                version = str(v).strip()
                if b and str(b) not in version:
                    version = f"{version} (Build {b})"
            except Exception:
                pass
        locale = detect_locale_from_app(self._app) or detect_mac_excel_locale() or ""
        return EnvironmentInfo(
            excel_version=version.strip(),
            excel_locale=locale,
            date1904=False,
            iterative=False,
        )

    def run_suite(
        self,
        suite_name: str,
        cases: List[Dict[str, Any]],
        *,
        date1904: bool = False,
        iterative: bool = False,
    ) -> List[CaseResult]:
        """Evaluates every case in `cases` in a fresh workbook and returns
        the observed results.

        Each `cases[i]` is expected to be a dict with keys `id`, `formula`,
        and `setup` (mapping A1 -> `{kind, value, ...}` record). The
        driver does not normalise; it trusts `case_schema._normalise_value`
        upstream.
        """

        # Cross-sheet setup ("Sheet2!A1") must be isolated per case --
        # see the windows_excel.py counterpart for the rationale.
        cross_sheet = any(case_sheet.needs_own_workbook(case) for case in cases)
        # Excel stops iterating only when every circular cell in the workbook has
        # converged, so iterative cases must not share a workbook.
        if cross_sheet or iterative:
            return self._run_suite_per_case_workbook(suite_name, cases, date1904=date1904, iterative=iterative)

        wb = self._app.books.add()
        try:
            # Pin per-workbook options before any formula touches volatile
            # state (NOW/TODAY, date arithmetic).
            _set_date1904(wb, date1904)
            prior_iter = None
            try:
                prior_iter = _get_iteration(self._app)
                _set_iteration(self._app, iterative)
            except Exception:
                prior_iter = None

            # One worksheet per case. Previously the whole suite shared a
            # single sheet and later cases' setup writes would overwrite
            # earlier cases' cells — e.g. case N writing A2="x" clobbered
            # case M's A2=true, silently changing A1:A3's content by the
            # time `calculate()` ran. Per-sheet isolation costs a few
            # extra AppleEvents per case but makes the batch correct.
            first_sheet = wb.sheets[0]
            case_sheets: List[object] = []
            write_errors: Dict[str, str] = {}
            for i, case in enumerate(cases):
                if i == 0:
                    sht = first_sheet
                else:
                    sht = wb.sheets.add(after=case_sheets[-1])
                # Sheet names are capped at 31 chars and forbid a handful
                # of punctuation. Prefix with the ordinal so duplicates
                # across cases (same case id in two suites) are safe, and
                # clip the id to the remaining budget.
                safe_id = _sanitize_sheet_name(case["id"])
                sht.name = f"c{i + 1:03d}_{safe_id}"[:31]
                case_sheets.append(sht)

                try:
                    _apply_merges(sht, case.get("merges") or [])
                    setup = case.get("setup") or {}
                    for addr, rec in setup.items():
                        _write_cell(
                            sht,
                            addr,
                            rec,
                            context=f"case {case['id']!r} setup {addr!r}",
                        )
                    result_cell = sht.range(case_formula_cell(case))
                    # Pin the result cell to General format. Otherwise Excel
                    # auto-formats DATE()/TIME() results as m/d/yyyy and
                    # xlwings hands us a Python datetime (or None for the
                    # 1900-02-29 ghost day) instead of the raw serial we
                    # want to capture.
                    try:
                        result_cell.number_format = "General"
                    except Exception:
                        pass
                    _assign_formula(
                        result_cell,
                        case["formula"],
                        context=f"case {case['id']!r} result",
                    )
                    # Entering a formula can make Excel auto-apply a currency or date
                    # format; reset so the read-back is the full-precision double.
                    try:
                        result_cell.number_format = "General"
                    except Exception:
                        pass
                except Exception as exc:
                    write_errors[case["id"]] = _format_mac_error(exc)

            # Single recalc across all sheets once every formula is written.
            self._app.calculate()

            out: List[CaseResult] = []
            for case, sht in zip(cases, case_sheets):
                if case["id"] in write_errors:
                    out.append(CaseResult(id=case["id"], kind="skipped", value=write_errors[case["id"]]))
                    continue
                try:
                    result = _classify_case_result(self._app, sht, case)
                    result.id = case["id"]
                    out.append(result)
                except Exception as exc:
                    out.append(CaseResult(id=case["id"], kind="skipped", value=_format_mac_error(exc)))
            return out
        finally:
            try:
                if prior_iter is not None:
                    _set_iteration(self._app, prior_iter)
            except Exception:
                pass
            try:
                wb.close()
            except Exception:
                pass

    def _run_suite_per_case_workbook(
        self,
        suite_name: str,
        cases: List[Dict[str, Any]],
        *,
        date1904: bool,
        iterative: bool,
    ) -> List[CaseResult]:
        """Per-case-workbook runner for cross-sheet-setup suites."""

        prior_iter = None
        try:
            prior_iter = _get_iteration(self._app)
            _set_iteration(self._app, iterative)
        except Exception:
            prior_iter = None
        out: List[CaseResult] = []
        try:
            for case in cases:
                wb = self._app.books.add()
                try:
                    if iterative:
                        # A workbook created while Excel has none open starts in automatic
                        # mode, which would sweep the cycle again on every entry.
                        self._app.calculation = "manual"
                    # Pin the workbook date system before writing any setup or
                    # formula. _set_date1904 intentionally propagates
                    # AppleScript failures instead of marking them skipped.
                    _set_date1904(wb, date1904)
                    try:
                        sht = wb.sheets[0]
                        # The default name follows the UI language (Tabelle1).
                        sht.name = "Sheet1"
                        setup = case.get("setup") or {}
                        _apply_merges(sht, case.get("merges") or [])
                        for addr, rec in setup.items():
                            sheet_name, bare_addr = _split_sheet_qualified_addr(addr)
                            target_sht = sht if sheet_name is None else _get_or_add_sheet(wb, sheet_name)
                            _write_cell(
                                target_sht,
                                bare_addr,
                                rec,
                                context=f"case {case['id']!r} setup {addr!r}",
                            )
                        _apply_names(wb, case.get("names") or {})
                        result_cell = sht.range(case_formula_cell(case))
                        try:
                            result_cell.number_format = "General"
                        except Exception:
                            pass
                        _assign_formula(
                            result_cell,
                            case["formula"],
                            context=f"case {case['id']!r} result",
                        )
                        # Entering a formula can make Excel auto-apply a currency or date
                        # format; reset so the read-back is the full-precision double.
                        try:
                            result_cell.number_format = "General"
                        except Exception:
                            pass
                    except Exception as exc:
                        out.append(
                            CaseResult(
                                id=case["id"],
                                kind="skipped",
                                value=_format_mac_error(exc),
                            )
                        )
                        continue

                    try:
                        self._app.calculate()
                        result = _classify_case_result(self._app, sht, case)
                        result.id = case["id"]
                        out.append(result)
                    except Exception as exc:
                        out.append(
                            CaseResult(
                                id=case["id"],
                                kind="skipped",
                                value=_format_mac_error(exc),
                            )
                        )
                finally:
                    try:
                        wb.close()
                    except Exception:
                        pass
            return out
        finally:
            try:
                if prior_iter is not None:
                    _set_iteration(self._app, prior_iter)
            except Exception:
                pass

    # -----------------------------------------------------------------------
    # Workbook oracle track (pivot tables) -- best-effort variant
    # -----------------------------------------------------------------------
    #
    # The workbook oracle's primary is Windows Excel: reliable PivotTable
    # automation needs the Windows COM object model. macOS Excel exposes
    # pivot objects through the xlwings ``.api`` AppleScript bridge, but
    # several pivot operations (RowAxisLayout, per-item visibility) are
    # either missing or unstable there. This implementation drives the
    # subset that works and raises a clear, *catchable* RuntimeError for
    # anything it cannot reproduce so the generator marks the case
    # skipped rather than emitting a wrong golden. Mac is a variant, not
    # a gate, so a partial implementation is acceptable here.

    def run_workbook_case(self, case: Dict[str, Any]) -> Dict[str, Any]:
        """Best-effort workbook-feature build via the macOS object model.

        Returns the golden ``expect`` block on success; raises a
        ``RuntimeError`` (catchable) when the feature cannot be driven on
        Mac so the case is marked skipped. Mac is a workbook-track
        variant, not a gate, so a partial implementation is acceptable.
        """

        blocks = feature_blocks(case)
        refused = [block for block in blocks if block not in _MAC_WORKBOOK_BLOCKS]
        if refused:
            reasons = "; ".join(_MAC_BLOCK_REFUSALS[block] for block in refused)
            raise RuntimeError(
                f"{reasons}; generate {'/'.join(refused)} goldens on the Windows primary target (case {case.get('id')!r})"
            )
        if "print" in blocks:
            return self._run_print_case(case, case["print"])
        # Every feature block is optional in the case schema; a no-feature case (a schema smoke) has an empty expect.
        return {}

    def _run_print_case(self, case: Dict[str, Any], print_spec: Dict[str, Any]) -> Dict[str, Any]:
        """Builds the case workbook and reads back Excel's pagination.

        Mac Excel recomputes its automatic page breaks when the sheet layout
        changes, not when only the page setup does: a zoom applied after the
        content leaves the breaks of the previous zoom in place. The page
        setup is therefore applied to the empty print sheet first, and the
        content, sizes, print area and manual breaks follow, so the breaks
        read back belong to the requested setup. Any operation the
        AppleScript bridge rejects raises a catchable ``RuntimeError`` so the
        case is marked skipped rather than emitting a wrong golden.
        """

        wb = self._app.books.add()
        try:
            _pin_normal_font(wb)
            for sheet_name in case.get("sheets") or {}:
                _get_or_add_sheet(wb, sheet_name)
            sht = _resolve_print_sheet(wb, print_spec)
            _apply_page_setup(sht, print_spec.get("page_setup"))
            self._build_workbook_sheets(wb, case)
            return {"print": _apply_and_read_print(wb, print_spec)}
        except RuntimeError:
            raise
        except Exception as exc:
            raise RuntimeError(
                f"print automation failed for case {case.get('id')!r}: {_format_mac_error(exc)}"
            ) from exc
        finally:
            try:
                wb.close()
            except Exception:
                pass

    def _build_workbook_sheets(self, wb, case: Dict[str, Any]) -> None:
        """Materialises the declarative ``sheets`` block plus the optional
        ``column_widths`` / ``row_heights`` layout maps into ``wb``.

        Sizes apply to the first sheet, as on the Windows driver, and are
        read back: a size Excel did not take would answer a different
        question than the case asks.
        """

        if case.get("hidden_columns") or case.get("hidden_rows"):
            raise RuntimeError(
                f"workbook case {case.get('id')!r} hides rows or columns, which the macOS driver does not apply"
            )
        sheets = case.get("sheets") or {}
        for sheet_name, cells in sheets.items():
            sht = _get_or_add_sheet(wb, sheet_name)
            for addr, rec in (cells or {}).items():
                _write_cell(
                    sht,
                    addr,
                    rec,
                    context=f"workbook case {case.get('id')!r} {sheet_name}!{addr!s}",
                )

        for col_key, width in (case.get("column_widths") or {}).items():
            _apply_axis_size(wb.sheets[0], "column", str(col_key), float(width))
        for row_key, height in (case.get("row_heights") or {}).items():
            _apply_axis_size(wb.sheets[0], "row", str(row_key), float(height))


# The Normal style font the character-unit column widths resolve against;
# the Windows driver pins the same font.
_NORMAL_FONT_NAME = "Calibri"
_NORMAL_FONT_SIZE = 11.0

# A whole-column print area would otherwise issue 16,384 AppleEvents for a
# diagnostic nobody asserts.
_GEOMETRY_TRACK_CAP = 64

_POINTS_PER_INCH = 72.0

# The largest page count Excel accepts on a fit axis. The AppleScript bridge
# cannot set the "automatic" axis the Windows driver writes as `False`, and an
# axis allowed this many pages never constrains the scale, which is what
# automatic means.
_FIT_AXIS_UNCONSTRAINED = 32767


def _keywords():
    """Returns appscript's keyword namespace (imported on demand)."""

    from appscript import k  # noqa: PLC0415 - macOS-only dependency

    return k


def _pin_normal_font(wb) -> None:
    """Pins the Normal style to Calibri 11 before any content is written.

    A column width is stated in characters, which resolve through the
    Normal font; a ja-JP Excel opens new books in its UI font. Excel resizes
    columns when the Normal font changes, so this runs before any width.
    """

    font = wb.sheets[0].api.cells["A1"].style_object.font_object
    font.name.set(_NORMAL_FONT_NAME)
    font.font_size.set(_NORMAL_FONT_SIZE)
    applied = str(font.name.get())
    if applied != _NORMAL_FONT_NAME:
        raise RuntimeError(
            f"Normal style font is {applied!r}, not {_NORMAL_FONT_NAME!r}; character-unit column "
            "widths would not be comparable with the engine's width model"
        )


def _apply_axis_size(sheet, axis: str, key: str, size: float) -> None:
    """Sets one column width / row height and asserts Excel took it.

    The key is a label or a span -- ``"A"``, ``"A:H"``, ``"3"``, ``"3:5"``.
    A column span is already a range address; a row key needs the ``r:r``
    form, since a bare number is no address.
    """

    if axis == "column":
        target = sheet.range(key if ":" in key else f"{key}:{key}")
        target.column_width = size
        applied = target.column_width
    else:
        target = sheet.range(key if ":" in key else f"{key}:{key}")
        target.row_height = size
        applied = target.row_height
    if applied is None or abs(float(applied) - size) > 1.0:
        raise RuntimeError(
            f"{axis} {key!r} kept {applied!r} instead of the requested {size}; "
            "refusing to capture a case it does not match"
        )


def _apply_page_setup(sht, setup: Any) -> None:
    """Applies the ``page_setup`` block through the AppleScript page setup.

    Mirrors the Windows driver: the fit axes and zoom are reset to zoom 100
    first, then the case's fit or scale is applied. The paper size is not
    exposed on Mac; a new ja-JP book prints on A4 (paper 9), and any other
    requested paper is refused.
    """

    if not isinstance(setup, dict):
        return
    k = _keywords()
    page_setup = sht.api.page_setup_object
    orientation = setup.get("orientation")
    if orientation == "portrait":
        page_setup.page_orientation.set(k.portrait)
    elif orientation == "landscape":
        page_setup.page_orientation.set(k.landscape)
    paper = setup.get("paper")
    if paper is not None and int(paper) != 9:
        raise RuntimeError(f"macOS Excel exposes no paper size; cannot apply paper {paper!r}")
    page_setup.zoom.set(100)
    fit_w = int(setup.get("fit_to_width") or 0)
    fit_h = int(setup.get("fit_to_height") or 0)
    if fit_w or fit_h:
        page_setup.zoom.set(False)
        page_setup.fit_to_pages_wide.set(fit_w if fit_w else _FIT_AXIS_UNCONSTRAINED)
        page_setup.fit_to_pages_tall.set(fit_h if fit_h else _FIT_AXIS_UNCONSTRAINED)
    elif setup.get("scale") is not None:
        page_setup.zoom.set(int(setup["scale"]))


def _read_breaks(ws) -> "tuple[List[int], List[int]]":
    """Returns the 0-based row / column page breaks, automatic and manual.

    The collections are read by count and 1-based index: fetching an empty
    collection whole returns a missing-value keyword, not an empty list.
    """

    k = _keywords()
    h_count = int(ws.count(each=k.horizontal_page_break))
    v_count = int(ws.count(each=k.vertical_page_break))
    h_breaks = sorted(
        int(ws.horizontal_page_breaks[i].location.first_row_index.get()) - 1 for i in range(1, h_count + 1)
    )
    v_breaks = sorted(
        int(ws.vertical_page_breaks[i].location.first_column_index.get()) - 1 for i in range(1, v_count + 1)
    )
    return h_breaks, v_breaks


def _fit_readback(value: Any) -> Any:
    """Maps a fit-axis readback to the Windows golden's shape: int, or False for unconstrained."""

    if isinstance(value, bool) or value is None:
        return False
    number = int(value)
    return False if number >= _FIT_AXIS_UNCONSTRAINED else number


def _read_applied(sht, resolved_area: str) -> "tuple[Dict[str, Any], Dict[str, Any]]":
    """Reads the page setup and track sizes Excel applied, as the Windows driver does."""

    page_setup = sht.api.page_setup_object
    zoom = page_setup.zoom.get()
    fitting = isinstance(zoom, bool)
    orientation = str(page_setup.page_orientation.get())
    # The fit axes only take effect while zoom is off; under a zoom they are
    # reported as unconstrained, as the Windows driver leaves them.
    applied: Dict[str, Any] = {
        "orientation": "landscape" if orientation.endswith("landscape") else "portrait",
        "paper": None,
        "zoom": False if fitting else int(zoom),
        "fit_to_width": _fit_readback(page_setup.fit_to_pages_wide.get()) if fitting else False,
        "fit_to_height": _fit_readback(page_setup.fit_to_pages_tall.get()) if fitting else False,
        "margins": {
            key: round(float(getattr(page_setup, f"{key}_margin").get()) / _POINTS_PER_INCH, 6)
            for key in ("left", "right", "top", "bottom", "header", "footer")
        },
    }
    geometry: Dict[str, Any] = {}
    first_rect = resolved_area.split(",")[0] if resolved_area else ""
    if ":" in first_rect:
        start, end = first_rect.split(":")
        first_row, first_col = _split_a1(start)
        last_row, last_col = _split_a1(end)
        cells = sht.range
        if last_col - first_col < _GEOMETRY_TRACK_CAP:
            geometry["column_widths_pt"] = [
                round(float(cells((first_row, col)).width), 4) for col in range(first_col, last_col + 1)
            ]
        if last_row - first_row < _GEOMETRY_TRACK_CAP:
            geometry["row_heights_pt"] = [
                round(float(cells((row, first_col)).height), 4) for row in range(first_row, last_row + 1)
            ]
    font = sht.api.cells["A1"].style_object.font_object
    geometry["normal_font"] = f"{font.name.get()} {float(font.font_size.get()):g}"
    return applied, geometry


def _split_a1(addr: str) -> "tuple[int, int]":
    """Splits a bare A1 address into 1-based (row, column) indices."""

    match = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", addr.strip())
    if match is None:
        raise ValueError(f"not a cell address: {addr!r}")
    col = 0
    for ch in match.group(1).upper():
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(match.group(2)), col


def _apply_and_read_print(wb, print_spec: Dict[str, Any]) -> Dict[str, Any]:
    """Applies the print area, titles and manual breaks, then reads the result.

    The page setup is already in force (`_apply_page_setup` runs before the
    content). Returns the golden ``expect.print`` mapping in the Windows
    driver's shape. Mac Excel exposes no page count, so ``pages`` is derived
    from the breaks for a single-rectangle print area and is ``None`` for any
    other.
    """

    k = _keywords()
    sht = _resolve_print_sheet(wb, print_spec)
    ws = sht.api
    page_setup = ws.page_setup_object

    print_area = print_spec.get("print_area")
    if isinstance(print_area, str) and print_area:
        page_setup.print_area.set(print_area)

    titles = print_spec.get("print_titles")
    if isinstance(titles, dict):
        rows = titles.get("rows")
        cols = titles.get("cols")
        if isinstance(rows, str) and rows:
            page_setup.print_title_rows.set(rows)
        if isinstance(cols, str) and cols:
            page_setup.print_title_columns.set(cols)

    breaks = print_spec.get("manual_breaks")
    if isinstance(breaks, dict):
        for row1 in breaks.get("rows") or []:
            ws.rows[int(row1)].page_break.set(k.page_break_manual)
        for col_letter in breaks.get("cols") or []:
            ws.columns[_split_a1(f"{col_letter}1")[1]].page_break.set(k.page_break_manual)

    raw_area = page_setup.print_area.get()
    resolved_area = _normalise_print_area(raw_area if isinstance(raw_area, str) else "")
    _repaginate(sht, resolved_area)
    try:
        h_breaks, v_breaks = _read_breaks(ws)
    except Exception as exc:
        raise RuntimeError(f"macOS Excel could not read page-break collections: {_format_mac_error(exc)}") from exc

    single_area = bool(resolved_area) and "," not in resolved_area
    pages = (len(h_breaks) + 1) * (len(v_breaks) + 1) if single_area else None
    applied, geometry = _read_applied(sht, resolved_area)
    return {
        "print_area": resolved_area,
        "h_breaks": h_breaks,
        "v_breaks": v_breaks,
        "pages": pages,
        "applied_page_setup": applied,
        "applied_geometry": geometry,
    }


def _write_cell(sht, addr: str, rec: Dict[str, Any], *, context: str = "setup cell") -> None:
    """Writes one normalised {kind, value} record to `sht!addr`."""

    kind = rec.get("kind")
    rng = sht.range(addr)
    if kind == "blank":
        rng.clear_contents()
        return
    if kind == "number":
        rng.value = float(rec["value"])
        return
    if kind == "bool":
        # Writing a Python bool lands as TRUE/FALSE in Excel.
        rng.value = bool(rec["value"])
        return
    if kind == "text":
        text = str(rec["value"])
        if text == "":
            # Assigning "" leaves the cell genuinely blank, which is a
            # different cell state from a zero-length string: ISBLANK
            # flips to TRUE and COUNTA drops it. The apostrophe prefix is
            # the entry convention that produces the non-blank
            # zero-length string, and it is a display flag rather than
            # part of the stored text -- the cell reads back with
            # ISBLANK FALSE, COUNTA 1, ISTEXT TRUE and LEN 0. It goes
            # through the formula route because the prefix is honoured on
            # entry, not on a value assignment.
            rng.formula2 = "'"
            return
        # A value assignment parses number- or date-looking text ("123",
        # "1.25"), so that case is re-entered behind the same prefix.
        rng.value = text
        if rng.value != text:
            rng.formula2 = "'" + text
        return
    if kind == "formula":
        _assign_formula(rng, rec["formula"], context=context)
        return
    if kind == "error":
        # Entered like a typed `#N/A`: the cell holds the error as a
        # constant, so nothing that inspects the cell sees a formula.
        code = _error_constant(rec.get("code", "#VALUE!"))
        rng.formula2 = code
        readback = _formula_readback(rng)
        if readback != code:
            raise _FormulaRetentionError(
                f"Excel did not keep the error constant for {context}: wrote {code!r}, read back {readback!r}"
            )
        return
    raise ValueError(f"unknown cell kind: {kind}")


def _format_mac_error(exc: BaseException) -> str:
    return f"{type(exc).__name__}: {exc}"[:200]
