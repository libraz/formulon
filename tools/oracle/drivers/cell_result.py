"""Turns an xlwings cell or spill observation into a :class:`CaseResult`.

The Mac and Windows drivers read results the same way and differ only in two
platform primitives, which every entry point takes as callables:

  - ``displayed_text(cell)`` -- the cell's rendered string via the bridge.
  - ``app_evaluate(app)`` / ``spill_shape(app, anchor, *, max_cells)`` -- the
    ``Application.Evaluate`` adapter and the spill-shape probe built on it.
"""

from __future__ import annotations

import datetime as _dt
from typing import Any, Callable, Dict, List, Optional

from ._locale import normalise_error_token
from .base import (
    _ERR_DISPLAY_NAMES,
    CaseResult,
    _datetime_to_serial,
    case_formula_cell,
    case_shape_samples,
    is_empty_text_result,
)

DisplayedText = Callable[[Any], Optional[str]]
Evaluate = Callable[[str], Any]

# ERROR.TYPE result -> canonical error name.
_ERROR_TYPE_NAMES = {
    1: "#NULL!",
    2: "#DIV/0!",
    3: "#VALUE!",
    4: "#REF!",
    5: "#NAME?",
    6: "#NUM!",
    7: "#N/A",
    8: "#GETTING_DATA",
    9: "#SPILL!",
    10: "#CONNECT!",
    11: "#BLOCKED!",
    12: "#UNKNOWN!",
    13: "#FIELD!",
    14: "#CALC!",
}


class HarnessCannotCapture(RuntimeError):
    """The driver cannot tell what kind of value a cell holds; the case is not recorded."""


# TYPE result for an error value and for a text value.
_TYPE_ERROR = 16
_TYPE_TEXT = 2


def _evaluate_number(evaluate: Optional[Evaluate], expression: str) -> Optional[int]:
    if evaluate is None:
        return None
    try:
        value = evaluate(expression)
    except Exception:
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return int(value)


def _error_name_from_excel(evaluate: Optional[Evaluate], cell) -> Optional[str]:
    """Asks Excel for the cell's error kind via ``ERROR.TYPE``; None if it cannot say."""

    code = _evaluate_number(evaluate, f"ERROR.TYPE({cell.get_address(external=True)})")
    return None if code is None else _ERROR_TYPE_NAMES.get(code)


def error_display_from_cell(cell, displayed_text: DisplayedText, evaluate: Optional[Evaluate] = None) -> Optional[str]:
    """Returns the canonical Excel error name for `cell`, or None when it holds no error.

    Only an error-typed value from the bridge (``xlwings.utils.CVErr``) is taken as an error on
    its own. A string value or displayed text spelled like an error is equally what a text result
    such as ``VALUETOTEXT(#N/A)`` reads back as, so the cell's ``TYPE`` decides: 16 is an error
    (named by the spelling, else by ``ERROR.TYPE``), 2 is text. A cell whose type cannot be read
    raises :class:`HarnessCannotCapture` rather than being guessed.
    """

    return _error_display_from_value(cell.value, cell, displayed_text, evaluate)


def _error_display_from_value(raw, cell, displayed_text: DisplayedText, evaluate: Optional[Evaluate]) -> Optional[str]:
    try:
        from xlwings.utils import CVErr  # type: ignore

        if isinstance(raw, CVErr):
            s = str(raw)
            if s in _ERR_DISPLAY_NAMES:
                return s
    except Exception:  # pragma: no cover - older xlwings without CVErr
        pass

    spelled: Optional[str] = None
    if isinstance(raw, str):
        # ja-JP / de-DE / fr-FR builds may surface the localized token; the golden carries the
        # canonical English form.
        spelled = raw if raw in _ERR_DISPLAY_NAMES else normalise_error_token(raw)
        if spelled is None and raw:
            return None
    text = displayed_text(cell) if spelled is None else None
    if text:
        # A value too wide for its column renders as a run of '#' (a long localized TRUE such
        # as VERDADEIRO); the bridge still read the value itself.
        if set(text) == {"#"} and raw is not None and not isinstance(raw, str):
            return None
        spelled = text if text in _ERR_DISPLAY_NAMES else normalise_error_token(text)
        if spelled is None and not text.startswith("#"):
            return None
    elif spelled is None:
        return None

    kind = _evaluate_number(evaluate, f"TYPE({cell.get_address(external=True)})")
    if kind is None:
        raise HarnessCannotCapture(f"cannot read the type of a cell reading {raw if spelled else text!r}")
    if kind == _TYPE_ERROR:
        name = spelled or _error_name_from_excel(evaluate, cell)
        if name is not None:
            return name
        raise HarnessCannotCapture(f"error cell {text!r} has no ERROR.TYPE name")
    # A value the bridge did not return would otherwise record as blank.
    if raw is None:
        raise HarnessCannotCapture(f"cell of TYPE {kind} displaying {text!r} read back without its value")
    return None


def classify_value(cell, evaluate, displayed_text: DisplayedText) -> CaseResult:
    """Converts an xlwings cell observation into a CaseResult.

    The ``cell.value`` read happens once up front; error cells may consult
    the COM ``.Text`` fallback where the Python-side value is lossy.
    Pre-1900 serials come back as ``None`` and are recorded blank: no
    displayed-text parse exists for them. ``evaluate`` is
    the Application.Evaluate adapter that resolves an empty read-back into
    ``""`` or blank; without it (``None``) an empty read-back stays blank.
    """

    v = cell.value
    err = _error_display_from_value(v, cell, displayed_text, evaluate)
    if err is not None:
        return CaseResult(id="", kind="error", error_code=err)

    # The classifier has no workbook epoch metadata, so datetimes use the
    # shared 1900-system conversion; 1904 cases should expose date values
    # through a numeric/boolean formula such as N(DATE()).
    if isinstance(v, _dt.datetime):
        return CaseResult(id="", kind="number", value=_datetime_to_serial(v))
    if isinstance(v, _dt.date):  # pragma: no cover - xlwings mostly returns datetime
        combined = _dt.datetime(v.year, v.month, v.day)
        return CaseResult(id="", kind="number", value=_datetime_to_serial(combined))

    if isinstance(v, bool):
        return CaseResult(id="", kind="bool", value=bool(v))
    if isinstance(v, (int, float)):
        return CaseResult(id="", kind="number", value=float(v))

    if v is None or v == "":
        if evaluate is not None and is_empty_text_result(evaluate, cell):
            return CaseResult(id="", kind="text", value="")
        return CaseResult(id="", kind="blank")

    if isinstance(v, str):
        return CaseResult(id="", kind="text", value=v)

    if isinstance(v, list):
        rows = len(v)
        cols = 0
        if rows > 0 and isinstance(v[0], list):
            cols = len(v[0])
            flat = [array_cell_from_scalar(classify_python_scalar(item)) for row in v for item in row]
        else:
            cols = rows
            rows = 1
            flat = [array_cell_from_scalar(classify_python_scalar(item)) for item in v]
        return CaseResult(
            id="",
            kind="array",
            value=flat,
            array_shape=[rows, cols],
        )
    return CaseResult(id="", kind="text", value=str(v))


def classify_python_scalar(v: Any) -> CaseResult:
    """Classifies a scalar value already extracted from an xlwings array."""

    if isinstance(v, _dt.datetime):
        return CaseResult(id="", kind="number", value=_datetime_to_serial(v))
    if isinstance(v, _dt.date):  # pragma: no cover - xlwings mostly returns datetime
        combined = _dt.datetime(v.year, v.month, v.day)
        return CaseResult(id="", kind="number", value=_datetime_to_serial(combined))
    if isinstance(v, bool):
        return CaseResult(id="", kind="bool", value=bool(v))
    if isinstance(v, (int, float)):
        return CaseResult(id="", kind="number", value=float(v))
    if v is None or v == "":
        return CaseResult(id="", kind="blank")
    if isinstance(v, str):
        # Without the cell there is no TYPE to ask, and error-spelled text reads back the same.
        if v in _ERR_DISPLAY_NAMES or normalise_error_token(v) is not None:
            raise HarnessCannotCapture(f"array element {v!r} may be an error or its text")
        return CaseResult(id="", kind="text", value=v)
    return CaseResult(id="", kind="text", value=str(v))


def array_cell_from_scalar(result: CaseResult) -> Any:
    if result.kind == "blank":
        return None
    if result.kind in {"number", "bool", "text"}:
        return result.value
    if result.kind == "error":
        return {"kind": "error", "code": result.error_code or "#UNKNOWN!"}
    return {"kind": result.kind, "value": result.value}


def classify_shape_result(
    app,
    sht,
    anchor_addr: str,
    samples: List[str],
    *,
    displayed_text: DisplayedText,
    app_evaluate: Callable[[Any], Callable[[str], Any]],
    spill_shape: Callable[..., tuple[int, int]],
    read_cell: Callable[[Any], Any] = lambda cell: cell,
) -> CaseResult:
    """Records a spill as its shape plus the case's declared sample cells.

    For results too large to materialise cell by cell. The shape comes from
    the same non-invasive probe the cell walk uses; only the listed cells
    are read, each through ``read_cell``.
    """

    rows, cols = spill_shape(app, sht.range(anchor_addr), max_cells=None)
    evaluate = app_evaluate(app)
    values = {
        addr: array_cell_from_scalar(classify_value(read_cell(sht.range(addr)), evaluate, displayed_text))
        for addr in samples
    }
    return CaseResult(id="", kind="array_shape", value=values, array_shape=[rows, cols])


def classify_case_result(
    app,
    sht,
    case: Dict[str, Any],
    *,
    shape_result: Callable[[Any, Any, str, List[str]], CaseResult],
    result_cell: Callable[[Any, Any, str], CaseResult],
) -> CaseResult:
    """Reads one case's result in whichever capture mode it declares."""

    anchor_addr = case_formula_cell(case)
    samples = case_shape_samples(case)
    if samples is not None:
        return shape_result(app, sht, anchor_addr, samples)
    return result_cell(app, sht, anchor_addr)


def classify_result_cell(
    app,
    sht,
    anchor_addr: str,
    *,
    displayed_text: DisplayedText,
    app_evaluate: Callable[[Any], Callable[[str], Any]],
    spill_shape: Callable[..., tuple[int, int]],
    read_cell: Callable[[Any], Any] = lambda cell: cell,
) -> CaseResult:
    """Classifies the anchor scalar or the full dynamic spill if present.

    Every cell is read through ``read_cell``, which lets a platform choose
    how ``.value`` is obtained.
    """

    shape = spill_shape(app, sht.range(anchor_addr))
    rows, cols = shape
    evaluate = app_evaluate(app)
    if rows == 1 and cols == 1:
        return classify_value(read_cell(sht.range(anchor_addr)), evaluate, displayed_text)
    anchor = sht.range(anchor_addr)
    flat: List[Any] = []
    for r in range(rows):
        for c in range(cols):
            flat.append(
                array_cell_from_scalar(classify_value(read_cell(anchor.offset(r, c)), evaluate, displayed_text))
            )
    return CaseResult(id="", kind="array", value=flat, array_shape=[rows, cols])
