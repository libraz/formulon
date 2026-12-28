"""Input validation that needs no workbook: values, colours and dates.

``_inputs`` re-exports each public name, and the range normalisers that read A1 text against a workbook stay there.
"""

from __future__ import annotations

import datetime
import math
import numbers
import re
from typing import Any, Tuple

from ._c import FormulonError, _argument_message, _require_record
from ._enums import ColorKind
from ._status import StatusCode
from ._style_records import Color
from ._value_records import Value

_COLOR_TEXT = re.compile(r"#(?:[0-9a-fA-F]{6}|[0-9a-fA-F]{8})")


def _invalid(message: str, context: str = "") -> FormulonError:
    return FormulonError(StatusCode.INVALID_ARGUMENT, message, context)


# ---------------------------------------------------------------------------
# Values
# ---------------------------------------------------------------------------


def value_input(value: Any, path: str) -> Value:
    """``value`` when it is a :class:`Value`, whose constructor validated its payload; else a ``TypeError``."""
    if not isinstance(value, Value):
        raise TypeError(_argument_message(path, "must be a Value"))
    return value


# ---------------------------------------------------------------------------
# Colours
# ---------------------------------------------------------------------------


def color_input(value: Any, label: str) -> Color:
    """A ``ColorInput`` as a :class:`Color`: ``"#RRGGBB"`` (opaque), ``"#AARRGGBB"`` or a :class:`Color` whose ``kind``
    is given (``<label>.kind is required``)."""
    if isinstance(value, str):
        if not _COLOR_TEXT.fullmatch(value):
            raise TypeError(_argument_message(label, 'must be "#RRGGBB" or "#AARRGGBB"'))
        digits = value[1:] if len(value) == 9 else "FF" + value[1:]
        return Color(kind=ColorKind.RGB, argb=int(digits, 16))
    _require_record(value, Color, label, "colour string or a Color")
    return value


def optional_color_input(value: Any, label: str) -> Color:
    """:func:`color_input`, with ``None`` read as the absent colour (``ColorKind.NONE``)."""
    return Color(ColorKind.NONE) if value is None else color_input(value, label)


# ---------------------------------------------------------------------------
# Dates
# ---------------------------------------------------------------------------

# The en-US format code a General cell takes for each written date kind.
_DATE_FORMAT = "m/d/yyyy"
_DATETIME_FORMAT = "m/d/yyyy h:mm"
_TIME_FORMAT = "h:mm:ss"


def _day_fraction(t: datetime.time) -> float:
    return (t.hour * 3600 + t.minute * 60 + t.second) / 86400 + t.microsecond / 86400000000


def date_serial(value: Any, *, date1904: bool, path: str = "value") -> Tuple[float, str]:
    """``(serial, en-US format code)`` of a ``date``, naive ``datetime`` or naive ``time``.

    A ``time`` is the fraction of a day in ``[0, 1)``.

    Raises:
      TypeError: for a ``timedelta`` or any other type.
      ValueError: for a ``datetime`` or ``time`` that carries a time zone.
      InvalidArgumentError: when the date lies outside the date system.
    """
    from ._metadata import convert_civil_to_serial

    if isinstance(value, datetime.datetime):
        if value.tzinfo is not None:
            raise ValueError(_argument_message(path, "must be a naive datetime; it is a wall-clock reading"))
        day = convert_civil_to_serial(value.date(), date1904=date1904)
        return day + _day_fraction(value.time()), _DATETIME_FORMAT
    if isinstance(value, datetime.date):
        return convert_civil_to_serial(value, date1904=date1904), _DATE_FORMAT
    if isinstance(value, datetime.time):
        if value.tzinfo is not None:
            raise ValueError(_argument_message(path, "must be a naive time; it is a wall-clock reading"))
        return _day_fraction(value), _TIME_FORMAT
    raise TypeError(_argument_message(path, "must be a date, datetime or time"))


def civil_datetime(value: Any, label: str) -> datetime.datetime:
    """A ``date`` or ``datetime`` input as a naive local ``datetime``.

    A ``date`` is midnight; a naive ``datetime`` is the local wall clock as
    given, as every date slot (a cell included) reads it.

    Raises:
      TypeError: for any other type (a ``str``, ``time`` or number included).
      ValueError: for a ``datetime`` that carries a time zone.
    """
    if isinstance(value, datetime.datetime):
        if value.tzinfo is not None:
            raise ValueError(_argument_message(label, "must be a naive datetime; it is a wall-clock reading"))
        return value
    if isinstance(value, datetime.date):
        return datetime.datetime(value.year, value.month, value.day)
    raise TypeError(_argument_message(label, "must be a datetime.date or datetime.datetime"))


def serial_datetime(serial: Any, *, date1904: bool) -> datetime.datetime:
    """The naive ``datetime`` a serial names, its fraction rounded to the microsecond.

    Raises:
      TypeError: when ``serial`` is not a number.
      InvalidArgumentError: for a non-finite serial, or one outside the date
        system (before day 1 of the 1900 system or day 0 of the 1904 one, or
        past 9999-12-31).
    """
    from ._metadata import convert_serial_to_civil

    if isinstance(serial, bool) or not isinstance(serial, numbers.Real):
        raise TypeError(_argument_message("serial", "must be a number"))
    x = float(serial)
    if not math.isfinite(x):
        raise _invalid(_argument_message("serial", "is not a date serial"))
    whole = math.floor(x)
    day = convert_serial_to_civil(whole, date1904=date1904)
    try:
        return day + datetime.timedelta(microseconds=round((x - whole) * 86400000000))
    except OverflowError:
        raise _invalid(_argument_message("serial", "rounds past 9999-12-31")) from None
