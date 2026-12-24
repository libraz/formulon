"""The cell-value records: ``ErrorCode`` with its generated display-name table, ``ExcelError``, ``ExcelPicture``,
and the ``NativeValue`` alias they make up.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import IntEnum
from typing import List, Union, cast

from ._c import _sint, _uint


@dataclass(frozen=True)
class ExcelError:
    """An Excel cell error such as ``#DIV/0!``.

    Native reads return one for an error value, and :meth:`Sheet.set_value`
    stores one as a cell error. Its string form is the en-US display literal.
    """

    #: The error, an ``ErrorCode`` value.
    code: ErrorCode

    def __post_init__(self) -> None:
        if isinstance(self.code, bool):
            raise TypeError("ExcelError.code must be an ErrorCode")
        object.__setattr__(self, "code", ErrorCode(_sint(self.code, "code")))

    def __str__(self) -> str:
        return self.code.display_name


@dataclass(frozen=True)
class ExcelPicture:
    """A picture value, as a cell or formula result holds it.

    Read its image and alt text with :meth:`Workbook.get_cell_picture`; :meth:`Sheet.set_value` places it in a
    cell. Its string form is ``[picture]``. The id names a picture of the workbook that returned it; an id from
    another workbook is not detected.
    """

    #: The picture's id in the workbook that returned it.
    picture_id: int

    def __post_init__(self) -> None:
        object.__setattr__(self, "picture_id", _uint(cast(int, self.picture_id), "picture_id", role="quantity"))

    def __str__(self) -> str:
        return "[picture]"


#: A value as plain Python data: ``None`` for blank, ``float``, ``bool``,
#: ``str``, :class:`ExcelError`, :class:`ExcelPicture`, or a row-major list of
#: rows of them for an array result.
NativeValue = Union[None, float, bool, str, ExcelError, ExcelPicture, List[List["NativeValue"]]]


class ErrorCode(IntEnum):
    """Excel cell-error ordinals (mirror of ``formulon::ErrorCode``).

    These are the values carried by :attr:`Value.error_code` and accepted
    by :meth:`Sheet.set_error`.
    """

    NULL = 0
    DIV0 = 1
    VALUE = 2
    REF = 3
    NAME = 4
    NUM = 5
    NA = 6
    GETTING_DATA = 7
    SPILL = 8
    CALC = 9
    FIELD = 10
    BLOCKED = 11
    CONNECT = 12
    EXTERNAL = 13
    BUSY = 14
    PYTHON = 15
    UNKNOWN = 16

    @property
    def display_name(self) -> str:
        """The error as Excel spells it in a cell (``#DIV/0!``)."""
        return _ERROR_DISPLAY_NAMES[self.name]


# Display literal per `ErrorCode` member name, generated from `kErrorTable` in src/value.h.
# <error-display-names:begin>
_ERROR_DISPLAY_NAMES = {
    "NULL": "#NULL!",
    "DIV0": "#DIV/0!",
    "VALUE": "#VALUE!",
    "REF": "#REF!",
    "NAME": "#NAME?",
    "NUM": "#NUM!",
    "NA": "#N/A",
    "GETTING_DATA": "#GETTING_DATA",
    "SPILL": "#SPILL!",
    "CALC": "#CALC!",
    "FIELD": "#FIELD!",
    "BLOCKED": "#BLOCKED!",
    "CONNECT": "#CONNECT!",
    "EXTERNAL": "#EXTERNAL!",
    "BUSY": "#BUSY!",
    "PYTHON": "#PYTHON!",
    "UNKNOWN": "#UNKNOWN!",
}
# <error-display-names:end>
