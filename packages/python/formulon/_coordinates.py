"""The cell coordinate records: a cell, a cell rectangle, and a rectangle on a given sheet.

The record modules build on these, so this module imports nothing from the package. ``_workbook`` re-exports each
name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class CellRect:
    """Cell rectangle: 0-based, inclusive corners ``(first_row, first_col)`` through ``(last_row, last_col)``."""

    #: The 0-based first row.
    first_row: int
    #: The 0-based first column.
    first_col: int
    #: The 0-based last row, inclusive.
    last_row: int
    #: The 0-based last column, inclusive.
    last_col: int


@dataclass(frozen=True)
class CellAddress:
    """One cell: 0-based ``row`` and ``col``. A record field of this type also takes an A1 string (``"C3"``)."""

    #: The 0-based row.
    row: int
    #: The 0-based column.
    col: int


@dataclass(frozen=True)
class SheetRect:
    """A cell rectangle on sheet index ``sheet``."""

    #: The 0-based index of the sheet.
    sheet: int
    #: The cell rectangle on that sheet.
    rect: CellRect
