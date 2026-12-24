"""The records of a What-If data table (``TABLE()``): its result range, its input cells, and the input that creates
one.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, Union

from ._coordinates import CellAddress, CellRect


@dataclass(frozen=True)
class DataTableInputCell:
    """An input cell of a data table; ``deleted`` marks one removed by a row or column delete."""

    #: The input cell's 0-based row.
    row: int
    #: The input cell's 0-based column.
    col: int
    #: ``True`` when a row or column delete removed the input cell; ignored on input.
    deleted: bool


@dataclass(frozen=True)
class DataTable:
    """A What-If data table (``TABLE()``): its result range and input cells, all 0-based.

    The row input cell receives the values of the row above the range, the column input cell those of the column
    left of it. A one-variable table has one input (``row_oriented`` says which, the other is ``None``), a
    two-variable table both. A deleted input makes the table evaluate to ``#REF!``.
    """

    #: The result range of the table, 0-based and inclusive.
    range: CellRect
    #: ``True`` for a two-variable table, which has both a row and a column input cell.
    two_dimensional: bool
    #: For a one-variable table, ``True`` when its input is the row input cell and ``False`` when it is the column input
    #: cell.
    row_oriented: bool
    #: The cell that receives the values of the row above the range; ``None`` when the table has none.
    row_input: Optional[DataTableInputCell]
    #: The cell that receives the values of the column left of the range; ``None`` when the table has none.
    column_input: Optional[DataTableInputCell]


@dataclass
class DataTableInput:
    """A data table :meth:`Sheet.add_data_table` creates.

    ``row_input`` / ``column_input`` each take a :class:`CellAddress`, a :class:`DataTableInputCell` read back or
    one A1 cell.
    """

    #: The result range of the table, a ``CellRect`` or an unqualified A1 range.
    range: Union[CellRect, str]
    #: The cell that receives the values of the row above the range; omitted or ``None`` for none. Give it alone or with
    #: ``column_input``.
    row_input: Union[CellAddress, DataTableInputCell, str, None] = None
    #: The cell that receives the values of the column left of the range; omitted or ``None`` for none. Give it alone or
    #: with ``row_input``.
    column_input: Union[CellAddress, DataTableInputCell, str, None] = None
