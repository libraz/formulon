"""The records of a table: its properties, columns, style options, the input that creates one and custom table styles.

The ``Table`` handle in ``_table`` imports ``_workbook``, so these records sit in a module of their own that imports
no handle. ``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, TypedDict, Union

from ._coordinates import CellRect, SheetRect
from ._enums import TableStyleElementType, TableTotalsRowFunction, _enum


@dataclass(frozen=True)
class TableColumn:
    """One column of :attr:`TableProperties.columns`."""

    #: The column's name, the text of its header cell.
    name: str
    #: The function the column's totals-row cell applies; the none member when the column has no totals-row function.
    totals_row_function: TableTotalsRowFunction = TableTotalsRowFunction.NONE
    #: The column's totals-row label text; ``None`` when the column has none.
    totals_row_label: Optional[str] = None
    #: The formula of the ``custom`` totals-row function, leading ``=`` included; ``None`` for any other function.
    totals_row_formula: Optional[str] = None
    #: The column's calculated-column formula as it reads in the first data row, leading ``=`` included
    #: (``=[@Qty]*10``); ``None`` when the column has none.
    calculated_formula: Optional[str] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "totals_row_function", _enum(TableTotalsRowFunction, self.totals_row_function))


class TableColumnPatch(TypedDict, total=False):
    """One element of :meth:`Table.update`'s ``columns``, a partial :class:`TableColumn`.

    An omitted key keeps the setting and ``None`` clears it (``totals_row_function=None`` is the none member). A
    :class:`TableColumn` read back is accepted in its place; its ``name`` is ignored. The result is checked as a
    whole: the custom function needs a non-empty ``totals_row_formula``, any other function drops the formula, and an
    empty string for a label or formula raises ``InvalidArgumentError`` (clear with ``None``).
    """

    #: The function the column's totals-row cell applies; ``None`` is the none member.
    totals_row_function: Optional[TableTotalsRowFunction]
    #: The totals-row label text.
    totals_row_label: Optional[str]
    #: The formula of the ``custom`` totals-row function, with or without a leading ``=``.
    totals_row_formula: Optional[str]
    #: The column's calculated-column formula, with or without a leading ``=``, as entered in the first data row
    #: (``[@Qty]*10`` binds to this table). The mark is the state: a formula that differs from the column's mark (after
    #: binding and normalizing) marks the column and fills every data cell, constants included, with it moved to its
    #: row; the same formula changes nothing and refills nothing; ``None`` removes the mark and leaves the cells; a
    #: table with no data row only takes the mark.
    calculated_formula: Optional[str]


@dataclass(frozen=True)
class TableProperties:
    """One table, as :meth:`Table.get_properties` returns it.

    The style is read through :meth:`Table.get_style_options`.
    """

    #: The table's one name: the name formulas and ``Workbook.table`` use, also written as the file's name attribute.
    name: str
    #: The table's sheet and range, header and totals rows included.
    range: SheetRect
    #: ``True`` when the table has a header row.
    header_row: bool = True
    #: ``True`` when the table has a totals row.
    totals_row: bool = False
    #: The table's columns, in sheet order.
    columns: List[TableColumn] = field(default_factory=list)


@dataclass(frozen=True)
class TableStyleOptions:
    """The style element of a table (``<tableStyleInfo>``), as :meth:`Table.get_style_options` returns it.

    :meth:`Table.update_style_options` takes these fields as keyword arguments.
    """

    #: The name of the applied table style; ``None`` for an element without a named style. It may name a custom style.
    style_name: Optional[str] = None
    #: Whether the first column is formatted specially.
    show_first_column: bool = False
    #: Whether the last column is formatted specially.
    show_last_column: bool = False
    #: Whether odd and even rows are banded.
    show_row_stripes: bool = False
    #: Whether odd and even columns are banded.
    show_column_stripes: bool = False


@dataclass
class TableInput:
    """A table :meth:`Sheet.add_table` creates. A field given as ``None`` takes its default."""

    #: The cells the table covers, header row included, as a ``CellRect`` or an unqualified A1 range on the receiving
    #: sheet. :meth:`Sheet.add_table` adds a blank data row to a header-only range and to a two-row range with a header
    #: and a totals row.
    range: Union[CellRect, str]
    #: The new table's name; it must not be one another table already uses, nor be or start with a reference in the
    #: profile locale's R1C1 letters (de ``Z1S1``), and an empty string is rejected.
    name: str
    #: One name per column of the range; each non-empty header cell must already hold its name and an empty one receives
    #: it. An empty string as a name is rejected. When omitted the names come from the
    #: header cells, an empty one named as Excel does (``Column1``, ...). Blank and repeated names are numbered as
    #: :meth:`Sheet.add_table` describes.
    columns: Optional[Sequence[str]] = None
    #: The built-in or custom table style to apply; omitted or ``None`` is the workbook's table-style default
    #: (:meth:`Workbook.get_table_style_defaults`), else ``TableStyleMedium2``; an empty string is invalid. A
    #: custom style that does not apply to tables, and a built-in slicer style (``SlicerStyleLight1``, ...), raise
    #: :class:`InvalidArgumentError`; when the default is used and does not apply to tables, the call fails with
    #: ``StatusCode.PRECONDITION_FAILED``.
    style_name: Optional[str] = None
    #: ``False`` creates the table without a style element, which needs ``style_name`` omitted; default ``True``.
    styled: bool = True
    #: Whether the first column is emphasized; omitted takes the creation default, which is off.
    show_first_column: Optional[bool] = None
    #: Whether the last column is emphasized; omitted takes the creation default, which is off.
    show_last_column: Optional[bool] = None
    #: Whether odd rows are banded; omitted takes the creation default, which is on for a styled table.
    show_row_stripes: Optional[bool] = None
    #: Whether odd columns are banded; omitted takes the creation default, which is off.
    show_column_stripes: Optional[bool] = None
    #: ``True`` when the table has a header row; default ``True``.
    header_row: bool = True
    #: ``True`` when the table has a totals row; default ``False``.
    totals_row: bool = False


@dataclass(frozen=True)
class TableStyleElement:
    """One region of a custom table style. As an input, a ``None`` ``size`` takes the default."""

    #: The table region this element formats (a table style element type).
    type: TableStyleElementType
    #: The stripe band size in rows or columns, at least 1; 1 for a region that is not a stripe.
    size: int = 1
    #: Index of the differential format applied to the region; ``None`` for a region listed without formatting.
    dxf_index: Optional[int] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "type", _enum(TableStyleElementType, self.type))


@dataclass(frozen=True)
class TableStyle:
    """A custom table / PivotTable style from ``<tableStyles>``.

    As an input, a field given as ``None`` takes its default.
    """

    #: The style name.
    name: str
    #: Whether PivotTables may use the style; a PivotTable given a style that excludes them is refused at entry.
    pivot: bool = True
    #: Whether tables may use the style; a table given a style that excludes them is refused at entry.
    table: bool = True
    #: The formatted regions of the style.
    elements: List[TableStyleElement] = field(default_factory=list)
