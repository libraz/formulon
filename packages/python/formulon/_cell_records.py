"""The cell-read records: cell values and formats over a range, display text, spill and array-formula reads,
parsed references, dependency-trace nodes, and phonetic readings.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Optional, Union

from ._c import ValueKind
from ._coordinates import CellAddress, CellRect
from ._enums import DisplayStatus, PhoneticAlignment, PhoneticType, SpillCause, _enum
from ._value_records import NativeValue


@dataclass(frozen=True)
class XfCell:
    """One stored cell and its own non-default cell XF, as :meth:`SheetOoxml.list_cell_xf_indices` returns it."""

    #: The 0-based row.
    row: int
    #: The 0-based column.
    col: int
    #: The cell's own cell-XF index into ``WorkbookOoxml.list_cell_xfs()``; never 0.
    xf_index: int


@dataclass(frozen=True)
class RangeCell:
    """One written coordinate, as :meth:`Sheet.list_cells` returns it."""

    #: The 0-based row.
    row: int
    #: The 0-based column.
    col: int
    #: The formula text as the sheet formula getter spells it; ``None`` for a constant. A reference to a
    #: workbook-scope name that a same-name sheet-local name hides from the formula's sheet reads as
    #: ``[0]!Name``; entering that text binds the workbook-scope name again.
    formula: Optional[str]
    #: The computed value as native data.
    value: NativeValue
    #: The ``ValueKind`` of ``value``.
    kind: ValueKind


@dataclass(frozen=True)
class DisplayText:
    """The text Excel displays for a value and the rendering outcome (``display_status``)."""

    #: The text Excel displays for the value.
    text: str
    #: The rendering outcome, a ``DisplayStatus`` value: ok, overflow or invalid format.
    display_status: DisplayStatus


@dataclass(frozen=True)
class CellsInRange:
    """One page of populated cells; ``next_cursor`` is ``None`` once no further cell exists."""

    #: The populated cells of this page.
    cells: List[RangeCell]
    #: The resume position for the next page; ``None`` when the range is exhausted.
    next_cursor: Optional[int]


@dataclass(frozen=True)
class CellNode:
    """A workbook-wide cell coordinate (precedents / dependents trace)."""

    #: The 0-based index of the sheet.
    sheet: int
    #: The 0-based row.
    row: int
    #: The 0-based column.
    col: int


@dataclass(frozen=True)
class Spill:
    """Dynamic-array spill region info for a cell, or the range of a PivotTable report."""

    #: The cell holding the dynamic-array formula, or the PivotTable's anchor cell (below the page-field rows that
    #: ``range`` includes).
    anchor: CellAddress
    #: ``True`` when the cell is the anchor of a spill refused with ``#SPILL!``, or of a blocked PivotTable report;
    #: the region is then the rectangle it attempted. ``False`` for a drawn spill or report.
    blocked: bool
    #: What blocks the region; ``None`` when ``blocked`` is ``False``.
    cause: Optional[SpillCause]
    #: The region including its anchor, whose top-left cell holds the dynamic-array formula or is a PivotTable's
    #: anchor; a report's region also takes the page-field rows above its anchor. A blocked region running past the
    #: sheet edge is clipped to the grid.
    range: CellRect


@dataclass(frozen=True)
class ParsedReference:
    """A parsed reference: the rectangle ``range`` and its sheet qualifier (``None`` when unqualified)."""

    #: The unquoted sheet qualifier; ``None`` when the text has none.
    sheet_name: Optional[str]
    #: The 0-based inclusive rectangle, with a whole column or row expanded to the grid edge.
    range: CellRect


@dataclass(frozen=True)
class ArrayFormula:
    """A legacy array (CSE) formula: the block it fills and its stored text.

    As the argument of :meth:`Sheet.set_array_formula`, ``range`` also takes an unqualified A1 range.
    """

    #: The block the formula fills; its top-left cell holds the formula.
    range: Union[CellRect, str]
    #: The formula text, with a leading ``=``; the ``=`` is optional on input.
    formula: str


@dataclass(frozen=True)
class PhoneticRun:
    """One ``<rPh>`` block: ``text`` reads the half-open span ``[start, end)`` of the cell text.

    Offsets are code points into the cell's ``str``. A whole-cell reading is
    the single run ``PhoneticRun(0, len(<cell text>), kana)``.
    """

    #: The inclusive start of the span, in code points.
    start: int = 0
    #: The exclusive end of the span, in code points.
    end: int = 0
    #: The kana reading of the span.
    text: str = ""


@dataclass(frozen=True)
class PhoneticProperties:
    """Result of :meth:`Sheet.get_cell_phonetic_properties`; the fields are those of
    ``set_cell_phonetic_properties``.
    """

    #: The index into the workbook's font table of the ruby text.
    font_index: int = 0
    #: The kana form, a ``PhoneticType`` value.
    type: PhoneticType = PhoneticType.HALFWIDTH_KATAKANA
    #: How the kana is distributed over the characters it covers, a ``PhoneticAlignment`` value.
    alignment: PhoneticAlignment = PhoneticAlignment.NO_CONTROL
    #: ``True`` when the properties are explicit: a phoneticPr element or a set call, an all-zero triple included;
    #: ``False`` for the state an absent element resolves to. Ignored on input.
    stated: bool = False

    def __post_init__(self) -> None:
        object.__setattr__(self, "type", _enum(PhoneticType, self.type))
        object.__setattr__(self, "alignment", _enum(PhoneticAlignment, self.alignment))
