"""The records every drawing object of a sheet shares: its anchor, placement and common properties, plus the
connector-end and slicer records.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

from ._enums import AnchorEditAs, AnchorKind, DrawingObjectKind, SlicerCrossFilter, SlicerSortOrder


@dataclass(frozen=True)
class DrawingAnchor:
    """The placement of a drawing object as read; sizes and offsets are in EMU.

    ``from_*`` is the top-left marker; ``to_*`` is the bottom-right marker of a two-cell anchor and zero otherwise.
    """

    #: The anchor kind: absolute, one-cell or two-cell.
    kind: AnchorKind
    #: How the object follows row and column edits (it moves and resizes, moves only, or stays put); written for a
    #: two-cell anchor only.
    edit_as: AnchorEditAs
    #: 0-based row of the top-left marker.
    from_row: int
    #: 0-based column of the top-left marker.
    from_col: int
    #: Vertical offset of the top-left corner within ``from_row``, in EMU; for an absolute anchor, the y position from
    #: A1.
    from_row_offset_emu: int
    #: Horizontal offset of the top-left corner within ``from_col``, in EMU; for an absolute anchor, the x position from
    #: A1.
    from_col_offset_emu: int
    #: 0-based row of the bottom-right marker of a two-cell anchor. 0 unless the anchor is two-cell.
    to_row: int
    #: 0-based column of the bottom-right marker of a two-cell anchor. 0 unless the anchor is two-cell.
    to_col: int
    #: Vertical offset of the bottom-right corner within ``to_row``, in EMU. 0 unless the anchor is two-cell.
    to_row_offset_emu: int
    #: Horizontal offset of the bottom-right corner within ``to_col``, in EMU. 0 unless the anchor is two-cell.
    to_col_offset_emu: int
    #: The object's own unrotated width in EMU; a two-cell anchor's width is its box, 0 when its end lies before its
    #: start within a column.
    width_emu: int
    #: The object's own unrotated height in EMU; a two-cell anchor's height is its box, 0 when its end lies before its
    #: start within a row.
    height_emu: int


@dataclass
class DrawingAnchorInput:
    """A drawing anchor to add or to merge into an object's; a ``None`` field is not applied.

    On add, an omitted ``kind`` is the operation's default (one-cell for a picture, two-cell for a chart,
    shape or slicer), an omitted ``edit_as`` the anchor's own kind and every other omitted field ``0``.
    A two-cell anchor takes its box from ``to_*`` (an all-zero ``to_*`` sizes the box from ``width_emu`` /
    ``height_emu``); a one-cell anchor takes the size. A zero size is the picture's pixel size times 9525
    and Excel's default frame for a chart; a shape or slicer needs a non-zero one. A two-cell ``to_*`` cell in an
    earlier row or column than the ``from_*`` cell is refused; an end before the start inside one row or column is
    kept as given, and the box is 0 along that axis, as Excel draws it. On update the fields
    merge into the current anchor: an omitted ``kind`` keeps the object's kind, a given one converts it,
    and a ``to_*`` field on a one-cell anchor or a size on a two-cell one is refused.
    """

    #: The anchor kind: absolute, one-cell or two-cell. An absolute kind is not added; on update it is kept on an
    #: object whose anchor is absolute, with ``from_row`` and ``from_col`` 0 and the offsets as its position from A1.
    kind: Optional[AnchorKind] = None
    #: How the object follows row and column edits (it moves and resizes, moves only, or stays put); written for a
    #: two-cell anchor only.
    edit_as: Optional[AnchorEditAs] = None
    #: 0-based row of the top-left marker.
    from_row: Optional[int] = None
    #: 0-based column of the top-left marker.
    from_col: Optional[int] = None
    #: Vertical offset of the top-left corner within ``from_row``, in EMU; for an absolute anchor, the y position from
    #: A1.
    from_row_offset_emu: Optional[int] = None
    #: Horizontal offset of the top-left corner within ``from_col``, in EMU; for an absolute anchor, the x position from
    #: A1.
    from_col_offset_emu: Optional[int] = None
    #: 0-based row of the bottom-right marker of a two-cell anchor. Not accepted on a one-cell anchor.
    to_row: Optional[int] = None
    #: 0-based column of the bottom-right marker of a two-cell anchor. Not accepted on a one-cell anchor.
    to_col: Optional[int] = None
    #: Vertical offset of the bottom-right corner within ``to_row``, in EMU. Not accepted on a one-cell anchor.
    to_row_offset_emu: Optional[int] = None
    #: Horizontal offset of the bottom-right corner within ``to_col``, in EMU. Not accepted on a one-cell anchor.
    to_col_offset_emu: Optional[int] = None
    #: The object's own unrotated width in EMU. Not accepted on a two-cell anchor, except as the size of an all-zero
    #: bottom-right marker box on add.
    width_emu: Optional[int] = None
    #: The object's own unrotated height in EMU. Not accepted on a two-cell anchor, except as the size of an all-zero
    #: bottom-right marker box on add.
    height_emu: Optional[int] = None


@dataclass(frozen=True)
class DrawingProperties:
    """The fields every anchored object of a sheet's drawing has; sizes and offsets are in EMU. ``description``
    is ``None`` when the object has none."""

    #: The object's id in the sheet's drawing.
    object_id: int
    #: The object's kind: picture, shape, chart, group, connector, other graphic frame or other.
    kind: DrawingObjectKind
    #: The object's name.
    name: str
    #: The object's alternative text; ``None`` when it has none.
    description: Optional[str]
    #: ``True`` when the object is hidden.
    hidden: bool
    #: Where the object sits on the sheet.
    anchor: DrawingAnchor


@dataclass(frozen=True)
class ShapeConnection:
    """One glued end of a connector."""

    #: The id of the shape the end is glued to, in the same drawing.
    object_id: int
    #: The connection site on that shape, from 0.
    site_index: int


@dataclass
class DrawingPlacementInput:
    """Name, description, visibility and placement of a new drawing object (:meth:`Sheet.add_picture`, the
    placement of a :class:`ChartInput`; :class:`ShapeInput` and :class:`SlicerInput` extend it).
    """

    #: The object's name; omitted takes the kind's default and ``""`` is an ``InvalidArgumentError`` (api-conventions
    #: §5 rule 30).
    name: Optional[str] = None
    #: The object's alternative text; ``""`` and omitted both mean none (api-conventions §5 rule 30).
    description: str = ""
    #: Whether the object is hidden; unset means shown.
    hidden: Optional[bool] = None
    #: Where the object is placed; unset takes the operation's default anchor kind at A1.
    anchor: Optional[DrawingAnchorInput] = None


@dataclass(frozen=True)
class SlicerProperties:
    """The slicer fields of a table slicer; the frame's anchor, name, description and visibility are on
    :class:`DrawingProperties`.

    The selection itself lives in the table's AutoFilter.
    """

    #: The id of the slicer's frame in the sheet's drawing.
    object_id: int
    #: The caption shown in the slicer header.
    caption: str
    #: The name of the slicer cache the slicer belongs to.
    cache_name: str
    #: The name of the table the slicer filters.
    table_name: str
    #: The name of the table column the slicer filters.
    column_name: str
    #: The name of the slicer style; ``None`` without a style.
    style_name: Optional[str]
    #: The number of columns the slicer lays its item buttons out in.
    column_count: int
    #: The height of each item row in points.
    row_height_pt: float
    #: The order the slicer lists its items in.
    sort_order: SlicerSortOrder
    #: How the slicer cross-filters its items (items with data listed first, items without data shown in place, or no
    #: cross-filtering).
    cross_filter: SlicerCrossFilter


@dataclass
class SlicerInput(DrawingPlacementInput):
    """A slicer :meth:`Sheet.add_slicer` adds; a ``None`` field is not applied.

    The frame is always two-cell (``anchor.kind`` ``None`` or ``TWO_CELL``) and needs a box or a size. The
    name and caption default to the column name (the name is made unique).
    """

    #: The caption shown in the slicer header; the column name when omitted or ``""`` (api-conventions §5 rule 30).
    caption: Optional[str] = None
    #: The name of the slicer style; ``None`` creates the slicer without a style and an empty string is rejected.
    #: Omitted leaves the default.
    style_name: Optional[str] = None
    #: The number of columns the slicer lays its item buttons out in; 1 when omitted.
    column_count: Optional[int] = None
    #: The height of each item row in points, finite and not negative; 19 when omitted.
    row_height_pt: Optional[float] = None
    #: The order the slicer lists its items in; ascending when omitted.
    sort_order: Optional[SlicerSortOrder] = None
    #: How the slicer cross-filters its items (items with data listed first, items without data shown in place, or no
    #: cross-filtering); the default cross filter when omitted.
    cross_filter: Optional[SlicerCrossFilter] = None
