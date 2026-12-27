"""The records every drawing object of a sheet shares: its anchor, placement and common properties, plus the
connector-end, slicer and shape records.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Mapping, Optional, Union

from ._enums import (
    AnchorEditAs,
    AnchorKind,
    DrawingObjectKind,
    FontScheme,
    ShapeTextAlign,
    ShapeTextAnchor,
    ShapeTextVert,
    SlicerCrossFilter,
    SlicerSortOrder,
)
from ._paint_records import ChartFill, ChartLine, DrawingColor, DrawingColorInput
from ._style_records import ColorInput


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


@dataclass(frozen=True)
class ShapeProperties:
    """The shape fields of a shape, connector or group; the anchor, name, description and visibility are on
    :class:`DrawingProperties`.
    """

    #: The object's id in the sheet's drawing.
    object_id: int
    #: The object's kind: shape, connector or group.
    kind: DrawingObjectKind
    #: Name of the preset geometry; ``None`` for custom geometry or a group.
    preset_geometry: Optional[str]
    #: The shape's text, paragraphs joined with a newline.
    text: str
    #: ``True`` when the shape is a text box.
    text_box: bool
    #: The shape's own fill; ``None`` when it has none and draws its style's.
    fill: Optional[ChartFill]
    #: The shape's own outline; ``None`` when it has none and draws its style's.
    line: Optional[ChartLine]
    #: Clockwise rotation in degrees, as stored: 360 reads 360 and -90 reads -90.
    rotation_deg: float
    #: ``True`` when the shape is flipped horizontally.
    #: Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
    flip_h: bool
    #: ``True`` when the shape is flipped vertically.
    #: Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
    flip_v: bool
    #: The shape a connector's start is glued to; ``None`` when the start is free or the object is not a connector.
    start_connection: Optional[ShapeConnection]
    #: The shape a connector's end is glued to; ``None`` when the end is free or the object is not a connector.
    end_connection: Optional[ShapeConnection]
    #: The preset's adjust values stated as plain values, by guide name in document order, in the preset's raw
    #: DrawingML units; a guide holding another formula is not listed.
    adjust_values: Mapping[str, int]
    #: The text direction; ``None`` when the shape states none, which Excel draws horizontal.
    text_vert: Optional[ShapeTextVert]
    #: The vertical position of the text; ``None`` when the body states none (or the object is a connector or group),
    #: which Excel draws at the top.
    text_anchor: Optional[ShapeTextAnchor]
    #: The alignment of the first paragraph; ``None`` when it states none (or the object is a connector or group),
    #: which Excel draws left.
    text_align: Optional[ShapeTextAlign]
    #: The left inset of the text in points; ``None`` when the body states none (Excel draws 7.2).
    text_inset_left_pt: Optional[float]
    #: The top inset of the text in points; ``None`` when the body states none (Excel draws 3.6).
    text_inset_top_pt: Optional[float]
    #: The right inset of the text in points; ``None`` when the body states none (Excel draws 7.2).
    text_inset_right_pt: Optional[float]
    #: The bottom inset of the text in points; ``None`` when the body states none (Excel draws 3.6).
    text_inset_bottom_pt: Optional[float]
    #: The character size in points, read from the first run or, when the first paragraph has no run, from its
    #: paragraph mark; ``None`` when the text states none (Excel draws 11). :meth:`Shape.get_effective_style` reports
    #: the size that is drawn.
    font_size_pt: Optional[float]
    #: The character colour, read from the first run's solid fill or, when the first paragraph has no run, from its
    #: paragraph mark; ``None`` when the text states none or fills with something other than a solid colour.
    #: :meth:`Shape.get_effective_style` reports the colour that is drawn.
    font_color: Optional[DrawingColor]


@dataclass(frozen=True)
class ShapeEffectiveStyle:
    """What a shape or connector draws: its own paint and text properties with the style the shape names resolved
    against the workbook's theme; none of its members is ``None``.
    """

    #: The fill drawn: a solid colour with the colour Excel renders, ``none`` for no fill, or ``other``.
    fill: ChartFill
    #: The outline drawn; ``width_pt`` is ``None`` when ``none`` is set.
    line: ChartLine
    #: The theme font the style names; ``FontScheme.NONE`` when the shape has no style font.
    font_scheme: FontScheme
    #: The character colour drawn: the first run's, or the paragraph mark's when the first paragraph has no run, else
    #: the style's, else black.
    font_color: DrawingColor
    #: The character size drawn in points: the first run's, or the paragraph mark's when the first paragraph has no
    #: run, else 11.
    font_size_pt: float


@dataclass
class ShapeInput(DrawingPlacementInput):
    """A shape :meth:`Sheet.add_shape` appends; a ``None`` field is not applied.

    ``name`` defaults to the name Excel gives the shape (the locale's word and the object id less one) for a text box
    or a preset of Excel's shape gallery (connectors included), else ``Shape <id>``. The anchor is two-cell by default;
    an absolute anchor is not added.
    """

    #: Name of the preset geometry; ``None`` is rect, ``""`` is an ``InvalidArgumentError`` (api-conventions §5 rule
    #: 30), and a line or connector geometry makes a connector.
    preset_geometry: Optional[str] = None
    #: The shape's text, paragraphs joined with a newline; ``None`` and ``""`` both mean none (api-conventions §5 rule
    #: 30), and a connector holds none.
    text: Optional[str] = None
    #: Whether the shape is a text box.
    text_box: Optional[bool] = None
    #: The shape's own fill; unset draws the shape style's, and a ``None`` member of it is an omitted one. Its
    #: ``other`` is ignored, so a fill read with ``other`` set and passed back draws the shape style's.
    fill: Optional[ChartFill] = None
    #: The shape's own outline, read as ``fill`` is; an outline read with ``other`` set and passed back draws the
    #: shape style's.
    line: Optional[ChartLine] = None
    #: Clockwise rotation in degrees, stored as given to 1/60000 degree; a value that is not finite or beyond about
    #: +/-35791 degrees is an ``InvalidArgumentError``.
    rotation_deg: Optional[float] = None
    #: Whether the shape is flipped horizontally; ``None`` is not flipped.
    #: Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
    flip_h: Optional[bool] = None
    #: Whether the shape is flipped vertically; ``None`` is not flipped.
    #: Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
    flip_v: Optional[bool] = None
    #: Adjust values by guide name, each a guide of the preset, in its raw DrawingML units; ``None`` writes none. An
    #: empty, malformed or repeated name, or one the preset does not define (any name on a preset without adjust
    #: guides), is an ``InvalidArgumentError``, and more than 64 entries a
    #: ``SecurityError``.
    adjust_values: Optional[Mapping[str, int]] = None
    #: The text direction; ``None`` states none. A shape only.
    text_vert: Optional[ShapeTextVert] = None
    #: The vertical position of the text; ``None`` states none. A shape only.
    text_anchor: Optional[ShapeTextAnchor] = None
    #: The alignment written on every paragraph; ``None`` states none. A shape only.
    text_align: Optional[ShapeTextAlign] = None
    #: The left inset of the text in points, finite and within int32 EMU (negative allowed); ``None`` states none. A
    #: shape only.
    text_inset_left_pt: Optional[float] = None
    #: The top inset of the text in points, as ``text_inset_left_pt``; ``None`` states none. A shape only.
    text_inset_top_pt: Optional[float] = None
    #: The right inset of the text in points, as ``text_inset_left_pt``; ``None`` states none. A shape only.
    text_inset_right_pt: Optional[float] = None
    #: The bottom inset of the text in points, as ``text_inset_left_pt``; ``None`` states none. A shape only.
    text_inset_bottom_pt: Optional[float] = None
    #: The character size in points written on every run, 1 to 4000 and finite, kept to a hundredth; ``None`` states
    #: none. A shape only.
    font_size_pt: Optional[float] = None
    #: The character colour written on every run, an RGB or theme colour with up to 64 transforms; a
    #: :class:`DrawingColor` read back is accepted. ``None`` states none. A shape only.
    font_color: Optional[Union[ColorInput, DrawingColorInput, DrawingColor]] = None
