"""The sparkline records: one sparkline and a group of them, as read and as added.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, Union

from ._coordinates import CellAddress, SheetRect
from ._enums import BlanksAs, SparklineAxisType, SparklineType, _enum
from ._style_records import Color, ColorInput


@dataclass(frozen=True)
class Sparkline:
    """One sparkline: the data ``source`` and its single ``location`` cell."""

    #: The data range the sparkline plots, stored text without a sheet name on the group's sheet; ``None`` when the
    #: source was deleted or the stored range text does not resolve, in which case that text is kept so the sparkline is
    #: written back unchanged.
    source: Optional[SheetRect]
    #: The single cell that shows the sparkline.
    location: CellAddress
    _stored_source: Optional[str] = field(default=None, init=False, repr=False, compare=False)


@dataclass
class SparklineInput:
    """One sparkline of an input. A :class:`Sparkline` read back is accepted in its place."""

    #: The data range, as a range record or sheet-qualified A1 text; unqualified text resolves on the receiving sheet.
    #: ``None`` stores a sparkline whose source was deleted; ``""`` and text with a tab or carriage return are an
    #: ``InvalidArgumentError``.
    source: Union[SheetRect, str, None]
    #: The cell that shows the sparkline, as an address record or A1 text.
    location: Union[CellAddress, str]


@dataclass(frozen=True)
class SparklineGroup:
    """A sparkline group of a sheet's worksheet extension list."""

    #: The group's id: an opaque string, unique on its sheet, stable while the workbook is open and not saved; a read
    #: always carries one. A session handle valid only in its workbook, it is ignored on add.
    id: str = ""
    #: The sparkline type: line, column or stacked (win/loss).
    type: SparklineType = SparklineType.LINE
    #: Colour of the line or columns; ``None`` when the group states none.
    color_series: Optional[Color] = None
    #: Colour of negative points; ``None`` when the group states none.
    color_negative: Optional[Color] = None
    #: Colour of the horizontal axis; ``None`` when the group states none.
    color_axis: Optional[Color] = None
    #: Colour of the markers; ``None`` when the group states none.
    color_markers: Optional[Color] = None
    #: Colour of the first point; ``None`` when the group states none.
    color_first: Optional[Color] = None
    #: Colour of the last point; ``None`` when the group states none.
    color_last: Optional[Color] = None
    #: Colour of the highest point; ``None`` when the group states none.
    color_high: Optional[Color] = None
    #: Colour of the lowest point; ``None`` when the group states none.
    color_low: Optional[Color] = None
    #: ``True`` to show a marker at every point of a line sparkline.
    markers: bool = False
    #: ``True`` to highlight the highest point.
    high: bool = False
    #: ``True`` to highlight the lowest point.
    low: bool = False
    #: ``True`` to highlight the first point.
    first: bool = False
    #: ``True`` to highlight the last point.
    last: bool = False
    #: ``True`` to highlight negative points.
    negative: bool = False
    #: ``True`` to show the horizontal axis.
    display_x_axis: bool = False
    #: ``True`` to plot data in hidden rows and columns.
    display_hidden: bool = False
    #: ``True`` to plot the group right to left; the default is ``False``.
    right_to_left: bool = False
    #: How the vertical axis minimum is chosen: per sparkline, shared by the group, or the custom value.
    min_axis_type: SparklineAxisType = SparklineAxisType.INDIVIDUAL
    #: How the vertical axis maximum is chosen: per sparkline, shared by the group, or the custom value.
    max_axis_type: SparklineAxisType = SparklineAxisType.INDIVIDUAL
    #: The custom vertical axis minimum; ``None`` when not set.
    manual_min: Optional[float] = None
    #: The custom vertical axis maximum; ``None`` when not set.
    manual_max: Optional[float] = None
    #: ``True`` to space points by a date axis.
    date_axis: bool = False
    #: The group's date range, stored text without a sheet name on the group's sheet; ``None`` when absent or when its
    #: stored text does not resolve. ``""`` is an ``InvalidArgumentError``.
    date_axis_range: Optional[SheetRect] = None
    #: Line width in points; 0.75 for a new group.
    line_width_pt: float = 0.75
    #: How empty cells are plotted: as a gap, as zero, or by connecting the neighbours.
    empty_cells_as: BlanksAs = BlanksAs.GAP
    #: The sparklines of the group.
    sparklines: List[Sparkline] = field(default_factory=list)
    _stored_date_axis: Optional[str] = field(default=None, init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        object.__setattr__(self, "type", _enum(SparklineType, self.type))
        object.__setattr__(self, "min_axis_type", _enum(SparklineAxisType, self.min_axis_type))
        object.__setattr__(self, "max_axis_type", _enum(SparklineAxisType, self.max_axis_type))
        object.__setattr__(self, "empty_cells_as", _enum(BlanksAs, self.empty_cells_as))


@dataclass
class SparklineGroupInput:
    """A sparkline group :meth:`Sheet.add_sparkline_group` adds: every :class:`SparklineGroup` field, each
    defaulting as a new line group does. A :class:`SparklineGroup` read back is accepted in its place; its ``id``,
    a session handle valid only in its workbook, is ignored on add. As an input, a field given as ``None`` takes its
    default.
    """

    #: The sparkline type: line, column or stacked (win/loss).
    type: SparklineType = SparklineType.LINE
    #: Colour of the line or columns; ``None`` for no colour.
    color_series: Optional[ColorInput] = None
    #: Colour of negative points; ``None`` for no colour.
    color_negative: Optional[ColorInput] = None
    #: Colour of the horizontal axis; ``None`` for no colour.
    color_axis: Optional[ColorInput] = None
    #: Colour of the markers; ``None`` for no colour.
    color_markers: Optional[ColorInput] = None
    #: Colour of the first point; ``None`` for no colour.
    color_first: Optional[ColorInput] = None
    #: Colour of the last point; ``None`` for no colour.
    color_last: Optional[ColorInput] = None
    #: Colour of the highest point; ``None`` for no colour.
    color_high: Optional[ColorInput] = None
    #: Colour of the lowest point; ``None`` for no colour.
    color_low: Optional[ColorInput] = None
    #: ``True`` to show a marker at every point of a line sparkline.
    markers: bool = False
    #: ``True`` to highlight the highest point.
    high: bool = False
    #: ``True`` to highlight the lowest point.
    low: bool = False
    #: ``True`` to highlight the first point.
    first: bool = False
    #: ``True`` to highlight the last point.
    last: bool = False
    #: ``True`` to highlight negative points.
    negative: bool = False
    #: ``True`` to show the horizontal axis.
    display_x_axis: bool = False
    #: ``True`` to plot data in hidden rows and columns.
    display_hidden: bool = False
    #: ``True`` to plot the group right to left; the default is ``False``.
    right_to_left: bool = False
    #: How the vertical axis minimum is chosen: per sparkline, shared by the group, or the custom value.
    min_axis_type: SparklineAxisType = SparklineAxisType.INDIVIDUAL
    #: How the vertical axis maximum is chosen: per sparkline, shared by the group, or the custom value.
    max_axis_type: SparklineAxisType = SparklineAxisType.INDIVIDUAL
    #: The custom vertical axis minimum; ``None`` when not set.
    manual_min: Optional[float] = None
    #: The custom vertical axis maximum; ``None`` when not set.
    manual_max: Optional[float] = None
    #: ``True`` to space points by a date axis.
    date_axis: bool = False
    #: The group's date range, as a range record or sheet-qualified A1 text; ``None`` for none. Text with a tab or
    #: carriage return is an ``InvalidArgumentError``.
    date_axis_range: Union[SheetRect, str, None] = None
    #: Line width in points; 0.75 for a new group.
    line_width_pt: float = 0.75
    #: How empty cells are plotted: as a gap, as zero, or by connecting the neighbours.
    empty_cells_as: BlanksAs = BlanksAs.GAP
    #: The sparklines of the group; an add needs at least one.
    sparklines: Sequence[Union[SparklineInput, Sparkline]] = ()

    def __post_init__(self) -> None:
        self.empty_cells_as = _enum(BlanksAs, self.empty_cells_as)
