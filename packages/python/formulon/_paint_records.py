"""The DrawingML paint records charts and shapes share: colours with their transforms, fills, lines and line ends,
and the fill and line patches.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, TypedDict, Union

from ._enums import ChartLineDash, ChartLineEndSize, ChartLineEndType
from ._style_records import Color, ColorInput, ResolvedColor


@dataclass(frozen=True)
class ColorTransform:
    """One colour transform child of a DrawingML colour (``lumMod``, ``shade``, ``alpha``, ...)."""

    #: The element's local name: a letter, then letters and digits, at most 32 characters.
    name: str
    #: The ``val`` attribute in the element's DrawingML unit (thousandths of a percent for most); ``None`` for an
    #: element without one.
    value: Optional[int] = None


@dataclass(frozen=True)
class DrawingColor:
    """A DrawingML colour as the file states it: a base colour, its transforms in document order (``alpha``
    included) and the colour and opacity Excel renders for them.

    On input ``resolved`` and ``resolved_transparency_pct`` are ignored. A theme base with a non-zero ``tint`` is the
    shorthand for its ``lumMod`` / ``lumOff`` pair and cannot sit beside transforms.
    """

    #: The base colour: RGB or theme.
    base: Color
    #: The transforms in document order.
    transforms: List[ColorTransform] = field(default_factory=list)
    #: The colour Excel renders, opaque; ``None`` when a transform is one the engine does not model.
    resolved: Optional[ResolvedColor] = None
    #: The transparency Excel renders as a percentage (0..100) after the ``alpha``, ``alphaMod`` and ``alphaOff``
    #: transforms in their written order, 0 without one; ``None`` when ``resolved`` is ``None``.
    resolved_transparency_pct: Optional[float] = None


@dataclass
class DrawingColorInput:
    """A colour with transforms for a fill or outline; a plain ``ColorInput`` stands for a base with none.

    A :class:`DrawingColor` read back is accepted in its place; its ``resolved`` and ``resolved_transparency_pct``
    are ignored.
    """

    #: The base colour, an RGB or theme colour.
    base: ColorInput
    #: The transforms in document order; omitted or ``None`` writes none.
    transforms: Optional[Sequence[ColorTransform]] = ()


@dataclass(frozen=True)
class ChartFill:
    """Solid fill of a chart element."""

    #: The solid fill colour; ``None`` when the element states none.
    color: Optional[DrawingColor] = None
    #: The fill transparency as a percentage (0..100); ``None`` when the colour has no alpha.
    transparency_pct: Optional[float] = None
    #: ``True`` for an explicit no-fill.
    none: bool = False
    #: ``True`` on a read when the stored paint cannot be stated by this record (a gradient, pattern or picture, or a
    #: colour element it cannot hold); read only, and ignored on input.
    other: bool = False


@dataclass(frozen=True)
class ChartLineEnd:
    """Decoration at one end of a line; drawn only on open geometry."""

    #: The decoration.
    type: ChartLineEndType
    #: The decoration's width; ``None`` when the end states none (drawn medium).
    width: Optional[ChartLineEndSize] = None
    #: The decoration's length; ``None`` when the end states none (drawn medium).
    length: Optional[ChartLineEndSize] = None


@dataclass
class ChartLineEndInput:
    """A line end to set; an omitted size states none (drawn medium). A :class:`ChartLineEnd` read back is accepted
    in its place."""

    #: The decoration.
    type: ChartLineEndType
    #: The decoration's width.
    width: Optional[ChartLineEndSize] = None
    #: The decoration's length.
    length: Optional[ChartLineEndSize] = None


@dataclass(frozen=True)
class ChartLine:
    """Outline of a chart element."""

    #: The outline colour; ``None`` when the element states none.
    color: Optional[DrawingColor] = None
    #: The outline transparency as a percentage (0..100); ``None`` when the colour has no alpha.
    transparency_pct: Optional[float] = None
    #: The outline width in points; ``None`` when the element states none.
    width_pt: Optional[float] = None
    #: The dash style of the outline; ``None`` when the element states none.
    dash: Optional[ChartLineDash] = None
    #: ``True`` for an explicit no-line.
    none: bool = False
    #: ``True`` on a read when the outline fill cannot be stated by this record (a gradient, pattern or a colour
    #: element it cannot hold); read only, and ignored on input.
    other: bool = False
    #: The decoration at the line's start; ``None`` when the outline states none.
    head_end: Optional[ChartLineEnd] = None
    #: The decoration at the line's end; ``None`` when the outline states none.
    tail_end: Optional[ChartLineEnd] = None


class ChartFillPatch(TypedDict, total=False):
    """Fill patch: an omitted key is kept, ``None`` removes the element; a colour is an RGB or theme ``ColorInput`` (indexed and automatic are rejected)."""

    #: The solid fill colour, an RGB or theme colour with optional transforms. Omitted keeps it, ``None`` removes it.
    color: Optional[Union[ColorInput, DrawingColorInput, DrawingColor]]
    #: The fill transparency as a percentage, 0 to 100. Omitted keeps it, ``None`` removes it.
    transparency_pct: Optional[float]
    #: ``True`` writes an explicit no-fill and ``False`` removes it; omitted keeps it, ``None`` is rejected.
    none: Optional[bool]


class ChartLinePatch(TypedDict, total=False):
    """Outline patch; a colour is an RGB or theme ``ColorInput`` (indexed and automatic are rejected).

    A line end is drawn only on open geometry (lines, connectors, arcs); a closed shape keeps it and ignores it.
    """

    #: The outline colour, an RGB or theme colour with optional transforms. Omitted keeps it, ``None`` removes it.
    color: Optional[Union[ColorInput, DrawingColorInput, DrawingColor]]
    #: The outline transparency as a percentage, 0 to 100. Omitted keeps it, ``None`` removes it.
    transparency_pct: Optional[float]
    #: The outline width in points. Omitted keeps it, ``None`` removes it.
    width_pt: Optional[float]
    #: The dash style of the outline. Omitted keeps it, ``None`` removes it.
    dash: Optional[ChartLineDash]
    #: ``True`` writes an explicit no-line and ``False`` removes it. Omitted keeps it; ``None`` is rejected.
    none: Optional[bool]
    #: The decoration at the line's start; it replaces the stored one whole. Omitted keeps it, ``None`` removes it.
    head_end: Optional[Union[ChartLineEndInput, ChartLineEnd]]
    #: The decoration at the line's end; it replaces the stored one whole. Omitted keeps it, ``None`` removes it.
    tail_end: Optional[Union[ChartLineEndInput, ChartLineEnd]]
