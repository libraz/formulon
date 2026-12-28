"""The cell-format records: colours, fonts, fills, borders, alignment and protection, their patches, the XF and
differential-format records, named cell styles, the theme records, and the effective-style reads.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, TypedDict, Union

from ._enums import (
    BorderStyle,
    ColorKind,
    ColorResolution,
    EffectiveStyleSource,
    FillPattern,
    FontFamily,
    FontScheme,
    FontVerticalAlign,
    GradientType,
    HorizontalAlign,
    ReadingOrder,
    ThemeSource,
    UnderlineStyle,
    VerticalAlign,
)


@dataclass(frozen=True)
class Alignment:
    """How a cell's text is placed (OOXML ``<alignment>``).

    ``None`` is an omitted attribute; a value is a stated one, a default included. A read record
    carries ``None`` for every attribute the format does not state; as an input it writes only the
    attributes given. ``Alignment()`` is an empty ``<alignment/>`` element.
    """

    #: The horizontal alignment; ``GENERAL`` when omitted.
    horizontal: Optional[HorizontalAlign] = None
    #: The vertical alignment; ``BOTTOM`` when omitted.
    vertical: Optional[VerticalAlign] = None
    #: Whether text wraps within the cell; false when omitted.
    wrap_text: Optional[bool] = None
    #: Whether text shrinks to fit the cell width; false when omitted.
    shrink_to_fit: Optional[bool] = None
    #: The indent level, 0 to 255; 0 when omitted.
    indent: Optional[int] = None
    #: The text rotation in degrees, 0 to 180, or 255 for vertical text; 0 when omitted. A file can store 181 to
    #: 254, which :meth:`WorkbookOoxml.set_cell_xf` and :meth:`WorkbookOoxml.set_cell_style_xf` take back when it
    #: equals the replaced record's.
    text_rotation: Optional[int] = None
    #: The text reading order; ``CONTEXT`` when omitted.
    reading_order: Optional[ReadingOrder] = None
    #: Whether the last line is justified; effective with distributed horizontal alignment. False when omitted.
    justify_last_line: Optional[bool] = None
    #: The signed indent relative to the parent style; 0 when omitted.
    relative_indent: Optional[int] = None


@dataclass(frozen=True)
class CellProtection:
    """Whether a cell is locked and its formula hidden while the sheet is protected (OOXML ``<protection>``).

    ``None`` is an omitted attribute; a value is a stated one, a default included. A read record carries
    ``None`` for every attribute the format does not state; as an input it writes only the attributes given.
    ``CellProtection()`` is an empty ``<protection/>`` element.
    """

    #: ``True`` when the cell is locked, so it cannot be edited while its sheet is protected; locked when omitted.
    locked: Optional[bool] = None
    #: ``True`` when the cell's formula is hidden from the formula bar while its sheet is protected; not hidden when
    #: omitted.
    hidden: Optional[bool] = None


@dataclass(frozen=True)
class CellXf:
    """A resolved ``<xf>`` style record.

    ``alignment`` is ``None`` without an ``<alignment>`` child and ``protection`` without a ``<protection>``
    child.
    """

    #: Index of the font in the workbook font table.
    font_index: int
    #: Index of the fill in the workbook fill table.
    fill_index: int
    #: Index of the border in the workbook border table.
    border_index: int
    #: The number format id: a built-in id or one declared in ``<numFmts>``.
    num_fmt_id: int
    #: The ``<alignment>`` child; ``None`` when the record has none.
    alignment: Optional[Alignment] = None
    #: Index into ``<cellStyleXfs>`` of the named style this format inherits from.
    style_xf_index: int = 0
    #: Whether the record applies its number format: on a cell format it overrides the parent named style's, on a named
    #: style it is part of the style.
    apply_number_format: bool = False
    #: Whether the record applies its font: on a cell format it overrides the parent named style's, on a named
    #: style it is part of the style.
    apply_font: bool = False
    #: Whether the record applies its fill: on a cell format it overrides the parent named style's, on a named
    #: style it is part of the style.
    apply_fill: bool = False
    #: Whether the record applies its border: on a cell format it overrides the parent named style's, on a named
    #: style it is part of the style.
    apply_border: bool = False
    #: Whether the record applies its alignment: on a cell format it overrides the parent named style's, on a named
    #: style it is part of the style.
    apply_alignment: bool = False
    #: Whether the record applies its protection: on a cell format it overrides the parent named style's, on a named
    #: style it is part of the style.
    apply_protection: bool = False
    #: Whether the cell text carries a leading apostrophe that marks it as text.
    quote_prefix: bool = False
    #: The ``<protection>`` child; ``None`` when the record has none.
    protection: Optional[CellProtection] = None


@dataclass
class CellXfInput:
    """An ``<xf>`` record :meth:`WorkbookOoxml.add_cell_xf` and :meth:`WorkbookOoxml.add_cell_style_xf` write.

    ``alignment`` ``None`` writes no ``<alignment>`` element and ``Alignment()`` an empty one; likewise
    ``protection`` ``None`` writes no ``<protection>`` element and ``CellProtection()`` an empty one.
    A :class:`CellXf` read back is accepted in its place. ``style_xf_index`` applies to ``add_cell_xf`` only.
    A field given as ``None`` takes its default. An ``apply_*`` flag's default depends on the table: included for a
    named style (``add_cell_style_xf`` / ``set_cell_style_xf``), not applied for a cell format (``add_cell_xf`` /
    ``set_cell_xf``).
    """

    #: Index of the font in the workbook font table.
    font_index: int
    #: Index of the fill in the workbook fill table.
    fill_index: int
    #: Index of the border in the workbook border table.
    border_index: int
    #: The number format id: a built-in id or one declared in ``<numFmts>``.
    num_fmt_id: int
    #: The ``<alignment>`` child; omitted or ``None`` writes none.
    alignment: Optional[Alignment] = None
    #: Whether the record applies its number format, as on :class:`CellXf`; omitted or ``None`` takes the default above.
    apply_number_format: Optional[bool] = None
    #: Whether the record applies its font, as on :class:`CellXf`; omitted or ``None`` takes the default above.
    apply_font: Optional[bool] = None
    #: Whether the record applies its fill, as on :class:`CellXf`; omitted or ``None`` takes the default above.
    apply_fill: Optional[bool] = None
    #: Whether the record applies its border, as on :class:`CellXf`; omitted or ``None`` takes the default above.
    apply_border: Optional[bool] = None
    #: Whether the record applies its alignment, as on :class:`CellXf`; omitted or ``None`` takes the default above.
    apply_alignment: Optional[bool] = None
    #: Whether the record applies its protection, as on :class:`CellXf`; omitted or ``None`` takes the default above.
    apply_protection: Optional[bool] = None
    #: Whether the cell text carries a leading apostrophe that marks it as text; omitted is ``False``.
    quote_prefix: bool = False
    #: The ``<protection>`` child; omitted or ``None`` writes none.
    protection: Optional[CellProtection] = None
    #: Index into ``<cellStyleXfs>`` of the named style this format inherits from; it must name an entry added as a
    #: named-style format. Defaults to 0.
    style_xf_index: int = 0


@dataclass(frozen=True)
class Color:
    """A colour as an OOXML ``<color>`` element states it.

    Records read from a file keep the specification as written, so a theme
    colour stays a theme reference. An input that takes a colour also takes
    ``"#RRGGBB"`` or ``"#AARRGGBB"`` (:data:`ColorInput`). As an input, a field given as ``None`` takes its default.
    """

    #: Which selector the colour carries; only the matching field below is meaningful. Required.
    kind: ColorKind
    #: The colour as 0xAARRGGBB; meaningful when ``kind`` is RGB.
    argb: int = 0
    #: The theme colour index; meaningful when ``kind`` is theme.
    theme: int = 0
    #: The tint from -1 (darker) to 1 (lighter). A spreadsheet colour (cell, font, fill, border, conditional format,
    #: tab, sparkline) carries it on any kind and draws it on all but none, auto and indexed 64, storing it as Excel
    #: does, a signed 16-bit fraction of 32767 truncated toward zero, so a set tint reads back quantised (0.5 reads back
    #: as 16383/32767) and one that truncates to 0 reads back as 0. A chart or shape colour reads it only when ``kind``
    #: is theme and keeps its 1e-5 quantisation. Must be finite; writing NaN or infinity raises
    #: ``InvalidArgumentError``.
    tint: float = 0.0
    #: The legacy palette index; meaningful when ``kind`` is indexed.
    indexed: int = 0


def _no_color() -> Color:
    """The absent colour, the default of a record's colour field."""
    return Color(ColorKind.NONE)


@dataclass(frozen=True)
class Font:
    """A font record (``add_font`` input / ``get_font`` result).

    A font with ``scheme`` minor or major takes the name of the theme's face for the workbook profile's script (the
    script entry for a ja, ko, zh or th profile, the latin face for any other), whenever the font, the theme or the
    profile changes; the name given for it is replaced. A theme with no entry for the script leaves the name as it is.

    A cell font saves a ``False`` flag (``bold`` through ``extend``) the way Excel does, as no flag at all, so after a
    save and reload it reads ``None``; a differential font keeps ``False``.

    ``None`` on ``underline``, ``vert_align`` or ``scheme`` takes the default.
    """

    #: The typeface name; ``None`` when the font names none. A workbook font refuses ``""``.
    name: Optional[str] = None
    #: The font size in points; ``None`` without a ``<sz>`` element, which on a differential font leaves the size
    #: unchanged (a workbook font always has one).
    size_pt: Optional[float] = None
    #: Whether the font is bold (``<b>``); ``None`` without the element, which on a differential font leaves bold
    #: unchanged, while ``False`` switches it off.
    bold: Optional[bool] = None
    #: Whether the font is italic (``<i>``), with the same ``None`` rule as ``bold``.
    italic: Optional[bool] = None
    #: Whether the text is struck through (``<strike>``), with the same ``None`` rule as ``bold``.
    strike: Optional[bool] = None
    #: Whether the glyphs are drawn as outlines (``<outline>``), with the same ``None`` rule as ``bold``.
    outline: Optional[bool] = None
    #: Whether the glyphs carry a shadow (``<shadow>``), with the same ``None`` rule as ``bold``.
    shadow: Optional[bool] = None
    #: Whether the glyphs are condensed (``<condense>``), with the same ``None`` rule as ``bold``.
    condense: Optional[bool] = None
    #: Whether the glyphs are extended (``<extend>``), with the same ``None`` rule as ``bold``.
    extend: Optional[bool] = None
    #: The underline style.
    underline: UnderlineStyle = UnderlineStyle.NONE
    #: The vertical alignment of the text run (baseline, superscript or subscript).
    vert_align: FontVerticalAlign = FontVerticalAlign.BASELINE
    #: The font-family class; ``None`` without a ``<family>`` element. A stated 0 is absent and reads back ``None``.
    family: Optional[FontFamily] = None
    #: The charset codepage id, 0 to 255 (for example 128 for Shift_JIS); ``None`` without a ``<charset>`` element. A
    #: stated 0 is absent and reads back ``None``.
    charset: Optional[int] = None
    #: The theme font set the font links to (major or minor); none when the font has no ``<scheme>`` element. Meaningful
    #: only on a workbook that carries a theme part.
    scheme: FontScheme = FontScheme.NONE
    #: The ``<color>`` element, a ``ColorInput`` (or ``None``, the absent colour) on input; the none kind without one,
    #: which renders as the automatic colour.
    color: Color = field(default_factory=_no_color)


@dataclass(frozen=True)
class GradientStop:
    """One ``<stop>`` of a gradient fill: a colour at ``position`` (0..1).

    As an input, a field given as ``None`` takes its default.
    """

    #: The position of the stop along the gradient, 0..1.
    #: Must be finite; writing NaN or infinity raises ``InvalidArgumentError``
    #: unless it restates the value the record holds (a loaded file's).
    position: float = 0.0
    #: The colour at the stop.
    color: Color = field(default_factory=_no_color)


@dataclass(frozen=True)
class GradientFill:
    """A ``<gradientFill>``.

    As an input, a field given as ``None`` takes its default.
    """

    #: Whether the gradient is linear or path.
    type: GradientType = GradientType.LINEAR
    #: The angle of a linear gradient in degrees.
    #: Must be finite; writing NaN or infinity raises ``InvalidArgumentError``
    #: unless it restates the value the record holds (a loaded file's).
    angle_deg: float = 0.0
    #: The left edge (0..1) of a path gradient's focus.
    #: Must be finite; writing NaN or infinity raises ``InvalidArgumentError``
    #: unless it restates the value the record holds (a loaded file's).
    left: float = 0.0
    #: The right edge (0..1) of a path gradient's focus.
    #: Must be finite; writing NaN or infinity raises ``InvalidArgumentError``
    #: unless it restates the value the record holds (a loaded file's).
    right: float = 0.0
    #: The top edge (0..1) of a path gradient's focus.
    #: Must be finite; writing NaN or infinity raises ``InvalidArgumentError``
    #: unless it restates the value the record holds (a loaded file's).
    top: float = 0.0
    #: The bottom edge (0..1) of a path gradient's focus.
    #: Must be finite; writing NaN or infinity raises ``InvalidArgumentError``
    #: unless it restates the value the record holds (a loaded file's).
    bottom: float = 0.0
    #: The gradient's colour stops; writing more than 1024 raises ``SecurityError``.
    stops: List[GradientStop] = field(default_factory=list)


@dataclass(frozen=True)
class Fill:
    """A fill record. As an input, a field given as ``None`` takes its default."""

    #: The fill pattern (none, solid or one of the standard patterns).
    pattern: FillPattern = FillPattern.NONE
    #: The pattern's ``<fgColor>``, a ``ColorInput`` on input; the none kind when the element is absent.
    foreground: Color = field(default_factory=_no_color)
    #: The pattern's ``<bgColor>``, a ``ColorInput`` on input; the none kind when the element is absent.
    background: Color = field(default_factory=_no_color)
    #: The gradient of a ``<gradientFill>``, which makes the pattern fields ignored; ``None`` for a pattern fill.
    gradient: Optional[GradientFill] = None


@dataclass(frozen=True)
class BorderSide:
    """One side of a border: its style and colour (a ``ColorInput`` on input)."""

    #: The line style of the side (none, thin, medium, dashed, ...).
    style: BorderStyle = BorderStyle.NONE
    #: The side's ``<color>``; the none kind without one.
    color: Color = field(default_factory=_no_color)


@dataclass(frozen=True)
class Border:
    """A border record of the style table: four sides, the diagonal and its directions.

    As an input, a field given as ``None`` takes its default, on the record and on each :class:`BorderSide`.
    """

    #: The left side.
    left: BorderSide = field(default_factory=BorderSide)
    #: The right side.
    right: BorderSide = field(default_factory=BorderSide)
    #: The top side.
    top: BorderSide = field(default_factory=BorderSide)
    #: The bottom side.
    bottom: BorderSide = field(default_factory=BorderSide)
    #: The line drawn diagonally; ``diagonal_up`` and ``diagonal_down`` choose its directions.
    diagonal: BorderSide = field(default_factory=BorderSide)
    #: Whether the diagonal runs from bottom left to top right.
    diagonal_up: bool = False
    #: Whether the diagonal runs from top left to bottom right.
    diagonal_down: bool = False


@dataclass(frozen=True)
class CellFormat:
    """The format a cell shows, as :meth:`Sheet.get_cell_format` reads it.

    Read from the cell's effective XF (cell, then row, then column, then the
    default); conditional formatting is not applied. The XF index is
    :meth:`SheetOoxml.get_cell_xf_index`.
    """

    #: Which layer (cell, row, column or default) the effective XF came from.
    source: EffectiveStyleSource
    #: The number format code, as ``get_number_format`` reads it. ``General`` for General.
    number_format: str
    #: The cell's font.
    font: Font
    #: The cell's fill.
    fill: Fill
    #: The cell's border.
    border: Border
    #: The XF's stated alignment; every attribute is ``None`` when it states none.
    alignment: Alignment
    #: The XF's stated protection; every attribute is ``None`` when it states none.
    protection: CellProtection


#: A colour in a format patch: ``"#RRGGBB"`` or ``"#AARRGGBB"`` (either case;
#: alpha defaults to ``FF``), or a :class:`Color`.
ColorInput = Union[str, Color]


class FontPatch(TypedDict, total=False):
    """The font keys of :meth:`Sheet.update_cell_format`; an omitted key keeps its value.

    A group whose keys are all omitted changes nothing.
    """

    #: The typeface name; omitted keeps it, ``None`` resets it to the Normal style's font name. A stated name, even the
    #: current one, with ``scheme`` omitted also sets ``scheme`` to ``FontScheme.NONE``, as Excel unlinks a font from
    #: the theme when its name is stated: a theme-linked font is drawn with the theme's face whatever name it stores.
    #: A different name resets ``family`` and ``charset`` to the values Excel uses for the new face (the Normal font's
    #: when the face is the Normal font's); a same-face rename keeps them.
    name: Optional[str]
    #: The font size in points, 1 to 409; omitted keeps it, ``None`` resets it to the Normal style's font size.
    size_pt: Optional[float]
    #: Whether the font is bold; omitted keeps it, ``None`` removes the ``<b>`` element.
    bold: Optional[bool]
    #: Whether the font is italic; omitted keeps it, ``None`` removes the ``<i>`` element.
    italic: Optional[bool]
    #: Whether the text is struck through; omitted keeps it, ``None`` removes the ``<strike>`` element.
    strike: Optional[bool]
    #: Whether the glyphs are drawn as outlines; omitted keeps it, ``None`` removes the ``<outline>`` element.
    outline: Optional[bool]
    #: Whether the glyphs carry a shadow; omitted keeps it, ``None`` removes the ``<shadow>`` element.
    shadow: Optional[bool]
    #: Whether the glyphs are condensed; omitted keeps it, ``None`` removes the ``<condense>`` element.
    condense: Optional[bool]
    #: Whether the glyphs are extended; omitted keeps it, ``None`` removes the ``<extend>`` element.
    extend: Optional[bool]
    #: The underline style; omitted keeps it.
    underline: UnderlineStyle
    #: The vertical alignment of the text run (baseline, superscript or subscript); omitted keeps it.
    vert_align: FontVerticalAlign
    #: The font-family class; omitted keeps it, ``None`` or 0 removes the ``<family>`` element. A different ``name`` resets
    #: it; state it to keep a value.
    family: Optional[FontFamily]
    #: The charset codepage id; omitted keeps it, ``None`` or 0 removes the ``<charset>`` element. A different ``name``
    #: resets it; state it to keep a value.
    charset: Optional[int]
    #: The theme font set the font links to; omitted keeps it.
    scheme: FontScheme
    #: The font colour; omitted keeps it, ``None`` removes the ``<color>`` element.
    color: Optional[ColorInput]


class FillPatch(TypedDict, total=False):
    """The fill keys of :meth:`Sheet.update_cell_format`.

    Setting ``foreground`` or ``background`` on a fill without a pattern makes
    it ``FillPattern.SOLID`` unless ``pattern`` is given; any fill key drops a
    gradient.
    """

    #: The fill pattern; omitted keeps it.
    pattern: FillPattern
    #: The pattern's foreground colour; omitted keeps it. Setting it on a fill without a pattern makes the fill solid
    #: unless ``pattern`` is given.
    foreground: ColorInput
    #: The pattern's background colour; omitted keeps it. Setting it on a fill without a pattern makes the fill solid
    #: unless ``pattern`` is given.
    background: ColorInput
    #: A gradient to set, which replaces the pattern; omitted keeps it, ``None`` drops the gradient.
    gradient: Optional[GradientFill]


class BorderSidePatch(TypedDict, total=False):
    """One border side of a :class:`BorderPatch`."""

    #: The line style of the side; omitted keeps it.
    style: BorderStyle
    #: The colour of the side; omitted keeps it.
    color: ColorInput


class BorderPatch(TypedDict, total=False):
    """The border keys of :meth:`Sheet.update_cell_format`; each side merges into the current side."""

    #: Changes to the left side, merged into the current side; omitted keeps it.
    left: BorderSidePatch
    #: Changes to the right side, merged into the current side; omitted keeps it.
    right: BorderSidePatch
    #: Changes to the top side, merged into the current side; omitted keeps it.
    top: BorderSidePatch
    #: Changes to the bottom side, merged into the current side; omitted keeps it.
    bottom: BorderSidePatch
    #: Changes to the diagonal line, merged into the current line; omitted keeps it.
    diagonal: BorderSidePatch
    #: Whether the diagonal runs from bottom left to top right; omitted keeps it.
    diagonal_up: bool
    #: Whether the diagonal runs from top left to bottom right; omitted keeps it.
    diagonal_down: bool


class AlignmentPatch(TypedDict, total=False):
    """The alignment keys of :meth:`Sheet.update_cell_format`; ``None`` clears a key."""

    #: The horizontal alignment; omitted keeps it, ``None`` clears it.
    horizontal: Optional[HorizontalAlign]
    #: The vertical alignment; omitted keeps it, ``None`` clears it.
    vertical: Optional[VerticalAlign]
    #: Whether text wraps within the cell; omitted keeps it, ``None`` clears it.
    wrap_text: Optional[bool]
    #: Whether text shrinks to fit the cell width; omitted keeps it, ``None`` clears it.
    shrink_to_fit: Optional[bool]
    #: The indent level, 0 to 255; omitted keeps it, ``None`` clears it.
    indent: Optional[int]
    #: The text rotation in degrees, 0 to 180, or 255 for vertical text, or 181 to 254 when every cell of the
    #: range already holds it; omitted keeps it, ``None`` clears it.
    text_rotation: Optional[int]
    #: The text reading order; omitted keeps it, ``None`` clears it.
    reading_order: Optional[ReadingOrder]
    #: Whether the last line is justified; effective with distributed horizontal alignment. Omitted keeps it,
    #: ``None`` clears it.
    justify_last_line: Optional[bool]
    #: The signed indent relative to the parent style; omitted keeps it, ``None`` clears it.
    relative_indent: Optional[int]


class CellProtectionPatch(TypedDict, total=False):
    """The protection keys of :meth:`Sheet.update_cell_format`; ``None`` clears a key."""

    #: Whether cells are locked once the sheet is protected; omitted keeps it, ``None`` clears it.
    locked: Optional[bool]
    #: Whether the formula is hidden once the sheet is protected; omitted keeps it, ``None`` clears it.
    hidden: Optional[bool]


@dataclass(frozen=True)
class Dxf:
    """A differential format (``<dxf>``), the formatting a conditional format or table style applies.

    The record :meth:`WorkbookOoxml.get_dxf` returns.
    """

    #: The font part; ``None`` when the format sets none.
    font: Optional[Font] = None
    #: The fill part; ``None`` when the format sets none.
    fill: Optional[Fill] = None
    #: The border part; ``None`` when the format sets none.
    border: Optional[Border] = None
    #: The number format code; ``None`` when the format sets none, as :meth:`WorkbookOoxml.get_number_format` reads it.
    #: The format's id is assigned on save.
    number_format: Optional[str] = None
    #: The alignment part; ``None`` when the format has no ``<alignment>`` element.
    alignment: Optional[Alignment] = None
    #: The protection part; ``None`` when the format has no ``<protection>`` element.
    protection: Optional[CellProtection] = None


@dataclass
class DxfInput:
    """The differential format :meth:`WorkbookOoxml.add_dxf` takes; the parts and defaults of :class:`Dxf`."""

    #: The font part; omitted or ``None`` is not set.
    font: Optional[Font] = None
    #: The fill part; omitted or ``None`` is not set.
    fill: Optional[Fill] = None
    #: The border part; omitted or ``None`` is not set.
    border: Optional[Border] = None
    #: A number format code, read as :meth:`WorkbookOoxml.add_number_format` reads it; omitted or ``None`` is not
    #: set. The format's id is assigned on save.
    number_format: Optional[str] = None
    #: The alignment part; omitted or ``None`` writes no ``<alignment>`` element, ``Alignment()`` an empty one.
    alignment: Optional[Alignment] = None
    #: The protection part; omitted or ``None`` writes no ``<protection>`` element, ``CellProtection()`` an empty one.
    protection: Optional[CellProtection] = None


@dataclass(frozen=True)
class NumberFormat:
    """One declared number format: its id and format code (:meth:`WorkbookOoxml.list_number_formats`)."""

    #: The number format id.
    num_fmt_id: int
    #: The number format code, as :meth:`WorkbookOoxml.get_number_format` reads it.
    number_format: str


@dataclass(frozen=True)
class CellStyle:
    """A named cell style (``<cellStyle>`` entry); ``style_xf_index`` is its ``<cellStyleXfs>`` entry.

    As an input, a field given as ``None`` takes its default.
    """

    #: The display name of the style.
    name: str
    #: Index into the ``<cellStyleXfs>`` table of the format the style applies.
    style_xf_index: int = 0
    #: The built-in style ordinal (0..53, or a higher one a file stores); ``None`` for a custom style.
    builtin_id: Optional[int] = None
    #: The outline level (0..6) of the RowLevel_n / ColLevel_n styles; 0 for other styles, unless a file stores
    #: another.
    outline_level: int = 0
    #: Whether the style is hidden from the style gallery.
    hidden: bool = False
    #: Whether this is a built-in style the workbook has changed;
    #: :meth:`WorkbookOoxml.set_cell_style_xf` sets it on every built-in style naming the edited slot.
    custom_builtin: bool = False


@dataclass(frozen=True)
class ThemeFonts:
    """The theme's major (heading) and minor (body) typefaces."""

    #: The Latin typeface of the major (heading) font set.
    major_latin: str
    #: The East Asian typeface of the major (heading) font set: the ``a:ea`` face, else the Jpan script face.
    major_east_asian: str
    #: The Latin typeface of the minor (body) font set.
    minor_latin: str
    #: The East Asian typeface of the minor (body) font set: the ``a:ea`` face, else the Jpan script face.
    minor_east_asian: str


@dataclass(frozen=True)
class ThemeScriptFont:
    """One ``a:font`` entry of the major (``FontScheme.MAJOR``, heading) or minor (``FontScheme.MINOR``, body) theme font set."""

    #: The font set the face belongs to: major (heading) or minor (body).
    scheme: FontScheme
    #: The ISO 15924 script code, such as Jpan.
    script: str
    #: The typeface used for the script.
    typeface: str


@dataclass(frozen=True)
class ThemeColors:
    """The theme's 12 scheme colours as RGB :class:`Color` values in ``a:clrScheme`` order."""

    #: Where the theme came from: the theme part, or the default theme when the part is absent or unparseable.
    source: ThemeSource
    #: The 12 scheme colours, each an RGB colour with alpha FF, in ``a:clrScheme`` order: dk1, lt1, dk2, lt2, accent1 to
    #: accent6, hlink, folHlink. This is not the order of a colour's theme index, which swaps the first two pairs (0 =
    #: lt1, 1 = dk1, 2 = lt2, 3 = dk2).
    colors: List[Color]


@dataclass
class ThemeColorsInput:
    """The 12 scheme colours :meth:`Workbook.set_theme_colors` writes, in ``a:clrScheme`` order. A
    :class:`ThemeColors` read back is accepted in its place; its ``source`` is ignored.
    """

    #: The 12 scheme colours in ``a:clrScheme`` order: dk1, lt1, dk2, lt2, accent1 to accent6, hlink, folHlink. Each is
    #: an RGB colour (:data:`ColorInput`); its alpha is ignored.
    colors: Sequence[ColorInput]


@dataclass(frozen=True)
class ResolvedColor:
    """A colour resolved to ``0xAARRGGBB`` and how it was resolved."""

    #: The resolved colour as 0xAARRGGBB.
    argb: int
    #: How the colour was obtained (exact, default theme, out-of-range index, unparseable theme or automatic).
    resolution: ColorResolution


@dataclass(frozen=True)
class EffectiveProtection:
    """The protection of an effective style: the flags a cell has once its XF is resolved."""

    #: ``True`` when the cell is locked once its sheet is protected.
    locked: bool
    #: ``True`` when the cell's formula is hidden once its sheet is protected.
    hidden: bool


@dataclass(frozen=True)
class EffectiveBorders:
    """The resolved colour of each border of an effective style; ``diagonal`` is the diagonal border."""

    #: The resolved colour of the left border.
    left: ResolvedColor
    #: The resolved colour of the right border.
    right: ResolvedColor
    #: The resolved colour of the top border.
    top: ResolvedColor
    #: The resolved colour of the bottom border.
    bottom: ResolvedColor
    #: The resolved colour of the diagonal border.
    diagonal: ResolvedColor


@dataclass(frozen=True)
class EffectiveStyle:
    """The formatting a cell shows, read from its selected xf record."""

    #: The index of the selected cell format record.
    xf_index: int
    #: The level that supplied the format record, an ``EffectiveStyleSource`` value.
    source: EffectiveStyleSource
    #: The index into the font table.
    font_index: int
    #: The index into the fill table.
    fill_index: int
    #: The index into the border table.
    border_index: int
    #: The resolved font color.
    font_color: ResolvedColor
    #: The resolved foreground (pattern) color of the fill.
    fill_foreground: ResolvedColor
    #: The resolved background color of the fill.
    fill_background: ResolvedColor
    #: The resolved color of each border.
    borders: EffectiveBorders
    #: The cell protection flags.
    protection: EffectiveProtection
    #: The number format code, as :meth:`WorkbookOoxml.get_number_format` reads it.
    number_format: str
