"""The records of a sheet's settings: protection, view, row and column layout, selection, pagination, breaks, page
setup, print options and header/footer.

Each is a ``Sheet`` read-back or the input its setter takes. Workbook-scoped settings stay in ``_workbook`` beside
``Workbook``. ``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, Union

from ._coordinates import CellAddress, CellRect
from ._enums import PageOrder, PageOrientation, SheetViewMode, WidthPlatform, _enum


@dataclass(frozen=True)
class ProtectedRange:
    """A sheet ``<protectedRange>`` covering the rectangles of ``ranges``."""

    #: The range's name, unique among the sheet's protected ranges except in a loaded file that repeats one.
    name: str
    #: The rectangles the protected range covers.
    ranges: Union[Sequence[Union[CellRect, str]], str]
    #: The legacy 16-bit password hash, as the hex text Excel writes; ``None`` when absent.
    legacy_password_hash: Optional[str] = None
    #: The name of the hash algorithm that produced ``hash_value``; ``None`` when absent.
    algorithm_name: Optional[str] = None
    #: The password hash, stored as given; ``None`` when absent.
    hash_value: Optional[str] = None
    #: The salt the password hash was computed with, stored as given; ``None`` when absent.
    salt_value: Optional[str] = None
    #: The number of hash iterations; 0 when absent.
    spin_count: int = 0
    #: The security descriptor (SDDL text) naming who may edit the range without a password, in the spelling Excel
    #: saves, which need not be the spelling it was given; ``None`` when absent, including when Excel drops it.
    security_descriptor: Optional[str] = None


@dataclass
class ProtectedRangeInput:
    """A protected range :meth:`Sheet.add_protected_range` adds. A :class:`ProtectedRange` read back is
    accepted in its place.
    """

    #: The range's name; it must be non-empty and unused by the sheet's other protected ranges.
    name: str
    #: The rectangles the range covers: a sequence of ``CellRect``s and A1 ranges, or one A1 string; at least one is
    #: required.
    ranges: Union[Sequence[Union[CellRect, str]], str]
    #: The legacy 16-bit password hash, as the hex text Excel writes; omitted or ``None`` is absent.
    legacy_password_hash: Optional[str] = None
    #: The name of the hash algorithm that produced ``hash_value``; omitted or ``None`` is absent.
    algorithm_name: Optional[str] = None
    #: The password hash, stored as given; omitted or ``None`` is absent.
    hash_value: Optional[str] = None
    #: The salt the password hash was computed with, stored as given; omitted or ``None`` is absent.
    salt_value: Optional[str] = None
    #: The number of hash iterations; omitted or ``None`` is 0, which is absent.
    spin_count: int = 0
    #: The security descriptor (SDDL text) naming who may edit the range without a password; omitted or ``None`` is
    #: absent. A form Excel encodes is stored in Excel's spelling (aliases upper-cased, sections in owner, group,
    #: DACL order, rights as tokens, a lone object ACE dropped) and saves to ``.xlsb``. A descriptor Excel drops (one
    #: naming a domain-relative SID alias such as ``DA`` or an unknown SID alias, or text with no upper-case letter)
    #: is not stored and the range is kept. Any other SDDL text is kept as given and fails the ``.xlsb`` save with
    #: ``StatusCode.IO_FEATURE_NOT_WRITABLE``.
    security_descriptor: Optional[str] = None


@dataclass(frozen=True)
class ChartsheetProtection:
    """The protection a chartsheet's part states (:meth:`Sheet.get_chartsheet_protection`).

    :meth:`Sheet.set_chartsheet_protection` takes it back. An ``.xlsx`` part states one when it has a
    ``<sheetProtection>``, even a bare one; an ``.xlsb`` part when its stored flags are not all zero or it carries a
    hash, so a bare element read from ``.xlsx`` reads ``None`` after an ``.xlsb`` save. The values are those the part
    stores. A text field the part does not state is ``None``.
    """

    #: The name of the hash algorithm that produced ``hash_value``; ``None`` when the part states none.
    algorithm_name: Optional[str] = None
    #: The password hash as base64 text, as stored; ``None`` when the part states none.
    hash_value: Optional[str] = None
    #: The salt the password hash was computed with, as base64 text, as stored; ``None`` when the part states none.
    salt_value: Optional[str] = None
    #: The number of hash iterations; 0 when the part states none.
    spin_count: int = 0
    #: The legacy 16-bit password hash as four hex digits; ``None`` when the part states none.
    legacy_password_hash: Optional[str] = None
    #: ``True`` when users may edit the chart sheet's content; ``False`` when the protection locks it.
    allow_edit_content: bool = False
    #: ``True`` when users may edit the chart sheet's objects; ``False`` when the protection locks them.
    allow_edit_objects: bool = False


@dataclass
class ChartsheetProtectionInput:
    """The protection :meth:`Sheet.set_chartsheet_protection` applies; the fields and defaults of
    :class:`ChartsheetProtection`, whose default ``False`` flags are those of Excel's Protect Chart dialog.
    """

    #: The name of the hash algorithm that produced ``hash_value``; omitted or ``None`` is absent.
    algorithm_name: Optional[str] = None
    #: The password hash, stored as given; omitted or ``None`` is absent.
    hash_value: Optional[str] = None
    #: The salt the password hash was computed with, stored as given; omitted or ``None`` is absent.
    salt_value: Optional[str] = None
    #: The number of hash iterations; omitted or ``None`` is 0, which is absent.
    spin_count: int = 0
    #: The legacy 16-bit password hash, as the hex text Excel writes; omitted or ``None`` is absent.
    legacy_password_hash: Optional[str] = None
    #: ``True`` when users may edit the chart sheet's content; omitted or ``None`` is ``False``.
    allow_edit_content: bool = False
    #: ``True`` when users may edit the chart sheet's objects; omitted or ``None`` is ``False``.
    allow_edit_objects: bool = False


@dataclass(frozen=True)
class SheetProtection:
    """The protection of a protected sheet (:meth:`Sheet.get_sheet_protection`).

    Each ``allow_*`` flag permits one action on the protected sheet. The
    defaults are those of Excel's Protect Sheet dialog: selecting locked and
    unlocked cells is allowed, every other action is not. A text field the
    sheet does not state is ``None``.
    """

    #: The name of the hash algorithm that produced ``hash_value``; ``None`` when the sheet states none.
    algorithm_name: Optional[str] = None
    #: The password hash, stored as given; ``None`` when the sheet states none.
    hash_value: Optional[str] = None
    #: The salt the password hash was computed with, stored as given; ``None`` when the sheet states none.
    salt_value: Optional[str] = None
    #: The number of hash iterations; 0 when the sheet states none.
    spin_count: int = 0
    #: The legacy 16-bit password hash, as the hex text Excel writes; ``None`` when the sheet states none.
    legacy_password_hash: Optional[str] = None
    #: ``True`` when users may edit objects (shapes, charts, pictures) on the protected sheet; Excel's default
    #: ``False``.
    allow_edit_objects: bool = False
    #: ``True`` when users may edit scenarios on the protected sheet; Excel's default ``False``.
    allow_edit_scenarios: bool = False
    #: ``True`` when users may format cells on the protected sheet; Excel's default ``False``.
    allow_format_cells: bool = False
    #: ``True`` when users may format columns on the protected sheet; Excel's default ``False``.
    allow_format_columns: bool = False
    #: ``True`` when users may format rows on the protected sheet; Excel's default ``False``.
    allow_format_rows: bool = False
    #: ``True`` when users may insert columns on the protected sheet; Excel's default ``False``.
    allow_insert_columns: bool = False
    #: ``True`` when users may insert rows on the protected sheet; Excel's default ``False``.
    allow_insert_rows: bool = False
    #: ``True`` when users may insert hyperlinks on the protected sheet; Excel's default ``False``.
    allow_insert_hyperlinks: bool = False
    #: ``True`` when users may delete columns on the protected sheet; Excel's default ``False``.
    allow_delete_columns: bool = False
    #: ``True`` when users may delete rows on the protected sheet; Excel's default ``False``.
    allow_delete_rows: bool = False
    #: ``True`` when users may select locked cells on the protected sheet; Excel's default ``True``.
    allow_select_locked_cells: bool = True
    #: ``True`` when users may select unlocked cells on the protected sheet; Excel's default ``True``.
    allow_select_unlocked_cells: bool = True
    #: ``True`` when users may sort on the protected sheet; Excel's default ``False``.
    allow_sort: bool = False
    #: ``True`` when users may use AutoFilter on the protected sheet; Excel's default ``False``.
    allow_auto_filter: bool = False
    #: ``True`` when users may use PivotTables on the protected sheet; Excel's default ``False``.
    allow_pivot_tables: bool = False


@dataclass
class SheetProtectionInput:
    """The protection :meth:`Sheet.set_sheet_protection` applies; the fields and defaults of :class:`SheetProtection`."""

    #: The name of the hash algorithm that produced ``hash_value``; omitted or ``None`` is absent.
    algorithm_name: Optional[str] = None
    #: The password hash, stored as given; omitted or ``None`` is absent.
    hash_value: Optional[str] = None
    #: The salt the password hash was computed with, stored as given; omitted or ``None`` is absent.
    salt_value: Optional[str] = None
    #: The number of hash iterations; omitted or ``None`` is 0, which is absent.
    spin_count: int = 0
    #: The legacy 16-bit password hash, as the hex text Excel writes; omitted or ``None`` is absent.
    legacy_password_hash: Optional[str] = None
    #: ``True`` when users may edit objects (shapes, charts, pictures) on the protected sheet; omitted or ``None`` is ``False``.
    allow_edit_objects: bool = False
    #: ``True`` when users may edit scenarios on the protected sheet; omitted or ``None`` is ``False``.
    allow_edit_scenarios: bool = False
    #: ``True`` when users may format cells on the protected sheet; omitted or ``None`` is ``False``.
    allow_format_cells: bool = False
    #: ``True`` when users may format columns on the protected sheet; omitted or ``None`` is ``False``.
    allow_format_columns: bool = False
    #: ``True`` when users may format rows on the protected sheet; omitted or ``None`` is ``False``.
    allow_format_rows: bool = False
    #: ``True`` when users may insert columns on the protected sheet; omitted or ``None`` is ``False``.
    allow_insert_columns: bool = False
    #: ``True`` when users may insert rows on the protected sheet; omitted or ``None`` is ``False``.
    allow_insert_rows: bool = False
    #: ``True`` when users may insert hyperlinks on the protected sheet; omitted or ``None`` is ``False``.
    allow_insert_hyperlinks: bool = False
    #: ``True`` when users may delete columns on the protected sheet; omitted or ``None`` is ``False``.
    allow_delete_columns: bool = False
    #: ``True`` when users may delete rows on the protected sheet; omitted or ``None`` is ``False``.
    allow_delete_rows: bool = False
    #: ``True`` when users may select locked cells on the protected sheet; omitted or ``None`` is ``True``.
    allow_select_locked_cells: bool = True
    #: ``True`` when users may select unlocked cells on the protected sheet; omitted or ``None`` is ``True``.
    allow_select_unlocked_cells: bool = True
    #: ``True`` when users may sort on the protected sheet; omitted or ``None`` is ``False``.
    allow_sort: bool = False
    #: ``True`` when users may use AutoFilter on the protected sheet; omitted or ``None`` is ``False``.
    allow_auto_filter: bool = False
    #: ``True`` when users may use PivotTables on the protected sheet; omitted or ``None`` is ``False``.
    allow_pivot_tables: bool = False


@dataclass(frozen=True)
class SheetView:
    """Per-sheet view: zoom, frozen-pane counts, and the display / orientation flags mirrored from OOXML
    ``<sheetView>``. A sheet's visibility is :meth:`Sheet.get_visibility`.
    """

    #: The zoom as a percentage, 10 to 400; 100 is 100%.
    zoom_pct: int
    #: The number of frozen rows at the top; 0 means no frozen rows.
    freeze_rows: int
    #: The number of frozen columns at the left; 0 means no frozen columns.
    freeze_cols: int
    #: ``True`` when the cell gridlines are shown; the default is ``True``.
    show_grid_lines: bool = True
    #: ``True`` when the row and column headers are shown; the default is ``True``.
    show_row_column_headers: bool = True
    #: ``True`` when cells holding zero show the 0; the default is ``True``.
    show_zeros: bool = True
    #: ``True`` when the sheet is laid out right to left; the default is ``False``.
    right_to_left: bool = False
    #: ``True`` when the sheet's tab is selected: ``False`` when a loaded file leaves it unset and on an added sheet,
    #: ``True`` on the first sheet of a new workbook. Plain metadata: it does not by itself make the sheet the active one.
    tab_selected: bool = False
    #: The view mode (normal, page break preview or page layout); the normal view when the attribute is absent.
    view_mode: SheetViewMode = SheetViewMode.NORMAL
    #: The scroll origin of the sheet view (the first visible cell, ``topLeftCell``); A1 by default.
    top_left: CellAddress = field(default_factory=lambda: CellAddress(0, 0))
    #: The first visible cell of a frozen or split view's lower-right pane (``<pane topLeftCell>``): the first cell past
    #: the frozen rows and columns until a host scrolls it. A1 without panes.
    pane_top_left: CellAddress = field(default_factory=lambda: CellAddress(0, 0))
    #: The horizontal position of an unfrozen split in twips; 0 means no split on that axis, and it is always 0 while
    #: the view is frozen.
    split_x_twips: float = 0.0
    #: The vertical position of an unfrozen split in twips; 0 means no split on that axis, and it is always 0 while the
    #: view is frozen.
    split_y_twips: float = 0.0
    #: ``True`` when cells show their formula text instead of the value; the default is ``False``.
    show_formulas: bool = False
    #: ``True`` when the outline gutter's group symbols are shown; the default is ``True``.
    show_outline_symbols: bool = True
    #: ``True`` when a chartsheet's chart is sized to the window (``zoomToFit``); always ``False`` on a worksheet.
    #: Read-only: setting a chartsheet's ``zoom_pct`` to a new value ends it.
    zoom_to_fit: bool = False


@dataclass(frozen=True)
class ColumnLayout:
    """A per-column-range layout override (inclusive ``[first, last]``).

    The column XF is read through :meth:`SheetOoxml.get_column_xf_index`.
    """

    #: 0-based index of the first column of the span.
    first: int
    #: 0-based index of the last column of the span, inclusive.
    last: int
    #: The explicit width in characters of the Normal font (raw presence or a non-zero legacy width); ``None`` when the
    #: span states none, and an explicit zero stays distinguishable from an absent width.
    width_chars: Optional[float]
    #: ``True`` when the columns of the span are hidden.
    hidden: bool
    #: The outline level of the span; 0 means not grouped.
    outline_level: int
    #: ``True`` when the outline group this span summarises is collapsed (the ``collapsed`` attribute).
    collapsed: bool = False


@dataclass(frozen=True)
class RowLayout:
    """A per-row layout override; the row XF is read through :meth:`SheetOoxml.get_row_xf_index`."""

    #: 0-based index of the row.
    row: int
    #: The stored height in points; ``None`` when the row stores none.
    height_pt: Optional[float]
    #: ``True`` when the row is hidden.
    hidden: bool
    #: The outline level of the row; 0 means not grouped.
    outline_level: int
    #: ``True`` when the height is an explicit override (``customHeight="1"``) rather than an auto height that Excel
    #: recomputes on its own. It may be ``True`` while ``height_pt`` is ``None`` (a row that states ``customHeight`` and
    #: no height); a save then writes the sheet's default row height.
    custom_height: bool = False
    #: ``True`` when the outline group this row summarises is collapsed (the ``collapsed`` attribute).
    collapsed: bool = False


@dataclass(frozen=True)
class SheetSelection:
    """The active pane's selection read back by ``get_selection``."""

    #: The active cell.
    active: CellAddress
    #: The selected ranges.
    ranges: List[CellRect] = field(default_factory=list)


@dataclass
class SheetSelectionInput:
    """A selection :meth:`Sheet.set_selection` writes. A :class:`SheetSelection` read back is accepted
    in its place.
    """

    #: The active cell, as a cell address or an A1 string.
    active: Union[CellAddress, str]
    #: The selected ranges, as rectangles or A1 strings, or one A1 string; empty, omitted or ``None`` selects the active
    #: cell alone.
    ranges: Union[Sequence[Union[CellRect, str]], str] = ()


@dataclass(frozen=True)
class Pagination:
    """Resolved physical pagination for one worksheet.

    The break lists hold the breaks in effect, ascending, each before the zero-based row or column a new
    physical page begins with.
    """

    #: The number of physical pages.
    page_count: int
    #: The sheet-scoped ``_xlnm.Print_Area``; empty when the sheet declares none, and not backfilled with the used
    #: range. Pagination still falls back to the used range in that case, so ``page_count`` can be non-zero while this
    #: is empty.
    print_area: List[CellRect]
    #: The row breaks in effect, ascending by ``row``.
    row_breaks: List["RowBreak"]
    #: The column breaks in effect, ascending by ``col``.
    column_breaks: List["ColumnBreak"]
    #: The paper the layout ran on, after the orientation swap. Its ``known`` is false when the profile's host does not
    #: lay out on the sheet's paper size code and a substitute was used.
    paper: "PaginationPaper"
    #: The page margins.
    margins: "PaginationMargins"
    #: The cell-body rectangle before print-title reservation, measured from the page's top-left corner.
    printable: "RectPt"
    #: The effective print scale as a percentage (100 is 100%).
    scale_pct: float
    #: The order in which pages are numbered over the print area, a ``PageOrder`` value.
    page_order: PageOrder
    #: The repeat rows and columns in effect; ``None`` when neither axis repeats.
    print_titles: Optional["PrintTitles"]
    #: The physical pages in print order.
    pages: List["PaginationPage"]

    def __post_init__(self) -> None:
        object.__setattr__(self, "page_order", _enum(PageOrder, self.page_order))


@dataclass(frozen=True)
class RectPt:
    """A rectangle in points."""

    #: The distance in points from the rectangle's origin to its left edge.
    x: float
    #: The distance in points from the rectangle's origin to its top edge.
    y: float
    #: The width in points.
    width_pt: float
    #: The height in points.
    height_pt: float


@dataclass(frozen=True)
class PaginationPaper:
    """The paper a sheet prints on, after the orientation swap."""

    #: The paper width in points, after the orientation swap.
    width_pt: float
    #: The paper height in points, after the orientation swap.
    height_pt: float
    #: ``True`` when the paper is laid out landscape.
    landscape: bool
    #: ``False`` when the profile's host does not lay out on the sheet's paper size code and a substitute was used:
    #: Letter under a Mac profile, A4 under a Windows one.
    known: bool


@dataclass(frozen=True)
class PaginationMargins:
    """Page margins in inches."""

    #: The left page margin in inches.
    left_in: float
    #: The right page margin in inches.
    right_in: float
    #: The top page margin in inches.
    top_in: float
    #: The bottom page margin in inches.
    bottom_in: float
    #: The distance in inches from the page top edge to the header band.
    header_in: float
    #: The distance in inches from the page bottom edge to the footer band.
    footer_in: float


@dataclass(frozen=True)
class Span:
    """A 0-based, inclusive run of rows or columns."""

    #: The 0-based first row or column.
    first: int
    #: The 0-based last row or column, inclusive.
    last: int


@dataclass(frozen=True)
class PrintTitles:
    """The rows and columns repeated on every printed page; ``None`` for an axis that repeats nothing."""

    #: The rows repeated at the top of every printed page; ``None`` when no rows repeat.
    rows: Optional[Span]
    #: The columns repeated at the left of every printed page; ``None`` when no columns repeat.
    columns: Optional[Span]


@dataclass
class PrintTitlesInput:
    """The print titles :meth:`Sheet.set_print_titles` writes. A :class:`PrintTitles` read back is accepted
    in its place.
    """

    #: The rows to repeat: a span, a row span string (such as ``'3'`` or ``'1:2'``), or ``None`` for no repeat.
    rows: Union[Span, str, None]
    #: The columns to repeat: a span, a column span string (such as ``'B'`` or ``'A:B'``), or ``None`` for no repeat.
    columns: Union[Span, str, None]


@dataclass(frozen=True)
class PaginationPage:
    """One physical page: the cell block it carries and where it sits."""

    #: 0-based index of the print area this page belongs to (0 for the used-range fallback).
    area_index: int
    #: The cell block the page carries.
    range: CellRect
    #: Horizontal position in points of the cell block's left edge on the paper.
    origin_x_pt: float
    #: Vertical position in points of the cell block's top edge on the paper.
    origin_y_pt: float
    #: Scaled width in points of the page's cell block, repeated title columns excluded.
    width_pt: float
    #: Scaled height in points of the page's cell block, repeated title rows excluded.
    height_pt: float


@dataclass(frozen=True)
class SheetFormatDefaults:
    """Sheet default column / row metrics (``<sheetFormatPr>``).

    ``Sheet.update_format_defaults`` takes these fields as keyword arguments: ``None`` clears the stored value
    and :data:`UNCHANGED` (the default) keeps it. The ``effective_*`` fields are ignored when setting.
    """

    #: The stored default column width in characters, column padding included; ``None`` when the sheet stores none.
    default_column_width_chars: Optional[float] = None
    #: The stored default row height in points; ``None`` when the sheet stores none. An update that sets it without
    #: ``custom_height`` also sets ``custom_height`` to ``True``, and one that clears it sets ``custom_height`` to
    #: ``False``, as Excel stores a default row height the user chose.
    default_row_height_pt: Optional[float] = None
    #: The base column width in characters, from which Excel derives the default column width when none is stored;
    #: always present, the OOXML default is 8.
    base_column_width_chars: float = 8.0
    #: Stored width in characters the sheet lays columns out with: the stated default column width when set, else the
    #: width Excel derives from the base column width and the Normal font (Windows, Calibri 11, base 8: 9.140625, shown
    #: as 8.43; Mac, Calibri 11, base 10: 10.83203125, shown as 10). Under a Mac profile a sheet that stores no default
    #: row height (no ``<sheetFormatPr>``) derives it from base 10, although ``base_column_width_chars`` still reads 8.
    #: Read-only.
    effective_default_column_width_chars: float = 0.0
    #: Points the sheet lays rows out with on screen: the stated default row height when set, else the Normal font's row
    #: height on the profile's host (Windows Calibri 11: 15). On a Mac profile a stated height without ``custom_height``
    #: gives way to the Normal font's when that font is measured. 0 when the sheet hides rows by default. Read-only.
    effective_default_row_height_pt: float = 0.0
    #: Points a row with no height of its own takes when it is shown: the figure ``effective_default_row_height_pt``
    #: reads on a sheet that does not hide rows by default, whatever ``zero_height`` says. Read-only.
    effective_visible_row_height_pt: float = 0.0
    #: ``True`` when ``default_row_height_pt`` is an explicit override that stays as written, rather than a cached
    #: figure Excel recomputes from the Normal font; ``None`` keeps the stored flag when setting, unless the same
    #: update sets or clears ``default_row_height_pt``.
    custom_height: Optional[bool] = None
    #: ``True`` when rows are hidden by default unless they say otherwise; ``None`` keeps the stored flag when setting.
    zero_height: Optional[bool] = None


@dataclass(frozen=True)
class WidthModel:
    """Column-width conversion model for the workbook's Normal font.

    A width of ``chars`` characters is ``chars * points_per_char + padding_pt``; stored widths go through
    ``convert_column_chars_to_pt``, which snaps to whole screen pixels (whole points under a Mac profile, where a pixel
    is a point).
    """

    #: The points added per displayed character.
    points_per_char: float
    #: The constant padding in points.
    padding_pt: float
    #: The point size of the Normal font.
    normal_font_size_pt: float
    #: ``False`` when the Normal font is not a measured column-width calibration point of the platform and that
    #: platform's Calibri 11 figure was extrapolated.
    calibrated: bool
    #: The name of the Normal font the metrics were looked up for. Under a Mac profile a Normal font that follows the
    #: theme reports the theme's font.
    normal_font_name: str
    #: The ``WidthPlatform`` whose metrics the model uses. ``PRINT`` mode always reports Windows.
    platform: WidthPlatform

    def __post_init__(self) -> None:
        object.__setattr__(self, "platform", _enum(WidthPlatform, self.platform))


@dataclass(frozen=True)
class RowBreak:
    """One row break (``<rowBreaks><brk>``).

    The break covers the columns ``first..last`` (OOXML ``min`` / ``max``). As the argument of
    :meth:`Sheet.set_row_break`, ``row`` is ignored and ``first == last == 0``
    covers the whole row.
    """

    #: 0-based row the break sits before.
    row: int
    #: The first column the break covers (OOXML ``min``).
    first: int = 0
    #: The last column the break covers (OOXML ``max``).
    last: int = 0
    #: ``True`` for a break a user placed, ``False`` for one Excel computed.
    manual: bool = True


@dataclass
class PageBreakInput:
    """The break :meth:`Sheet.set_row_break` / :meth:`Sheet.set_column_break` write.

    It covers the cross-axis span ``first..last``; ``first == last == 0`` covers the whole row or column.
    A field given as ``None`` takes its default.
    """

    #: The first row or column the break covers on the perpendicular axis; 0 together with ``last`` covers the whole row
    #: or column.
    first: int = 0
    #: The last row or column the break covers on the perpendicular axis; 0 together with ``first`` covers the whole row
    #: or column.
    last: int = 0
    #: ``True`` for a break a user placed, ``False`` for one Excel would compute; defaults to ``True``.
    manual: bool = True


@dataclass(frozen=True)
class ColumnBreak:
    """One column break (``<colBreaks><brk>``), covering the rows ``first..last``.

    ``manual`` and the argument form of :meth:`Sheet.set_column_break` are as in :class:`RowBreak`.
    """

    #: 0-based column the break sits before.
    col: int
    #: The first row the break covers (OOXML ``min``).
    first: int = 0
    #: The last row the break covers (OOXML ``max``).
    last: int = 0
    #: ``True`` for a break a user placed, ``False`` for one Excel computed.
    manual: bool = True


@dataclass(frozen=True)
class PageSetup:
    """Effective ``<pageSetup>`` values, with per-attribute presence.

    Every value field carries the setting in force. The ``*_stated`` flags
    say whether the XML actually declares it, which is the only way to tell
    ``scale="100"`` from an absent attribute that defaults to 100.

    ``fit_to_page`` lives in ``<sheetPr><pageSetUpPr>`` rather than
    ``<pageSetup>``; it is reported here because callers reason about it as
    part of one page-setup decision.
    """

    #: The stated page orientation; ``None`` when the file states none. Such a sheet prints portrait, except a
    #: chartsheet with no ``<pageSetup>``, which prints landscape.
    orientation: Optional[PageOrientation]
    #: The OOXML paperSize code; an open set, so unknown codes round-trip. When ``paper_size_stated`` is ``True`` it is
    #: the stated code; when ``False`` it is the default: the locale's paper for a worksheet with no ``<pageSetup>`` and
    #: for a chartsheet, 1 (Letter) otherwise. A chartsheet prints on its locale's paper whatever it states. A code the
    #: profile's host does not lay out on prints on Letter under a Mac profile and on A4 under a Windows one.
    paper_size: int
    #: The print scale as a percentage, 10 to 400; 100 when the attribute is absent.
    scale_pct: int
    #: The number of pages across the fit-to-page mode targets.
    fit_to_width: int
    #: The number of pages down the fit-to-page mode targets.
    fit_to_height: int
    #: ``True`` when the fit-to-page mode is selected; read from ``<sheetPr><pageSetUpPr>``, not ``<pageSetup>``.
    fit_to_page: bool
    #: ``True`` when the XML states ``paper_size``; ``False`` means it reads a default.
    paper_size_stated: bool
    #: ``True`` when the XML states ``scale_pct``; ``False`` means it reads a default.
    scale_pct_stated: bool
    #: ``True`` when the XML states ``fit_to_width``; ``False`` means it reads a default.
    fit_to_width_stated: bool
    #: ``True`` when the XML states ``fit_to_height``; ``False`` means it reads a default.
    fit_to_height_stated: bool
    #: ``True`` when the XML states ``fit_to_page``; ``False`` means it reads a default.
    fit_to_page_stated: bool


@dataclass(frozen=True)
class PageMargins:
    """Effective ``<pageMargins>`` values in inches, with presence flags."""

    #: The left margin in inches.
    left_in: float
    #: The right margin in inches.
    right_in: float
    #: The top margin in inches.
    top_in: float
    #: The bottom margin in inches.
    bottom_in: float
    #: The distance in inches from the top edge of the paper to the header.
    header_in: float
    #: The distance in inches from the bottom edge of the paper to the footer.
    footer_in: float
    #: ``True`` when the XML states ``left_in``; ``False`` means it reads a default.
    left_in_stated: bool
    #: ``True`` when the XML states ``right_in``; ``False`` means it reads a default.
    right_in_stated: bool
    #: ``True`` when the XML states ``top_in``; ``False`` means it reads a default.
    top_in_stated: bool
    #: ``True`` when the XML states ``bottom_in``; ``False`` means it reads a default.
    bottom_in_stated: bool
    #: ``True`` when the XML states ``header_in``; ``False`` means it reads a default.
    header_in_stated: bool
    #: ``True`` when the XML states ``footer_in``; ``False`` means it reads a default.
    footer_in_stated: bool


@dataclass(frozen=True)
class PrintOptions:
    """Effective ``<printOptions>`` values; an attribute the sheet does not state reads false with its flag false."""

    #: ``True`` when the cell gridlines are printed.
    grid_lines: bool
    #: ``True`` when the row and column headings are printed.
    headings: bool
    #: ``True`` when the print area is centered horizontally on the page.
    horizontal_centered: bool
    #: ``True`` when the print area is centered vertically on the page.
    vertical_centered: bool
    #: ``True`` when the XML states ``grid_lines``; ``False`` means it reads a default.
    grid_lines_stated: bool
    #: ``True`` when the XML states ``headings``; ``False`` means it reads a default.
    headings_stated: bool
    #: ``True`` when the XML states ``horizontal_centered``; ``False`` means it reads a default.
    horizontal_centered_stated: bool
    #: ``True`` when the XML states ``vertical_centered``; ``False`` means it reads a default.
    vertical_centered_stated: bool


@dataclass(frozen=True)
class HeaderFooter:
    """Effective ``<headerFooter>`` values.

    A section the sheet does not have is ``None``; the text is decoded as
    :meth:`Sheet.update_header_footer` takes it. A flag the sheet does not state
    reads its schema default with its ``*_stated`` flag false.
    """

    #: The decoded text of the header of odd pages (every page unless ``different_odd_even`` or ``different_first``
    #: apply); ``None`` when the sheet has no such section.
    odd_header: Optional[str]
    #: The decoded text of the footer of odd pages (every page unless ``different_odd_even`` or ``different_first``
    #: apply); ``None`` when the sheet has no such section.
    odd_footer: Optional[str]
    #: The decoded text of the header of even pages, used when ``different_odd_even`` is set; ``None`` when the sheet
    #: has no such section.
    even_header: Optional[str]
    #: The decoded text of the footer of even pages, used when ``different_odd_even`` is set; ``None`` when the sheet
    #: has no such section.
    even_footer: Optional[str]
    #: The decoded text of the header of the first page, used when ``different_first`` is set; ``None`` when the sheet
    #: has no such section.
    first_header: Optional[str]
    #: The decoded text of the footer of the first page, used when ``different_first`` is set; ``None`` when the sheet
    #: has no such section.
    first_footer: Optional[str]
    #: ``True`` when odd and even pages use different headers and footers; reads ``False`` when unstated.
    different_odd_even: bool
    #: ``True`` when the first page uses its own header and footer; reads ``False`` when unstated.
    different_first: bool
    #: ``True`` when the header and footer scale with the document's print scale; reads ``True`` when unstated.
    scale_with_doc: bool
    #: ``True`` when the header and footer align with the page margins; reads ``True`` when unstated.
    align_with_margins: bool
    #: ``True`` when the XML states ``different_odd_even``; ``False`` means it reads a default.
    different_odd_even_stated: bool
    #: ``True`` when the XML states ``different_first``; ``False`` means it reads a default.
    different_first_stated: bool
    #: ``True`` when the XML states ``scale_with_doc``; ``False`` means it reads a default.
    scale_with_doc_stated: bool
    #: ``True`` when the XML states ``align_with_margins``; ``False`` means it reads a default.
    align_with_margins_stated: bool
