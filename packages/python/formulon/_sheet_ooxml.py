"""The :class:`SheetOoxml` handle layer: the OOXML-level operations of one sheet, :attr:`Sheet.ooxml`.

A handle module: ``_sheet`` imports it once ``Sheet`` exists, and it reads ``Sheet`` and the grid constants back
through its tail import, as the other handle modules do. ``_sheet`` re-exports each name.
"""

from __future__ import annotations

import builtins
import struct
from typing import Any, List, Mapping, Optional, Sequence, Tuple, Union, overload

from . import _structs as S
from ._c import LIB, FormulonError, _argument_message, _NoCopy, _require_bytes, _uint
from ._cell_records import XfCell
from ._coordinate_forms import _coordinate_form, _span_form
from ._coordinates import CellAddress, CellRect
from ._enums import ColorResolution, EffectiveStyleSource, _enum
from ._inputs import cell_rect
from ._marshal import _ArgScope, _check, _pack_cell_rect_at, _read_cstr_out
from ._status import StatusCode
from ._style_records import EffectiveBorders, EffectiveProtection, EffectiveStyle, ResolvedColor


def _grid_coordinate(value: int, name: str, last: int) -> int:
    """``value`` as a ``"coordinate"`` (:func:`_uint`) no greater than ``last``, for an argument checked before any
    engine call."""
    value = _uint(value, name, role="coordinate")
    if value > last:
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT,
            _argument_message(f"{name} {value}", "is outside the grid"),
            f"{name}={value}",
        )
    return value


class SheetOoxml(_NoCopy):
    """The OOXML-level layer of a sheet, :attr:`Sheet.ooxml`.

    The cell, row and column XF indices, the range-style remap that works on
    them, and the raw XML of the worksheet elements the typed setters cover.
    Most code uses :meth:`Sheet.update_cell_format`, which takes whole columns
    (``"B:B"``) and rows (``"3:3"``) too.
    """

    __slots__ = ("_sheet",)

    def __init__(self, *args: object, **kwargs: object) -> None:
        raise TypeError("obtain the OOXML layer from Sheet.ooxml")

    @classmethod
    def _new(cls, sheet: Sheet) -> "SheetOoxml":
        layer = object.__new__(cls)
        layer._sheet = sheet
        return layer

    def __repr__(self) -> str:
        return f"{self._sheet!r}.ooxml"

    def get_column_xf_index(self, col: Union[int, str]) -> Optional[int]:
        """The cell-style XF index column ``col`` carries (:meth:`set_column_xf_index`); ``None`` when it has none.

        ``col`` is a zero-based index or one A1 column such as ``"B"``.
        """
        col = _grid_coordinate(self._sheet._single_axis(col, "col"), "col", _LAST_COL)
        spans = self._sheet._layout_overrides(
            LIB.fm_sheet_get_column_layout_count, LIB.fm_sheet_get_column_layout_at, S.COLUMN_LAYOUT
        )
        for d in spans:
            if d["first"] <= col <= d["last"]:
                return d["xf_index"] if d["has_xf_index"] else None
        return None

    def get_row_xf_index(self, row: Union[int, str]) -> Optional[int]:
        """The cell-style XF index row ``row`` makes effective (:meth:`set_row_xf_index`); ``None`` when it has none.

        ``row`` is a zero-based index or one A1 row such as ``"3"``. After a save that writes this row as a row
        format of XF 0, this reports no format until the workbook is reloaded, although the saved file records
        XF 0.
        """
        row = _grid_coordinate(self._sheet._single_axis(row, "row"), "row", _LAST_ROW)
        rows = self._sheet._layout_overrides(
            LIB.fm_sheet_get_row_layout_count, LIB.fm_sheet_get_row_layout_at, S.ROW_LAYOUT
        )
        for d in rows:
            if d["row"] == row:
                return d["xf_index"] if d["has_xf_index"] else None
        return None

    def get_auto_filter_xml(self) -> Optional[str]:
        """OOXML fragment for round trips; normally use :meth:`Sheet.get_auto_filter`.

        Return the sheet's ``<autoFilter>`` element, or ``None`` without one.
        The fragment carries the filter-column criteria, sort state and
        extension payload verbatim, so a host can preserve definitions it
        does not interpret.
        """
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        return (
            _read_cstr_out(
                LIB.fm_sheet_get_auto_filter_xml,
                h,
                _uint(sheet, "sheet_index", role="sheet"),
            )
            or None
        )

    def set_auto_filter_xml(self, xml: Optional[str]) -> None:
        """OOXML fragment for round trips; normally use :meth:`Sheet.set_auto_filter`.

        Replace the sheet's ``<autoFilter>`` element; ``None`` removes the AutoFilter. The input must be a
        complete ``<autoFilter ...>`` fragment, so ``""`` is refused with ``InvalidArgumentError``;
        the engine preserves filter
        extensions verbatim rather than validating them in detail.

        Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in
        Excel's unprefixed spelling; a root in another namespace is refused with ``InvalidArgumentError``.
        The fragment is kept as a reader would load it; only :meth:`Sheet.set_auto_filter` refuses a
        filter Excel refuses to open.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        with _ArgScope() as scope:
            xml_ptr = scope.opt_cstr(xml, path="xml")
            _check(LIB.fm_sheet_set_auto_filter_xml(h, _uint(sheet, "sheet_index", role="sheet"), xml_ptr))

    def get_page_setup_xml(self) -> Optional[str]:
        """OOXML fragment for round trips; normally use :meth:`Sheet.get_page_setup`.

        Return the sheet's ``<pageSetup>`` element, or ``None`` without one.
        """
        return self._sheet._get_print_xml("fm_sheet_get_page_setup_xml")

    def set_page_setup_xml(self, xml: Optional[str]) -> None:
        """OOXML fragment for round trips; normally use :meth:`Sheet.update_page_setup`.

        Replace the sheet's ``<pageSetup>`` element; ``None`` removes it and ``""`` is
        refused with ``InvalidArgumentError``. ``fitToPage`` is not a ``<pageSetup>`` attribute but lives
        in ``<sheetPr>``. A fragment carrying ``r:id`` is rejected
        unless the sheet already has a printerSettings part, because the
        reference would otherwise dangle and Excel would repair the file.

        Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in
        Excel's unprefixed spelling; a root in another namespace is refused with ``InvalidArgumentError``.

        Raises:
          SecurityError: when the fragment is over 4 KiB.
        """
        self._sheet._set_print_xml("fm_sheet_set_page_setup_xml", xml)

    def get_page_margins_xml(self) -> Optional[str]:
        """OOXML fragment for round trips; normally use :meth:`Sheet.get_page_margins`.

        Return the sheet's ``<pageMargins>`` element, or ``None`` without one.
        """
        return self._sheet._get_print_xml("fm_sheet_get_page_margins_xml")

    def set_page_margins_xml(self, xml: Optional[str]) -> None:
        """OOXML fragment for round trips; normally use :meth:`Sheet.update_page_margins`.

        Replace the sheet's ``<pageMargins>`` element; ``None`` removes it and ``""`` is refused
        with ``InvalidArgumentError``.

        Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in
        Excel's unprefixed spelling; a root in another namespace is refused with ``InvalidArgumentError``.

        Raises:
          SecurityError: when the fragment is over 4 KiB.
        """
        self._sheet._set_print_xml("fm_sheet_set_page_margins_xml", xml)

    def get_print_options_xml(self) -> Optional[str]:
        """OOXML fragment for round trips; normally use :meth:`Sheet.get_print_options`.

        Return the sheet's ``<printOptions>`` element, or ``None`` without one.
        """
        return self._sheet._get_print_xml("fm_sheet_get_print_options_xml")

    def set_print_options_xml(self, xml: Optional[str]) -> None:
        """OOXML fragment for round trips; normally use :meth:`Sheet.update_print_options`.

        Replace the sheet's ``<printOptions>`` element; ``None`` removes it and ``""`` is refused
        with ``InvalidArgumentError``.

        Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in
        Excel's unprefixed spelling; a root in another namespace is refused with ``InvalidArgumentError``.

        Raises:
          SecurityError: when the fragment is over 4 KiB.
        """
        self._sheet._set_print_xml("fm_sheet_set_print_options_xml", xml)

    def get_header_footer_xml(self) -> Optional[str]:
        """OOXML fragment for round trips; normally use :meth:`Sheet.get_header_footer`.

        Return the sheet's ``<headerFooter>`` element, or ``None`` without one.
        """
        return self._sheet._get_print_xml("fm_sheet_get_header_footer_xml")

    def set_header_footer_xml(self, xml: Optional[str]) -> None:
        """OOXML fragment for round trips; normally use :meth:`Sheet.update_header_footer`.

        Replace the sheet's ``<headerFooter>`` element; ``None`` removes it and ``""`` is
        refused with ``InvalidArgumentError``. Header and footer codes are introduced by ``&``, which lives in XML
        element text and so must arrive escaped: Excel writes
        ``<oddHeader>&amp;C...</oddHeader>``. Pass decoded text to
        :meth:`Sheet.update_header_footer` instead to let the engine escape it.

        Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in
        Excel's unprefixed spelling; a root in another namespace is refused with ``InvalidArgumentError``.

        Raises:
          InvalidArgumentError: when a section's decoded text is over 255 UTF-16
            code units and differs from the held text.
          SecurityError: when the fragment is over 64 KiB.
        """
        self._sheet._set_print_xml("fm_sheet_set_header_footer_xml", xml)

    def get_sheet_pr_xml(self) -> Optional[str]:
        """OOXML fragment for round trips; normally use :meth:`Sheet.get_page_setup`, which reads its ``fitToPage``.

        Return the sheet's ``<sheetPr>`` element, or ``None`` without one. It
        also carries the tab colour and the VBA code name.
        """
        return self._sheet._get_print_xml("fm_sheet_get_sheet_pr_xml")

    def set_sheet_pr_xml(self, xml: Optional[str]) -> None:
        """OOXML fragment for round trips; normally use :meth:`Sheet.update_page_setup`, which writes its ``fitToPage``.

        Replace the sheet's ``<sheetPr>`` element; ``None`` removes it and ``""`` is refused
        with ``InvalidArgumentError``. On a chartsheet the ``published`` and
        ``codeName`` attributes and the ``tabColor`` child take effect; any other attribute or child is refused
        with ``InvalidArgumentError``, naming it.

        Elements under a prefix bound to the SpreadsheetML namespace are stored, and read back, in
        Excel's unprefixed spelling; a root in another namespace is refused with ``InvalidArgumentError``.

        Raises:
          SecurityError: when the fragment is over 8 KiB.
        """
        self._sheet._set_print_xml("fm_sheet_set_sheet_pr_xml", xml)

    @overload
    @_span_form
    def set_column_xf_index(self, first: int, last: int, xf_index: int) -> None: ...

    @overload
    def set_column_xf_index(self, span: str, xf_index: int) -> None: ...

    def set_column_xf_index(self, *args: Any, **kwargs: Any) -> None:
        """Set the cell-style XF on ``[first, last]``, keeping the other column attributes.

        Raises:
          IndexOutOfRangeError: when ``xf_index`` is not below the workbook's cell-XF count.
        """
        first, last, xf_index = self._sheet._span_args(
            "set_column_xf_index", args, kwargs, ("first", "last", "xf_index"), owner="SheetOoxml"
        )
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        _check(
            LIB.fm_sheet_set_column_xf_index(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(first, "first", role="coordinate"),
                _uint(last, "last", role="coordinate"),
                _uint(xf_index, "xf_index", role="position"),
            )
        )

    @overload
    @_span_form
    def reset_column_xf_index(self, first: int, last: int) -> None: ...

    @overload
    def reset_column_xf_index(self, span: str) -> None: ...

    def reset_column_xf_index(self, *args: Any, **kwargs: Any) -> None:
        """Remove the cell-style XF on ``[first, last]``, keeping the other column attributes."""
        first, last = self._sheet._span_args(
            "reset_column_xf_index", args, kwargs, ("first", "last"), owner="SheetOoxml"
        )
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        _check(
            LIB.fm_sheet_reset_column_xf_index(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(first, "first", role="coordinate"),
                _uint(last, "last", role="coordinate"),
            )
        )

    @overload
    @_span_form
    def set_row_xf_index(self, first: int, last: int, xf_index: int) -> None: ...

    @overload
    def set_row_xf_index(self, span: str, xf_index: int) -> None: ...

    def set_row_xf_index(self, *args: Any, **kwargs: Any) -> None:
        """Set the cell-style XF on the inclusive row span ``first..last``, keeping the other row attributes.

        Every row of the span gets an override. The span and ``xf_index`` are
        validated before anything changes.

        Raises:
          IndexOutOfRangeError: when ``xf_index`` is not below the workbook's cell-XF count.
        """
        first, last, xf_index = self._sheet._span_args(
            "set_row_xf_index", args, kwargs, ("first", "last", "xf_index"), owner="SheetOoxml"
        )
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        _check(
            LIB.fm_sheet_set_row_xf_index(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(first, "first", role="coordinate"),
                _uint(last, "last", role="coordinate"),
                _uint(xf_index, "xf_index", role="position"),
            )
        )

    @overload
    @_span_form
    def reset_row_xf_index(self, first: int, last: int) -> None: ...

    @overload
    def reset_row_xf_index(self, span: str) -> None: ...

    def reset_row_xf_index(self, *args: Any, **kwargs: Any) -> None:
        """Remove the cell-style XF on the inclusive row span ``first..last``, keeping the other row attributes."""
        first, last = self._sheet._span_args("reset_row_xf_index", args, kwargs, ("first", "last"), owner="SheetOoxml")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        _check(
            LIB.fm_sheet_reset_row_xf_index(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(first, "first", role="coordinate"),
                _uint(last, "last", role="coordinate"),
            )
        )

    @overload
    @_coordinate_form
    def get_effective_style(self, row: int, col: int) -> EffectiveStyle: ...

    @overload
    def get_effective_style(self, a1: str) -> EffectiveStyle: ...

    def get_effective_style(self, *args: Any, **kwargs: Any) -> EffectiveStyle:
        """Read the effective style of the cell at ``(row, col)``; the cell need not exist."""
        row, col = self._sheet._cell_args("get_effective_style", args, kwargs, (), owner="SheetOoxml")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.EFFECTIVE_STYLE)
            _check(
                LIB.fm_sheet_get_effective_style(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(row, "row", role="coordinate"),
                    _uint(col, "col", role="coordinate"),
                    ptr,
                )
            )
            d = S.EFFECTIVE_STYLE.unpack(LIB, ptr)
            offsets = S.EFFECTIVE_STYLE.offsets
            border_argb = struct.unpack("<5I", LIB.read_bytes(ptr + offsets["border_argb"][1], 20))
            border_res = struct.unpack("<5i", LIB.read_bytes(ptr + offsets["border_resolution"][1], 20))
            return EffectiveStyle(
                xf_index=d["xf_index"],
                source=_enum(EffectiveStyleSource, d["source"]),
                font_index=d["font_index"],
                fill_index=d["fill_index"],
                border_index=d["border_index"],
                font_color=ResolvedColor(d["font_argb"], _enum(ColorResolution, d["font_resolution"])),
                fill_foreground=ResolvedColor(
                    d["fill_foreground_argb"], _enum(ColorResolution, d["fill_foreground_resolution"])
                ),
                fill_background=ResolvedColor(
                    d["fill_background_argb"], _enum(ColorResolution, d["fill_background_resolution"])
                ),
                borders=EffectiveBorders(
                    *(ResolvedColor(a, _enum(ColorResolution, r)) for a, r in zip(border_argb, border_res))
                ),
                protection=EffectiveProtection(locked=bool(d["locked"]), hidden=bool(d["hidden"])),
                number_format=LIB.read_cstr(d["number_format"]),
            )

    def snapshot_range_xfs(self, range: Union[CellRect, str]) -> bytes:
        """Capture the style state of a selection as opaque bytes for :meth:`restore_range_xfs`.

        The capture holds the covered column styles (column selection), row
        styles (row selection), the XF and explicit mark of every cell with
        its own format, and the fonts inside each text formatted in parts.
        Take it before :meth:`remap_range_xfs` to be able to undo the edit.
        There is no cell ceiling on the capture or the restore.
        """
        rect = cell_rect(self._sheet._workbook, range, "range")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        with _ArgScope() as scope:
            rp = scope.struct(S.CELL_RECT)
            _pack_cell_rect_at(rp, rect, "range")
            bytes_ptr = scope.out_ptr()
            len_ptr = scope.out_ptr()
            data_ptr = 0
            try:
                _check(
                    LIB.fm_sheet_snapshot_range_xfs(
                        h,
                        _uint(sheet, "sheet_index", role="sheet"),
                        rp,
                        bytes_ptr,
                        len_ptr,
                    )
                )
                data_ptr = LIB.read_u32(bytes_ptr)
                return LIB.read_bytes(data_ptr, LIB.read_u32(len_ptr))
            finally:
                if data_ptr:
                    LIB.fm_buffer_destroy(data_ptr)

    def restore_range_xfs(self, bytes: Union[bytes, bytearray, memoryview]) -> None:
        """Put a :meth:`snapshot_range_xfs` capture back on the sheet.

        Captured axis styles and cell XFs are restored exactly; a cell of the
        captured rectangle that was not captured loses its own format. A captured default
        format on a blank cell comes back only where it overrides a row or
        column format after the restore. The fonts inside a text formatted in
        parts come back while the cell still holds that text formatted in
        parts. Captures of earlier versions are accepted. Values and formulas
        are untouched. An invalid capture (an unknown version, bytes cut short
        or left over, a row outside the captured rectangle or out of order,
        entries out of order or overlapping, a column outside the rectangle, a
        span whose first column is past its last, a flag or tag with an unknown
        value, an XF past the cell-XF table, a list of texts formatted in parts
        that is empty, out of order or outside the rectangle, or a text whose
        parts no cell can hold) raises :class:`InvalidArgumentError` and
        changes nothing.

        Raises:
          TypeError: when ``bytes`` is not bytes-like.
        """
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        raw = _require_bytes(bytes, "bytes")
        with _ArgScope() as scope:
            buf = scope.buffer(raw) if raw else 0
            _check(
                LIB.fm_sheet_restore_range_xfs(
                    h, _uint(sheet, "sheet_index", role="sheet"), buf, _uint(len(raw), "len")
                )
            )

    def get_range_xf_bases(self, range: Union[CellRect, str]) -> List[int]:
        """List, ascending, every cell XF some cell of the selection resolves to.

        ``range`` is a selection: full height is a column selection, full
        width a row selection, both the whole sheet, neither a cell range. It
        is the first step of an attribute patch (for example a font size over a selection): read the
        bases, build a patched XF for each with :meth:`WorkbookOoxml.add_font` /
        :meth:`WorkbookOoxml.add_cell_xf`, then apply them with :meth:`remap_range_xfs`.
        """
        rect = cell_rect(self._sheet._workbook, range, "range")
        return self.get_range_xf_bases_excluding(rect, ())

    def list_cell_xf_indices(self, range: Union[CellRect, str, None] = None) -> List[XfCell]:
        """List every cell of ``range`` whose own cell XF is not 0, row-major.

        Styled blank cells and cells with content are both listed; a cell
        explicitly set to XF 0 is not, nor is a spill cell, which has no
        stored record, nor a blank cell that only inherits a row or column
        format. ``range=None`` covers every cell of the sheet, so a formatted
        cell outside the used range is listed. Complements
        :meth:`Sheet.list_cells`, which lists cells with content only; for
        flag-only cells see :meth:`Sheet.list_show_phonetic_cells`. The result
        is as large as the number of formatted cells, which a large range makes
        area-sized; there is no cell ceiling, so read a large sheet range by
        range.

        Raises:
          InvalidArgumentError: when ``range`` is outside the grid.
        """
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        rect = _WHOLE_SHEET if range is None else cell_rect(self._sheet._workbook, range, "range")
        with _ArgScope() as scope:
            rp = scope.struct(S.CELL_RECT)
            _pack_cell_rect_at(rp, rect, "range")
            len_ptr = scope.out_ptr()
            # Size the buffer first, then fetch.
            _check(LIB.fm_sheet_get_cell_xf_indices(h, _uint(sheet, "sheet_index", role="sheet"), rp, 0, 0, len_ptr))
            total = LIB.read_u32(len_ptr)
            if total == 0:
                return []
            size = S.XF_CELL.size
            buf = scope.struct_array(S.XF_CELL, total)
            _check(
                LIB.fm_sheet_get_cell_xf_indices(
                    h, _uint(sheet, "sheet_index", role="sheet"), rp, buf, _uint(total, "cap"), len_ptr
                )
            )
            n = min(total, LIB.read_u32(len_ptr))
            raw = LIB.read_bytes(buf, size * n)
            cells = (S.XF_CELL.unpack_from(raw, i * size) for i in builtins.range(n))  # `range` is the parameter here
            return [XfCell(row=c["row"], col=c["col"], xf_index=c["xf_index"]) for c in cells]

    def get_range_xf_bases_excluding(
        self,
        range: Union[CellRect, str],
        excluded: Sequence[Union[CellAddress, Tuple[int, int], str]],
    ) -> List[int]:
        """:meth:`get_range_xf_bases` over the selection less the cells in ``excluded``.

        Each excluded cell is a :class:`CellAddress`, a ``(row, col)`` pair or an A1 cell.

        An excluded cell contributes no XF, neither its own nor the row, column
        or default style beneath it. Cells outside the selection and repeats are
        ignored; excluding every cell yields an empty list.
        """
        rect = cell_rect(self._sheet._workbook, range, "range")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        cells = [self._sheet._cell_address(cell, f"excluded[{i}]") for i, cell in enumerate(excluded)]
        count = len(cells)
        with _ArgScope() as scope:
            rp = scope.struct(S.CELL_RECT)
            _pack_cell_rect_at(rp, rect, "range")
            cells_buf = 0
            if count:
                cells_buf = scope.buffer(
                    b"".join(
                        struct.pack(
                            "<II",
                            _uint(r, "excluded_row", role="coordinate"),
                            _uint(c, "excluded_col", role="coordinate"),
                        )
                        for r, c in cells
                    )
                )
            len_ptr = scope.out_ptr()
            # Size the buffer first, then fetch.
            _check(
                LIB.fm_sheet_get_range_xf_bases_excluding(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    rp,
                    cells_buf,
                    _uint(count, "excluded_count"),
                    0,
                    0,
                    len_ptr,
                )
            )
            total = LIB.read_u32(len_ptr)
            if total == 0:
                return []
            buf = scope.alloc(4 * total)
            _check(
                LIB.fm_sheet_get_range_xf_bases_excluding(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    rp,
                    cells_buf,
                    _uint(count, "excluded_count"),
                    buf,
                    _uint(total, "cap"),
                    len_ptr,
                )
            )
            n = min(total, LIB.read_u32(len_ptr))
            return list(struct.unpack("<%dI" % n, LIB.read_bytes(buf, 4 * n)))

    def remap_range_xfs(self, range: Union[CellRect, str], mapping: Mapping[int, int]) -> None:
        """Remap the XFs of a selection: a cell resolving to key ``k`` ends at ``mapping[k]``.

        An XF absent from ``mapping`` is kept. Each target must be a valid cell
        XF (checked first). Whole rows or whole columns are written as row or column
        formats and add no cells; a blank cell that ends at the default XF keeps a record only
        where that overrides a row or column format. Patch an attribute
        by reading :meth:`get_range_xf_bases`, adding a patched XF for each base
        and passing ``{base: patched}``. Undo with :meth:`snapshot_range_xfs`
        taken beforehand and :meth:`restore_range_xfs`.

        Raises:
          TypeError: when ``mapping`` is not a mapping, or a key or value is not an integer.
          IndexOutOfRangeError: when a key or value is negative, or a target XF is past the cell-XF table; nothing
            changes.
          SecurityError: when the range covers more than 134,217,728 cells and is not a whole row
            or column selection (the engine's own ceiling, not an Excel limit); nothing changes.
        """
        rect = cell_rect(self._sheet._workbook, range, "range")
        if not isinstance(mapping, Mapping):
            raise TypeError(_argument_message("mapping", "must be a mapping of XF index to XF index"))
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        pairs = list(mapping.items())
        count = len(pairs)
        pairs_buf = 0
        with _ArgScope() as scope:
            rp = scope.struct(S.CELL_RECT)
            _pack_cell_rect_at(rp, rect, "range")
            if count:
                pairs_buf = scope.buffer(
                    b"".join(
                        struct.pack(
                            "<II",
                            _uint(k, f"mapping[{i}][0]", role="position"),
                            _uint(v, f"mapping[{i}][1]", role="position"),
                        )
                        for i, (k, v) in enumerate(pairs)
                    )
                )
            _check(
                LIB.fm_sheet_remap_range_xfs(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    rp,
                    pairs_buf,
                    _uint(count, "count"),
                )
            )

    @overload
    @_coordinate_form
    def get_cell_xf_index(self, row: int, col: int) -> Optional[int]: ...

    @overload
    def get_cell_xf_index(self, a1: str) -> Optional[int]: ...

    def get_cell_xf_index(self, *args: Any, **kwargs: Any) -> Optional[int]:
        """Return the xf (style record) index of a cell; ``None`` when it has no content or format of its own.

        A blank cell that only inherits a row or column format is ``None``; a
        cell with content and no style of its own reads 0, and so does a cell with
        an explicit 0.
        """
        row, col = self._sheet._cell_args("get_cell_xf_index", args, kwargs, (), owner="SheetOoxml")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            out = scope.out_ptr()
            _check(
                LIB.fm_sheet_get_cell_xf_index(
                    h,
                    _uint(sheet, "sheet", role="sheet"),
                    _uint(row, "row", role="coordinate"),
                    _uint(col, "col", role="coordinate"),
                    present,
                    out,
                )
            )
            return LIB.read_u32(out) if LIB.read_i32(present) else None

    @overload
    @_coordinate_form
    def set_cell_xf_index(self, row: int, col: int, xf_index: int) -> None: ...

    @overload
    def set_cell_xf_index(self, a1: str, xf_index: int) -> None: ...

    def set_cell_xf_index(self, *args: Any, **kwargs: Any) -> None:
        """Store ``xf_index`` on the cell at ``(row, col)``.

        A cell without content takes it as its own format. Setting 0 on a blank
        cell leaves a cell only where it overrides a row or column format.

        Raises:
          IndexOutOfRangeError: when ``xf_index`` is not below the workbook's cell-XF count.
        """
        row, col, xf_index = self._sheet._cell_args(
            "set_cell_xf_index", args, kwargs, ("xf_index",), owner="SheetOoxml"
        )
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        _check(
            LIB.fm_sheet_set_cell_xf_index(
                h,
                _uint(sheet, "sheet", role="sheet"),
                _uint(row, "row", role="coordinate"),
                _uint(col, "col", role="coordinate"),
                _uint(xf_index, "xf_index", role="position"),
            )
        )

    @overload
    @_coordinate_form
    def reset_cell_xf_index(self, row: int, col: int) -> None: ...

    @overload
    def reset_cell_xf_index(self, a1: str) -> None: ...

    def reset_cell_xf_index(self, *args: Any, **kwargs: Any) -> None:
        """Reset the cell at ``(row, col)`` to its inherited XF by removing its direct style assignment.

        A blank cell inherits the row / column style again and stops being
        counted; value, formula and comments are kept. An absent cell is a
        no-op. A non-blank cell keeps owning the default xf. Use the ``source``
        of :meth:`get_effective_style` to tell an unassigned cell from one
        directly assigned the Normal xf.
        """
        row, col = self._sheet._cell_args("reset_cell_xf_index", args, kwargs, (), owner="SheetOoxml")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        _check(
            LIB.fm_sheet_reset_cell_xf_index(
                h,
                _uint(sheet, "sheet", role="sheet"),
                _uint(row, "row", role="coordinate"),
                _uint(col, "col", role="coordinate"),
            )
        )

    def set_range_xf_index(self, range: Union[CellRect, str], xf_index: int) -> None:
        """Store ``xf_index`` on every cell of ``range``.

        Blank cells take the format as their own, so an empty ruled box
        renders; cells with content keep their content. Whole rows or whole
        columns are written as row or column formats and add no cells. Setting
        0 leaves a blank cell only where it overrides a row or column format.
        Ruling a report this way costs one call instead of one per cell.

        Raises:
          IndexOutOfRangeError: when ``xf_index`` is not below the workbook's cell-XF count
            (checked first).
          SecurityError: when the range covers more than 134,217,728 cells and is not a whole row
            or column selection (the engine's own ceiling, not an Excel limit); nothing changes.
        """
        rect = cell_rect(self._sheet._workbook, range, "range")
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        with _ArgScope() as scope:
            rp = scope.struct(S.CELL_RECT)
            _pack_cell_rect_at(rp, rect, "range")
            _check(
                LIB.fm_sheet_set_range_xf_index(
                    h, _uint(sheet, "sheet", role="sheet"), rp, _uint(xf_index, "xf_index", role="position")
                )
            )


# Bound last: `_sheet` imports this module once `Sheet` and the grid constants exist.
from ._sheet import _LAST_COL, _LAST_ROW, _WHOLE_SHEET, Sheet  # noqa: E402
