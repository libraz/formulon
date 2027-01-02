"""The :class:`Pivot` handle: every operation that targets one PivotTable of a sheet.

A :class:`~formulon.Sheet` hands out one :class:`Pivot` per pivot table and keeps
it pointing at the same pivot across edits that move it within the sheet's list;
see :class:`Pivot`.
"""

from __future__ import annotations

import inspect
import struct
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union, overload

from . import _structs as S
from ._c import (
    LIB,
    FormulonError,
    _argument_message,
    _call_message,
    _NoCopy,
    _refuse_none_keys,
    _require_bool,
    _require_record,
    _require_sequence,
    _sint,
    _uint,
)
from ._handle_tables import CELL_ARGS
from ._inputs import serial_datetime
from ._status import StatusCode
from ._workbook import (
    _PATCH_CLEAR,
    _PATCH_SET,
    _PIVOT_FIELD_PATCH_CLEARABLE,
    _PIVOT_ITEM_PATCH_CLEARABLE,
    _PIVOT_NO_DATA_FIELD,
    _PIVOT_STYLE_PATCH_CLEARABLE,
    _PIVOT_VALUES_FIELD_C,
    _STATUS_NOT_FOUND,
    PIVOT_VALUES_FIELD,
    UNCHANGED,
    CellAddress,
    PivotAggregation,
    PivotAxis,
    PivotCalendar,
    PivotCell,
    PivotCellExpansion,
    PivotCellKind,
    PivotDataField,
    PivotDataFieldInput,
    PivotDateGroup,
    PivotDateGroupInput,
    PivotDatePeriod,
    PivotField,
    PivotFieldRef,
    PivotFilter,
    PivotFilterInput,
    PivotFilterKind,
    PivotGrandTotals,
    PivotItem,
    PivotLayout,
    PivotNumericGroup,
    PivotNumericGroupInput,
    PivotOptions,
    PivotProperties,
    PivotReportLayout,
    PivotShowValuesAs,
    PivotSortOrder,
    PivotStyleOptions,
    Spill,
    Unchanged,
    Value,
    _ArgScope,
    _check,
    _decode_cell_rect_at,
    _decode_pivot_filter_operand,
    _encode_pivot_filter_operands,
    _enum,
    _install_workbook_locks,
    _nullable_enum,
    _pack_pivot_date_group,
    _pack_pivot_field_patch,
    _pack_pivot_item_patch,
    _pack_pivot_numeric_group,
    _pack_pivot_style_options_patch,
    _read_count,
    _read_cstr_out,
    _spill_from,
    _track_counted_edit,
    to_native,
)

__all__ = ["Pivot"]

# The PivotTable Options :meth:`Pivot.update_options` writes, by C field kind.
_PIVOT_OPTION_FLAGS = (
    "show_error",
    "show_missing",
    "show_headers",
    "show_drill",
    "show_data_tips",
    "grid_drop_zones",
    "show_empty_row",
    "show_empty_column",
    "show_data_drop_down",
    "print_drill",
    "field_print_titles",
    "item_print_titles",
    "merge_item",
    "page_over_then_down",
    "multiple_field_filters",
    "preserve_formatting",
    "custom_list_sort",
    "auto_formatting",
    "enable_drill",
)
_PIVOT_OPTION_TEXTS = ("error_caption", "missing_caption", "alt_text", "alt_text_summary", "grand_total_caption")
_PIVOT_OPTION_NAMES = frozenset((*_PIVOT_OPTION_FLAGS, *_PIVOT_OPTION_TEXTS, "indent", "page_wrap"))


class Pivot(_NoCopy):
    """One PivotTable of a :class:`Sheet`; every operation on the pivot lives here.

    Obtain a handle from :meth:`Sheet.pivot`, :meth:`Sheet.list_pivots` or
    :meth:`Sheet.add_pivot`. A sheet hands out one handle per pivot, so every
    lookup of the same pivot returns the same object. The handle follows its
    pivot when pivots are added or removed, rows or columns are edited, or the
    pivot is renamed, and survives an edit that fails. Once the pivot is
    removed (directly, by a row or column delete over it, or with its
    sheet), every operation but reading :attr:`sheet`
    raises :class:`NotFoundError`. Remove a pivot with :meth:`Sheet.remove_pivot`.
    The definition read-backs work for pivots created in-session and loaded
    from a package alike.

    Every edit writes the report into the sheet cells, replacing their values
    and formats. The report's range is occupied when it covers, outside the
    report's own cells, a non-empty cell (a ``=""`` formula included), a spill
    range cell, any cell of a merge, a legacy array block, a data table's
    result cells, a table or another pivot's report; a cell holding only a
    format is not an occupant. As in Excel, an edit, a cache refresh or
    :meth:`project` whose range is occupied or runs past the sheet edge is not
    refused: the change is applied, the old report's cells are cleared and the
    anchor holds ``#SPILL!``, keeping its format. The report is then blocked
    (:meth:`get_spill`), and the occupant is left as it is. The next recalc
    after the range comes free renders it (in manual calculation, the next
    explicit recalc); a format-only change such as an unmerge does not start
    one. GETPIVOTDATA over a blocked report returns ``#REF!``. Of two reports
    that need the same free cells, the one created first renders.
    """

    __slots__ = ("_sheet", "_runtime_id")

    def __init__(self, *args: object, **kwargs: object) -> None:
        raise TypeError("obtain a Pivot from Sheet.pivot() or Sheet.add_pivot()")

    @classmethod
    def _new(cls, sheet: Sheet, runtime_id: int) -> "Pivot":
        handle = object.__new__(cls)
        handle._sheet = sheet
        handle._runtime_id = runtime_id
        return handle

    def _locate(self) -> Tuple[int, int, int]:
        """The workbook handle, the sheet index and the pivot's current index.

        Raises:
          NotFoundError: when the sheet or the pivot was removed.
          WorkbookClosedError: when the workbook is closed.
        """
        sheet = self._sheet._index()
        h = self._sheet._workbook._require()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            status = LIB.fm_sheet_resolve_pivot_runtime_id(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(self._runtime_id, "id"), out
            )
            if status == _STATUS_NOT_FOUND:
                raise FormulonError(StatusCode.NOT_FOUND, _call_message("the pivot was removed"), "")
            _check(status)
            return h, sheet, LIB.read_u32(out)

    # -- Identification ----------------------------------------------------
    @property
    def sheet(self) -> Sheet:
        """The sheet this pivot is anchored on."""
        return self._sheet

    @property
    def index(self) -> int:
        """The pivot's current 0-based index on its sheet (its position in :meth:`Sheet.list_pivots`).

        Raises:
          NotFoundError: when the pivot or its sheet was removed.
          WorkbookClosedError: when the workbook is closed.
        """
        return self._locate()[2]

    @property
    def name(self) -> str:
        """The pivot's current name.

        Raises:
          NotFoundError: when the pivot or its sheet was removed.
          WorkbookClosedError: when the workbook is closed.
        """
        h, sheet, pivot_index = self._locate()
        return _read_cstr_out(
            LIB.fm_sheet_get_pivot_name,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
        )

    def _cache_id(self) -> int:
        h, sheet, pivot_index = self._locate()
        return _read_count(
            LIB.fm_sheet_get_pivot_cache_id,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
        )

    def get_properties(self) -> PivotProperties:
        """Read the pivot's definition: name, cache id, report layout, grand totals and style options."""
        from ._workbook import PivotProperties

        return PivotProperties(
            name=self.name,
            cache_id=self._cache_id(),
            report_layout=self.get_report_layout(),
            grand_totals=self.get_grand_totals(),
            style_options=self.get_style_options(),
        )

    def _field_index(self, field: PivotFieldRef, path: str = "field_index") -> int:
        """The pivot field index ``field`` names: an index as it is, a source name through the cache's fields.

        A name resolves as sheet names do: exact, case-only, then a unique width fold.

        Raises:
          NotFoundError: when no cache field has the name.
        """
        if isinstance(field, str):
            return self.cache()._field_ref(field, path)
        if isinstance(field, bool):
            raise TypeError(_argument_message(path, "must be an integer or a string"))
        return _uint(field, path, role="position")

    def __repr__(self) -> str:
        try:
            return f"Pivot(name={self.name!r})"
        except MemoryError:
            raise
        except FormulonError:
            return "Pivot(removed)"

    def rename(self, name: str) -> None:
        """Rename the pivot table.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          InvalidArgumentError: when ``name`` is empty.
          AlreadyExistsError: when the name collides with another pivot's on the sheet (ignoring case and width).
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            name_ptr = scope.cstr(name, path="name")
            _check(
                LIB.fm_sheet_rename_pivot(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    name_ptr,
                )
            )

    def cache(self) -> PivotCache:
        """The handle of the cache the pivot draws from; the one :meth:`Workbook.pivot_cache` returns for its id."""
        return self._sheet._workbook.pivot_cache(self._cache_id())

    # -- Layout ------------------------------------------------------------
    def get_layout(self) -> PivotLayout:
        """Return the pivot's layout, computed from its cache records; the sheet cells are not written (:meth:`project` writes them).

        A blocked report returns the layout it would draw.
        """
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            handle = 0
            try:
                _check(
                    LIB.fm_sheet_get_pivot_layout(
                        h,
                        _uint(sheet, "sheet_index", role="sheet"),
                        _uint(pivot_index, "pivot_index", role="position"),
                        out,
                    )
                )
                handle = LIB.read_u32(out)
                present_p = scope.out_ptr()
                rect_p = scope.struct(S.CELL_RECT)
                _check(LIB.fm_pivot_report_get_bounds(handle, present_p, rect_p))
                rect = _decode_cell_rect_at(rect_p) if LIB.read_u32(present_p) else None
                cells: List[PivotCell] = []
                n = _read_count(LIB.fm_pivot_report_get_cell_count, handle)
                # One scratch block for the whole walk.
                cptr = scope.struct(S.PIVOT_CELL)
                for i in range(n):
                    S.zero_struct(LIB, S.PIVOT_CELL, cptr)
                    _check(LIB.fm_pivot_report_get_cell_at(handle, _uint(i, "idx", role="position"), cptr))
                    d = S.PIVOT_CELL.unpack(LIB, cptr)
                    value = Value._from_wasm(cptr + S.PIVOT_CELL_VALUE_OFFSET)
                    cells.append(
                        PivotCell(
                            row=d["row"],
                            col=d["col"],
                            value=to_native(value),
                            kind=_enum(PivotCellKind, d["kind"]),
                            depth=d["depth"],
                            field_name=LIB.read_optional_cstr(d["field_name"]),
                            number_format=LIB.read_optional_cstr(d["number_format"]),
                            expansion=None if d["expansion"] == -1 else _enum(PivotCellExpansion, d["expansion"]),
                        )
                    )
                return PivotLayout(range=rect, cells=cells)
            finally:
                if handle:
                    LIB.fm_pivot_report_destroy(handle)

    def set_anchor(self, cell: Union[CellAddress, str]) -> None:
        """Move the pivot so its top-left cell is ``cell``, a :class:`CellAddress` or one A1 cell (``"C3"``).

        It has the meaning of ``PivotInput.anchor``. As Excel's cut and paste of a report does, the move
        overwrites the destination (the report's current rectangle moved by the same offset): values, formulas,
        merges, spill range cells and legacy array blocks or data tables lying wholly inside are cleared, and a table
        meeting it is deleted.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``cell`` is neither a :class:`CellAddress` nor a ``str``.
          FormulaSyntaxError: when the text is not an A1 reference.
          InvalidArgumentError: when the text names a sheet or more than one cell.
          FormulonError: with ``code == StatusCode.PRECONDITION_FAILED``, changing nothing, when the destination runs
            past the sheet edge, covers another pivot, or meets a legacy array block or a data table's result range
            that crosses its edge.
            Also raised if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        if isinstance(cell, CellAddress):
            row, col = cell.row, cell.col
        elif isinstance(cell, str):
            row, col = self._sheet._cell(cell)
        else:
            raise TypeError(_argument_message("cell", "must be a CellAddress or a string"))
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_set_pivot_anchor(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _uint(row, "anchor_row", role="coordinate"),
                _uint(col, "anchor_col", role="coordinate"),
            )
        )

    def get_grand_totals(self) -> PivotGrandTotals:
        """Return the row and column flags :meth:`update_grand_totals` writes."""
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_GRAND_TOTALS)
            _check(
                LIB.fm_sheet_get_pivot_grand_totals(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                )
            )
            d = S.PIVOT_GRAND_TOTALS.unpack(LIB, ptr)
            return PivotGrandTotals(rows=d["rows"] != 0, columns=d["columns"] != 0)

    def update_grand_totals(
        self, *, rows: Union[bool, Unchanged] = UNCHANGED, columns: Union[bool, Unchanged] = UNCHANGED
    ) -> None:
        """Toggle the row / column grand-total bands; an omitted argument keeps its band.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when a given flag is not a ``bool``.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        _refuse_none_keys({"rows": rows, "columns": columns})
        values: Dict[str, object] = {}
        for name, value in (("rows", rows), ("columns", columns)):
            if value is not UNCHANGED:
                values[name + "_op"] = _PATCH_SET
                values[name] = int(_require_bool(value, name))
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_GRAND_TOTALS_PATCH)
            S.PIVOT_GRAND_TOTALS_PATCH.pack(LIB, ptr, values)
            _check(
                LIB.fm_sheet_update_pivot_grand_totals(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                )
            )

    def get_style_options(self) -> Optional[PivotStyleOptions]:
        """Return the table style :meth:`update_style_options` writes, or ``None`` without a style element."""
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.PIVOT_STYLE_OPTIONS)
            _check(
                LIB.fm_sheet_get_pivot_style_options(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    present,
                    ptr,
                )
            )
            if LIB.read_i32(present) == 0:
                return None
            d = S.PIVOT_STYLE_OPTIONS.unpack(LIB, ptr)
            return PivotStyleOptions(
                style_name=LIB.read_optional_cstr(d["style_name"]),
                show_row_headers=d["show_row_headers"] != 0,
                show_column_headers=d["show_column_headers"] != 0,
                show_row_stripes=d["show_row_stripes"] != 0,
                show_column_stripes=d["show_column_stripes"] != 0,
                show_last_column=d["show_last_column"] != 0,
            )

    def update_style_options(
        self,
        *,
        style_name: Union[str, None, Unchanged] = UNCHANGED,
        show_row_headers: Union[bool, Unchanged] = UNCHANGED,
        show_column_headers: Union[bool, Unchanged] = UNCHANGED,
        show_row_stripes: Union[bool, Unchanged] = UNCHANGED,
        show_column_stripes: Union[bool, Unchanged] = UNCHANGED,
        show_last_column: Union[bool, Unchanged] = UNCHANGED,
    ) -> None:
        """Update the pivot's table style, making the style element present; an omitted argument keeps its value.

        ``style_name=None`` writes the element without a style name; ``""``, a custom style that does not apply to
        PivotTables and a built-in slicer style (``SlicerStyleLight1``, ...) raise ``InvalidArgumentError``. On a
        pivot without a style element the arguments left out take the creation
        defaults: the workbook's PivotTable style default (else
        ``PivotStyleLight16``) and row / column headers and last column on.
        The whole update is checked before anything changes.

        Raises:
          TypeError: when a toggle is not a ``bool`` (``None`` included) or
            ``style_name`` is neither a ``str`` nor ``None``.
        """
        patch = {
            key: value
            for key, value in (
                ("style_name", style_name),
                ("show_row_headers", show_row_headers),
                ("show_column_headers", show_column_headers),
                ("show_row_stripes", show_row_stripes),
                ("show_column_stripes", show_column_stripes),
                ("show_last_column", show_last_column),
            )
            if value is not UNCHANGED
        }
        _refuse_none_keys(patch, _PIVOT_STYLE_PATCH_CLEARABLE)
        for key, value in patch.items():
            if key == "style_name":
                if value is not None and not isinstance(value, str):
                    raise TypeError(_argument_message("style_name", "must be a string"))
            else:
                _require_bool(value, key)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = _pack_pivot_style_options_patch(patch, scope)
            _check(
                LIB.fm_sheet_update_pivot_style_options(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                )
            )

    def get_report_layout(self) -> PivotReportLayout:
        """Return the pivot's compact, tabular, or outline report layout."""
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            _check(
                LIB.fm_sheet_get_pivot_report_layout(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    out,
                )
            )
            return _enum(PivotReportLayout, LIB.read_i32(out))

    def set_report_layout(self, layout: PivotReportLayout) -> None:
        """Set the pivot's compact, tabular, or outline report layout.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_set_pivot_report_layout(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _sint(layout, "layout"),
            )
        )

    # -- Options and projection --------------------------------------------
    def get_options(self) -> PivotOptions:
        """Read the PivotTable Options of the pivot; see :class:`PivotOptions`."""
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_OPTIONS)
            _check(
                LIB.fm_sheet_get_pivot_options(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                )
            )
            d = S.PIVOT_OPTIONS.unpack(LIB, ptr)

            return PivotOptions(
                show_error=d["show_error"] != 0,
                error_caption=LIB.read_cstr(d["error_caption"]) or None,
                show_missing=d["show_missing"] != 0,
                missing_caption=LIB.read_cstr(d["missing_caption"]) or None,
                show_headers=d["show_headers"] != 0,
                show_drill=d["show_drill"] != 0,
                show_data_tips=d["show_data_tips"] != 0,
                grid_drop_zones=d["grid_drop_zones"] != 0,
                show_empty_row=d["show_empty_row"] != 0,
                show_empty_column=d["show_empty_column"] != 0,
                show_data_drop_down=d["show_data_drop_down"] != 0,
                print_drill=d["print_drill"] != 0,
                field_print_titles=d["field_print_titles"] != 0,
                item_print_titles=d["item_print_titles"] != 0,
                merge_item=d["merge_item"] != 0,
                indent=d["indent"],
                page_over_then_down=d["page_over_then_down"] != 0,
                page_wrap=d["page_wrap"],
                multiple_field_filters=d["multiple_field_filters"] != 0,
                preserve_formatting=d["preserve_formatting"] != 0,
                custom_list_sort=d["custom_list_sort"] != 0,
                alt_text=LIB.read_cstr(d["alt_text"]) or None,
                alt_text_summary=LIB.read_cstr(d["alt_text_summary"]) or None,
                grand_total_caption=LIB.read_cstr(d["grand_total_caption"]) or None,
                auto_formatting=d["auto_formatting"] != 0,
                enable_drill=d["enable_drill"] != 0,
            )

    def update_options(
        self,
        *,
        show_error: Union[bool, Unchanged] = UNCHANGED,
        error_caption: Union[str, None, Unchanged] = UNCHANGED,
        show_missing: Union[bool, Unchanged] = UNCHANGED,
        missing_caption: Union[str, None, Unchanged] = UNCHANGED,
        show_headers: Union[bool, Unchanged] = UNCHANGED,
        show_drill: Union[bool, Unchanged] = UNCHANGED,
        show_data_tips: Union[bool, Unchanged] = UNCHANGED,
        grid_drop_zones: Union[bool, Unchanged] = UNCHANGED,
        show_empty_row: Union[bool, Unchanged] = UNCHANGED,
        show_empty_column: Union[bool, Unchanged] = UNCHANGED,
        show_data_drop_down: Union[bool, Unchanged] = UNCHANGED,
        print_drill: Union[bool, Unchanged] = UNCHANGED,
        field_print_titles: Union[bool, Unchanged] = UNCHANGED,
        item_print_titles: Union[bool, Unchanged] = UNCHANGED,
        merge_item: Union[bool, Unchanged] = UNCHANGED,
        indent: Union[int, Unchanged] = UNCHANGED,
        page_over_then_down: Union[bool, Unchanged] = UNCHANGED,
        page_wrap: Union[int, Unchanged] = UNCHANGED,
        multiple_field_filters: Union[bool, Unchanged] = UNCHANGED,
        preserve_formatting: Union[bool, Unchanged] = UNCHANGED,
        custom_list_sort: Union[bool, Unchanged] = UNCHANGED,
        alt_text: Union[str, None, Unchanged] = UNCHANGED,
        alt_text_summary: Union[str, None, Unchanged] = UNCHANGED,
        grand_total_caption: Union[str, None, Unchanged] = UNCHANGED,
        auto_formatting: Union[bool, Unchanged] = UNCHANGED,
        enable_drill: Union[bool, Unchanged] = UNCHANGED,
    ) -> None:
        """Update the PivotTable Options; an omitted argument keeps its value.

        Arguments are the :class:`PivotOptions` fields. A caption or alt text
        given as ``None`` or ``""`` is cleared; a flag or a number cannot be.
        A wrong-typed argument fails without changing the pivot.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when a flag is not a ``bool``, ``indent`` or
            ``page_wrap`` is not an integer, or a string argument is neither a
            ``str`` nor ``None``.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        arguments = dict(locals())
        given = {name: arguments[name] for name in _PIVOT_OPTION_NAMES if arguments[name] is not UNCHANGED}
        _refuse_none_keys(given, _PIVOT_OPTION_TEXTS)
        for name, value in given.items():
            if name in _PIVOT_OPTION_TEXTS:
                if value is not None and not isinstance(value, str):
                    raise TypeError(_argument_message(name, "must be a string"))
            elif name in _PIVOT_OPTION_FLAGS:
                _require_bool(value, name)
        h, sheet, pivot_index = self._locate()
        values: Dict[str, object] = {}
        with _ArgScope() as scope:
            for name, value in given.items():
                if name in _PIVOT_OPTION_TEXTS:
                    if value is None:
                        values[name + "_op"] = _PATCH_CLEAR
                        continue
                    values[name] = scope.cstr(value, path=name)
                elif name in _PIVOT_OPTION_FLAGS:
                    values[name] = int(_require_bool(value, name))
                else:
                    values[name] = _sint(value, name)
                values[name + "_op"] = _PATCH_SET
            ptr = scope.struct(S.PIVOT_OPTIONS_PATCH)
            S.PIVOT_OPTIONS_PATCH.pack(LIB, ptr, values)
            _check(
                LIB.fm_sheet_update_pivot_options(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                )
            )

    def is_projection_pending(self) -> bool:
        """Return whether a cache change left the pivot's sheet cells stale; see :meth:`project`.

        Metadata only: records come from ``add_field`` / ``add_record`` / ``set_record_value`` on the cache;
        neither :meth:`project` nor a cell edit re-reads the source range. A blocked report is not pending; whether
        it is drawn is :meth:`get_spill`'s answer.
        """
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            _check(
                LIB.fm_sheet_is_pivot_projection_pending(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    out,
                )
            )
            return LIB.read_i32(out) != 0

    def project(self) -> None:
        """Write the pivot's report, computed from its cache records, into its sheet cells now and clear its pending flag.

        It does not re-read the cache's source range. A report whose range is occupied or runs past the sheet edge
        is blocked instead (see :class:`Pivot`).

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_project_pivot(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(pivot_index, "pivot_index", role="position")
            )
        )

    def get_spill(self) -> Optional[Spill]:
        """Return the report's range as a :class:`Spill`, or ``None`` for a report neither drawn nor read from a file.

        The record is the one :meth:`Sheet.get_spill` returns at the anchor. A drawn report reads ``blocked=False``
        with the range it was last drawn over, also while a cache change has left it pending, and one read from a
        file and not laid out since reads the location it was read with. A blocked report reads ``blocked=True``
        with the range it needs, clipped to the grid, and its ``cause``. A blocked report loaded from a file reports
        the range the file recorded, the anchor alone when it records none, until a recalc lays it out again; one
        whose cache has no records keeps it, and one whose cache changed since it was blocked reports the last range
        it needed. Pending cells are calculated first, which renders a report whose range came free.
        """
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.SPILL_INFO)
            _check(
                LIB.fm_sheet_get_pivot_spill(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    present,
                    ptr,
                )
            )
            if LIB.read_i32(present) == 0:
                return None
            return _spill_from(S.SPILL_INFO.unpack(LIB, ptr))

    @overload
    def show_details(self, row: int, col: int) -> Sheet: ...

    @overload
    def show_details(self, a1: str) -> Sheet: ...

    def show_details(self, *args: Any, **kwargs: Any) -> Sheet:
        """Write the source records behind data cell (``row``, ``col``) onto a new sheet and return its handle.

        The cell is a ``(row, col)`` pair or one unqualified A1 string. The
        sheet is inserted immediately before the pivot's sheet and becomes the
        active sheet; the pivot's sheet and the ones after it move up one
        place, and every existing :class:`Sheet` handle keeps pointing at its
        sheet.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        from ._sheet import _split_cell_args

        cells, _ = _split_cell_args(args, kwargs, CELL_ARGS["Pivot.show_details"], ())
        cell = cells[0]
        row, col = self._sheet._cell(cell) if isinstance(cell, str) else cell
        h, sheet, pivot_index = self._locate()
        workbook = self._sheet._workbook
        handles = workbook._sheet_handles()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            status = LIB.fm_sheet_show_pivot_details(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _uint(row, "row", role="coordinate"),
                _uint(col, "col", role="coordinate"),
                out,
            )
            return _track_counted_edit(status, lambda: workbook._insert_sheet_handle(handles, LIB.read_u32(out)))

    # -- Fields ------------------------------------------------------------
    def list_fields(self) -> List[PivotField]:
        """Every field of the pivot, in cache-field order; a field's position is its ``field_index``."""
        located = self._locate()
        h, sheet, pivot_index = located
        count = _read_count(
            LIB.fm_sheet_get_pivot_field_count,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
        )
        return [self._field_at(located, i) for i in range(count)]

    def get_field(self, field_index: PivotFieldRef) -> PivotField:
        """Read pivot field ``field_index``, an index or a source name; the element :meth:`list_fields` holds there.

        Raises:
          NotFoundError: when no cache field has the name ``field_index``.
          IndexOutOfRangeError: when ``field_index`` is an index past the last field.
        """
        return self._field_at(self._locate(), self._field_index(field_index))

    @staticmethod
    def _field_at(located: Tuple[int, int, int], field_index: int) -> PivotField:
        """Read the definition of pivot field ``field_index``."""
        h, sheet, pivot_index = located
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_FIELD_INFO)
            _check(
                LIB.fm_sheet_get_pivot_field_at(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    ptr,
                )
            )
            d = S.PIVOT_FIELD_INFO.unpack(LIB, ptr)
            return PivotField(
                source_name=LIB.read_cstr(d["source_name"]),
                custom_name=LIB.read_cstr(d["custom_name"]) or None,
                axis=_enum(PivotAxis, d["axis"]) if d["axis"] >= 0 else None,
                subtotal_top=S.tristate_flag(d["subtotal_top"]),
                number_format=LIB.read_cstr(d["number_format"]) or None,
                cache_field_index=d["cache_field_index"] if d["has_cache_field_index"] else None,
                sort_order=_enum(PivotSortOrder, d["sort_order"]),
                sort_by_field=LIB.read_cstr(d["sort_by_field"]) or None,
                group_base_index=d["group_base_index"] if d["has_group_base_index"] else None,
                default_subtotal=d["default_subtotal"] != 0,
                subtotal_functions=[agg for agg in PivotAggregation if d["subtotal_functions"] & (1 << int(agg))],
                insert_blank_row=d["insert_blank_row"] != 0,
                fill_down_labels=d["fill_down_labels"] != 0,
                show_all=d["show_all"] != 0,
                show_detail=d["show_detail"] != 0,
            )

    def update_field(
        self,
        field_index: PivotFieldRef,
        *,
        custom_name: Union[str, None, Unchanged] = UNCHANGED,
        number_format: Union[str, None, Unchanged] = UNCHANGED,
        default_subtotal: Union[bool, Unchanged] = UNCHANGED,
        insert_blank_row: Union[bool, Unchanged] = UNCHANGED,
        fill_down_labels: Union[bool, Unchanged] = UNCHANGED,
        show_all: Union[bool, Unchanged] = UNCHANGED,
        subtotal_top: Union[bool, Unchanged] = UNCHANGED,
        sort_order: Union[PivotSortOrder, Unchanged] = UNCHANGED,
        sort_by_field: Union[str, None, Unchanged] = UNCHANGED,
        show_detail: Union[bool, Unchanged] = UNCHANGED,
    ) -> None:
        """Update pivot field ``field_index``; an omitted argument keeps its value.

        ``custom_name`` renames the field in the report; ``None`` or ``""``
        restores its source name. It may be the field's own source name, not another
        field's source or custom name or a data field's name; the name the
        field already holds is taken back as it is.
        ``number_format`` is the number format code of the field's items, read
        as :meth:`WorkbookOoxml.add_number_format` reads it (a code a file
        holds with a character Excel narrows on entry but keeps on open reads
        back as stored, and is narrowed when passed back); ``None`` or
        ``""`` clears it. ``default_subtotal`` turns the automatic subtotal
        on or off (custom subtotal functions replace it either way);
        ``insert_blank_row`` adds a blank row after each item block;
        ``fill_down_labels`` repeats item labels on every row of a block;
        ``show_all`` lists items without data. ``sort_order`` is the sibling
        order of the items; ``PivotSortOrder.MANUAL`` keeps them in
        :meth:`add_field_item` order and rejects a ``sort_by_field``, the data
        field the items sort by (``None`` sorts by the item labels).
        ``show_detail`` expands or collapses every item of the field together
        with its subtotal row.

        The whole update is checked first and applied at once: a rejected
        argument leaves every field as it was.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when a flag is not a ``bool`` (``None`` included) or a
            string argument is neither a ``str`` nor ``None``.
          InvalidArgumentError: for a new ``number_format`` Excel does not accept
            (see :meth:`WorkbookOoxml.add_number_format`).
          FormulonError: if calculation fails, with ``StatusCode.PRECONDITION_FAILED`` for a
            ``number_format`` :meth:`WorkbookOoxml.add_number_format` refuses at a full table, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        patch = {
            key: value
            for key, value in (
                ("custom_name", custom_name),
                ("number_format", number_format),
                ("default_subtotal", default_subtotal),
                ("insert_blank_row", insert_blank_row),
                ("fill_down_labels", fill_down_labels),
                ("show_all", show_all),
                ("subtotal_top", subtotal_top),
                ("sort_order", sort_order),
                ("sort_by_field", sort_by_field),
                ("show_detail", show_detail),
            )
            if value is not UNCHANGED
        }
        _refuse_none_keys(patch, _PIVOT_FIELD_PATCH_CLEARABLE)
        for key, value in patch.items():
            if key in ("custom_name", "number_format", "sort_by_field"):
                if value is not None and not isinstance(value, str):
                    raise TypeError(_argument_message(key, "must be a string"))
            elif key != "sort_order":
                _require_bool(value, key)
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = _pack_pivot_field_patch(patch, scope)
            _check(
                LIB.fm_sheet_update_pivot_field(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    ptr,
                )
            )

    def clear_fields(self) -> None:
        """Take every field off its axis and drop the pivot's data fields, filters and formats.

        A field sorted by a data field goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_clear_pivot_fields(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(pivot_index, "pivot_index", role="position")
            )
        )

    def set_field_axis(self, field_index: PivotFieldRef, axis: Optional[PivotAxis]) -> None:
        """Set the axis of pivot field ``field_index``.

        Moving onto the row or column axis appends the field to that axis's
        order; moving off removes it from the order it was in. A value filter
        on the field moves with it between the row and column axes; moving the
        field onto the page axis removes its value filters. Moving it to
        another axis puts a field sorted by the values of one of its
        items back to manual order. ``None`` takes the field off every axis,
        as unchecking it in a field list does: its data fields are removed
        (later data-field indices shift down), as are label and date filters
        naming it and value filters scoring a removed data field; a field
        sorted by a removed data field, or by the values of one item of this
        field, goes back to manual order. Its item visibility is kept, as are
        its other value filters, which apply again once it is back on the row
        or column axis.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_set_pivot_field_axis(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _uint(field_index, "field_index", role="position"),
                _sint(_nullable_enum(axis, "axis"), "axis"),
            )
        )

    def set_field_date_group(
        self, field_index: PivotFieldRef, group: Optional[Union[PivotDateGroupInput, PivotDateGroup]]
    ) -> None:
        """Group the date field ``field_index`` by the periods of ``group.periods``, or ungroup it with ``None``.

        ``field_index`` is a source field or one of its group fields; any grouping
        it has is replaced. Each period becomes a group field appended to the
        pivot cache, finest first, named and labelled in the workbook's locale;
        this pivot shows them in the field's place, coarsest outermost, and
        another pivot showing the field shows them before it. Every pivot on
        the cache is redrawn at once.
        ``PivotCalendar.JAPANESE`` groups the years by era year.
        ``group.interval_days`` above 1 groups by runs of days and needs
        ``periods`` to be ``PivotDatePeriod.DAYS`` alone. ``start`` / ``end`` are
        a ``date`` or ``datetime`` (a naive local wall clock; an aware one
        is a ValueError); ``None`` takes the field's first value and its last
        (the midnight after it for a date without a time). The :class:`PivotDateGroup`
        that :meth:`get_field_date_group` returned is accepted as it is; an ``auto_start`` /
        ``auto_end`` of true makes that bound follow the data whatever ``start`` / ``end`` hold.
        The field must hold only dates (values from date-formatted cells, or record values given as
        ``date`` / ``datetime``): a plain number is a value that is not a date even when it is a
        valid serial. Excel's object model silently groups such a field by 1 numerically instead,
        which is :meth:`set_field_numeric_group` with an ``interval`` of 1.
        A report on the cache that cannot be placed (occupied range, sheet edge) is blocked with
        ``#SPILL!`` at its anchor and the call succeeds; a refusal changes nothing.

        ``None`` removes the grouping: the group fields leave every pivot on the
        cache and the field returns to the axis position they held. The group
        fields, which must be the last fields of the cache, are removed from the
        cache. A field that is not grouped is left as it is.

        The slicers over a group field this call removes go with it, except
        those held in an ``.xlsb`` book's binary parts.

        A field sorted by the values of one item of the grouped field, when
        this call replaces its items or takes it off its axis, or of a group
        field this call removes, goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``group`` is neither ``None``, a :class:`PivotDateGroupInput` nor a
            :class:`PivotDateGroup`, or an ``auto_start`` / ``auto_end`` of false has no ``start`` / ``end``.
          FormulonError: with ``code == StatusCode.INVALID_ARGUMENT`` for an empty or unknown
            mask, an ``interval_days`` of 0, above 32767, or above 1 with a period other than days, an invalid
            bound, a start after the end, or runs of ``interval_days`` that with the before and after
            items outnumber what a field holds; with ``PRECONDITION_FAILED`` when the field is
            calculated or holds a blank, a value that is not a date (a plain number included), or no
            value, when it is grouped and its group fields are not the last fields of the cache, or when ``group``
            is ``None`` and the group fields are not the last fields.
            Also raised if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        if group is not None:
            _require_record(
                group, (PivotDateGroupInput, PivotDateGroup), "group", "PivotDateGroupInput, a PivotDateGroup or None"
            )
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = (
                0
                if group is None
                else _pack_pivot_date_group(scope, group, date1904=self._sheet._workbook.get_date1904())
            )
            _check(
                LIB.fm_sheet_set_pivot_field_date_group(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    ptr,
                )
            )

    def get_field_date_group(self, field_index: PivotFieldRef) -> Optional[PivotDateGroup]:
        """The date grouping over pivot field ``field_index`` (a source field or one of its group fields).

        ``None`` when the field is not date-grouped. The record holds what :meth:`set_field_date_group` takes;
        see :class:`PivotDateGroup` for the bounds.
        """
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.PIVOT_DATE_GROUP)
            _check(
                LIB.fm_sheet_get_pivot_field_date_group(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    present,
                    ptr,
                )
            )
            if not LIB.read_i32(present):
                return None
            d = S.PIVOT_DATE_GROUP.unpack(LIB, ptr)
        date1904 = self._sheet._workbook.get_date1904()
        return PivotDateGroup(
            periods=_enum(PivotDatePeriod, d["periods"]),
            calendar=_enum(PivotCalendar, d["calendar"]),
            interval_days=d["interval_days"],
            start=serial_datetime(d["start"], date1904=date1904),
            end=serial_datetime(d["end"], date1904=date1904),
            auto_start=S.tristate_flag(d["auto_start"]),
            auto_end=S.tristate_flag(d["auto_end"]),
        )

    def get_field_numeric_group(self, field_index: PivotFieldRef) -> Optional[PivotNumericGroup]:
        """The numeric grouping over pivot field ``field_index``.

        ``field_index`` is a source field or the group field of a two-field group a file holds.

        ``None`` when the field is not numerically grouped. The record holds what
        :meth:`set_field_numeric_group` takes; see :class:`PivotNumericGroup` for the bounds.
        """
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.PIVOT_NUMERIC_GROUP)
            _check(
                LIB.fm_sheet_get_pivot_field_numeric_group(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    present,
                    ptr,
                )
            )
            if not LIB.read_i32(present):
                return None
            d = S.PIVOT_NUMERIC_GROUP.unpack(LIB, ptr)
        return PivotNumericGroup(
            interval=d["interval"],
            start=d["start"],
            end=d["end"],
            auto_start=S.tristate_flag(d["auto_start"]),
            auto_end=S.tristate_flag(d["auto_end"]),
        )

    def set_field_numeric_group(
        self, field_index: PivotFieldRef, group: Optional[Union[PivotNumericGroupInput, PivotNumericGroup]]
    ) -> None:
        """Group the number field ``field_index`` into ranges of ``group.interval``, or ungroup it with ``None``.

        ``field_index`` is a source field or the group field of a two-field group a file holds; any grouping it
        has is replaced. The group
        items are ``<start``, one range per ``interval`` from ``start`` up to the first edge at or past ``end``, then
        ``>``. With whole-number settings a range reads ``a-(a+interval-1)``, otherwise ``a-(a+interval)``; each
        number has 15 significant digits, takes exponent form past 20 characters and uses the workbook locale's
        decimal separator. ``start`` / ``end`` of ``None`` take the field's smallest and largest value. The
        :class:`PivotNumericGroup` that :meth:`get_field_numeric_group` returned is accepted as it is; an
        ``auto_start`` / ``auto_end`` of true makes that bound follow the data whatever ``start`` / ``end`` hold.
        ``None`` removes the grouping from every pivot on the cache; a field that is not grouped is left as it is.
        A report on the cache that cannot be placed (occupied range, sheet edge) is blocked with ``#SPILL!`` at its
        anchor and the call succeeds; a refusal changes nothing.

        The slicers over a group field this call removes go with it, except
        those held in an ``.xlsb`` book's binary parts.

        A field sorted by the values of one item of the grouped field, when
        this call replaces its items or takes it off its axis, or of a group
        field this call removes, goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``group`` is neither ``None``, a :class:`PivotNumericGroupInput` nor a
            :class:`PivotNumericGroup`, ``interval``, ``start`` or ``end`` is not a number, or an ``auto_start`` / ``auto_end`` of false has
            no ``start`` / ``end``.
          FormulonError: with ``code == StatusCode.INVALID_ARGUMENT`` for a non-positive or non-finite interval, a
            non-finite bound, a start after the end, or a grouping that would make more items than a field holds
            (Excel's limit of 1,048,576 unique items); with ``PRECONDITION_FAILED`` when the field is calculated
            or holds a blank, a value that is not a number, or no value, and when the field's separate group
            fields (a date grouping, or a two-field numeric group a file holds) are not the last fields of the
            cache.
            Also raised if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        if group is not None:
            _require_record(
                group,
                (PivotNumericGroupInput, PivotNumericGroup),
                "group",
                "PivotNumericGroupInput, a PivotNumericGroup or None",
            )
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = 0 if group is None else _pack_pivot_numeric_group(scope, group)
            _check(
                LIB.fm_sheet_set_pivot_field_numeric_group(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    ptr,
                )
            )

    # -- Field items and subtotals -----------------------------------------
    def list_field_items(self, field_index: PivotFieldRef) -> List[PivotItem]:
        """Every item of pivot field ``field_index``, in item order; an item's position is its ``item_index``."""
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        count = _read_count(
            LIB.fm_sheet_get_pivot_field_item_count,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
            _uint(field_index, "field_index", role="position"),
        )
        return [self._field_item_at((h, sheet, pivot_index), field_index, i) for i in range(count)]

    def get_field_item(self, field_index: PivotFieldRef, item_index: int) -> PivotItem:
        """Read item ``item_index`` of pivot field ``field_index``."""
        return self._field_item_at(self._locate(), self._field_index(field_index), item_index)

    @staticmethod
    def _field_item_at(located: Tuple[int, int, int], field_index: int, item_index: int) -> PivotItem:
        h, sheet, pivot_index = located
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_ITEM_INFO)
            _check(
                LIB.fm_sheet_get_pivot_field_item_at(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    _uint(item_index, "item_index", role="position"),
                    ptr,
                )
            )
            d = S.PIVOT_ITEM_INFO.unpack(LIB, ptr)
            return PivotItem(
                name=LIB.read_cstr(d["name"]) or None,
                cache_index=d["cache_index"] if d["has_cache_index"] else None,
                visible=d["visible"] != 0,
                caption=LIB.read_cstr(d["caption"]) if d["caption"] else None,
                show_detail=d["show_detail"] != 0,
            )

    def update_field_item(
        self,
        field_index: PivotFieldRef,
        item_index: int,
        *,
        visible: Union[bool, Unchanged] = UNCHANGED,
        show_detail: Union[bool, Unchanged] = UNCHANGED,
        caption: Union[str, None, Unchanged] = UNCHANGED,
    ) -> None:
        """Update item ``item_index`` of pivot field ``field_index``; an omitted argument keeps its value.

        ``show_detail`` expands (``True``) or collapses (``False``) the item.
        ``caption`` is shown instead of the item's value; ``None`` clears it,
        and ``""`` renames the item to an empty label.
        A caption longer than 255 UTF-16 code units, or one matching the label
        another item of the field shows, is rejected; the caption the item
        already holds is left as it is. The whole update is
        checked first and applied at once: a rejected argument leaves the
        item as it was.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when a flag is not a ``bool`` (``None`` included) or
            ``caption`` is neither a ``str`` nor ``None``.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        patch = {
            key: value
            for key, value in (("visible", visible), ("show_detail", show_detail), ("caption", caption))
            if value is not UNCHANGED
        }
        _refuse_none_keys(patch, _PIVOT_ITEM_PATCH_CLEARABLE)
        for key, value in patch.items():
            if key == "caption":
                if value is not None and not isinstance(value, str):
                    raise TypeError(_argument_message(key, "must be a string"))
            else:
                _require_bool(value, key)
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = _pack_pivot_item_patch(patch, scope)
            _check(
                LIB.fm_sheet_update_pivot_field_item(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    _uint(item_index, "item_index", role="position"),
                    ptr,
                )
            )

    def add_field_item(
        self,
        field_index: PivotFieldRef,
        item: Optional[str] = None,
        *,
        cache_index: Optional[int] = None,
        visible: bool = True,
    ) -> int:
        """Append a manual-filter item to pivot field ``field_index``; return its item index.

        Give exactly one of ``item`` and ``cache_index``:

        - ``item`` addresses the item by label. It binds to the first shared
          item of the cache field that renders as ``item`` (unbound when none
          does), and records are matched by comparing their rendered label
          against it. An empty label cannot express the blank item, which has
          no label of its own.
        - ``cache_index`` addresses it by position in the bound cache field's
          shared items, the index space of OOXML ``<item x="N">``. The label is
          resolved from that shared item, so this is the form that can express
          the blank item. A ``cache_index`` past the shared items still adds
          an item: it has an empty label, filters nothing and is left out of a
          save.

        A field placed on the row, column or page axis already lists one item
        per shared item, in display order. To set a custom item order, call
        :meth:`clear_field_items` and add the items in that order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when both or neither of ``item`` and ``cache_index`` are given.
          AlreadyExistsError: when the field already lists an item for the
            shared item ``item`` or ``cache_index`` names; nothing changes. A
            label binding no shared item still appends.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        visible_flag = int(_require_bool(visible, "visible"))
        if (item is None) == (cache_index is None):
            raise TypeError(_argument_message("item and cache_index", "must have exactly one given"))
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            lead = (
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _uint(field_index, "field_index", role="position"),
            )
            if item is not None:
                _check(LIB.fm_sheet_add_pivot_field_item(*lead, scope.opt_cstr(item, path="item"), visible_flag, out))
            else:
                _check(
                    LIB.fm_sheet_add_pivot_field_item_by_cache_index(
                        *lead, _uint(cache_index, "cache_index", role="position"), visible_flag, out
                    )
                )
            return LIB.read_u32(out)

    def clear_field_items(self, field_index: PivotFieldRef) -> None:
        """Drop every manual-filter item from pivot field ``field_index``.

        What addresses an item by its position goes too: the field's page selection, the base
        item of a data field shown against it, and the formats on its items.

        A field sorted by the values of one of these items goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_clear_pivot_field_items(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _uint(field_index, "field_index", role="position"),
            )
        )

    def set_field_subtotal_functions(
        self, field_index: PivotFieldRef, aggregations: Sequence[PivotAggregation]
    ) -> None:
        """Replace the custom subtotal functions of pivot field ``field_index`` with ``aggregations``.

        The order of the list does not matter and an empty list clears the set, restoring the automatic
        subtotal choice. A function listed twice is rejected and nothing is written.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``aggregations`` is not a sequence (a set or dict included) or an element is not an
            integer.
          InvalidArgumentError: when ``aggregations`` holds a function twice or a value that is not a member.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        field_index = self._field_index(field_index)
        _require_sequence(aggregations, "aggregations")
        values = [_sint(aggregation, f"aggregations[{i}]") for i, aggregation in enumerate(aggregations)]
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            array = scope.alloc(4 * len(values)) if values else 0
            for i, value in enumerate(values):
                LIB.write_bytes(array + 4 * i, struct.pack("<i", value))
            _check(
                LIB.fm_sheet_set_pivot_field_subtotal_functions(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(field_index, "field_index", role="position"),
                    array,
                    _uint(len(values), "count"),
                )
            )

    # -- Axis orders -------------------------------------------------------
    def _get_field_order(self, fn) -> List[int]:
        h, sheet, pivot_index = self._locate()
        head = (h, _uint(sheet, "sheet_index", role="sheet"), _uint(pivot_index, "pivot_index", role="position"))
        with _ArgScope() as scope:
            out_count = scope.out_ptr()
            # Size the buffer first, then fetch.
            _check(fn(*head, 0, 0, out_count))
            count = LIB.read_u32(out_count)
            if count == 0:
                return []
            buf = scope.alloc(4 * count)
            _check(fn(*head, buf, count, out_count))
            raw = LIB.read_bytes(buf, 4 * count)
            return [PIVOT_VALUES_FIELD if v == _PIVOT_VALUES_FIELD_C else v for v in struct.unpack("<%dI" % count, raw)]

    def _set_field_order(self, fn, fields: Sequence[PivotFieldRef]) -> None:
        _require_sequence(fields, "fields")
        indices = [
            i if i == PIVOT_VALUES_FIELD else self._field_index(i, f"fields[{at}]") for at, i in enumerate(fields)
        ]
        h, sheet, pivot_index = self._locate()
        arr_ptr = 0
        with _ArgScope() as scope:
            if indices:
                arr_ptr = scope.alloc(4 * len(indices))
                buf = b"".join(
                    struct.pack(
                        "<I", _PIVOT_VALUES_FIELD_C if i == PIVOT_VALUES_FIELD else _uint(i, "index", role="position")
                    )
                    for i in indices
                )
                LIB.write_bytes(arr_ptr, buf)
            _check(
                fn(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    arr_ptr,
                    _uint(len(indices), "count"),
                )
            )

    def get_row_field_order(self) -> List[int]:
        """Return the row-axis field order (the list :meth:`set_row_field_order` takes)."""
        return self._get_field_order(LIB.fm_sheet_get_pivot_row_field_order)

    def set_row_field_order(self, fields: Sequence[PivotFieldRef]) -> None:
        """Replace the row-axis field order with ``fields``, each a field index or a cache field name.

        The list is the axis's whole membership: listed fields move onto the
        row axis, and fields left out come off it. Each field must be below
        the pivot's field count and may appear once; pass an empty list to
        clear. ``PIVOT_VALUES_FIELD`` (``-2``) places the Σ Values level.

        A value filter moves with its field between the row and column axes. A
        field left out keeps its data fields and filters, its value filters
        filtering nothing until it is back on the row or column axis. A field
        sorted by the values of one item of a field that this call moves onto
        or takes off the axis goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``fields`` is not a sequence (a set, dict or generator included) or an element is neither
            an integer nor a string.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        self._set_field_order(LIB.fm_sheet_set_pivot_row_field_order, fields)

    def get_column_field_order(self) -> List[int]:
        """Return the column-axis field order. Same contract as rows."""
        return self._get_field_order(LIB.fm_sheet_get_pivot_column_field_order)

    def set_column_field_order(self, fields: Sequence[PivotFieldRef]) -> None:
        """Replace the column-axis field order with ``fields`` (indices or cache field names).

        Same contract as :meth:`set_row_field_order`.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``fields`` is not a sequence (a set, dict or generator included) or an element is neither
            an integer nor a string.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        self._set_field_order(LIB.fm_sheet_set_pivot_column_field_order, fields)

    def get_page_field_order(self) -> List[int]:
        """Return the page-axis field order (the list :meth:`set_page_field_order` takes)."""
        return self._get_field_order(LIB.fm_sheet_get_pivot_page_field_order)

    def set_page_field_order(self, fields: Sequence[PivotFieldRef]) -> None:
        """Replace the page-axis field order with ``fields``, each a field index or a cache field name.

        The list is the axis's whole membership: listed fields move onto the
        page axis, and fields left out come off it. Each index must be below
        the pivot's field count and may appear once; pass an empty list to
        clear. ``PIVOT_VALUES_FIELD`` is never a page field and raises
        ``InvalidArgumentError``.

        The value filters of a field this call newly puts on the page axis are removed, and a field
        sorted by the values of one of its items goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``fields`` is not a sequence (a set, dict or generator included) or an element is neither
            an integer nor a string.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        self._set_field_order(LIB.fm_sheet_set_pivot_page_field_order, fields)

    # -- Data fields -------------------------------------------------------
    def list_data_fields(self) -> List[PivotDataField]:
        """Every data field of the pivot, in order; a data field's position is its ``data_field_index``."""
        h, sheet, pivot_index = self._locate()
        count = _read_count(
            LIB.fm_sheet_get_pivot_data_field_count,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
        )
        return [self._data_field_at((h, sheet, pivot_index), i) for i in range(count)]

    def get_data_field(self, data_field_index: int) -> PivotDataField:
        """Read data field ``data_field_index``; the element :meth:`list_data_fields` holds there.

        Raises:
          IndexOutOfRangeError: when ``data_field_index`` is past the last data field.
        """
        return self._data_field_at(self._locate(), data_field_index)

    @staticmethod
    def _data_field_at(located: Tuple[int, int, int], data_field_index: int) -> PivotDataField:
        """Read data field ``data_field_index`` in the shape :meth:`add_data_field` accepts."""
        h, sheet, pivot_index = located
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_DATA_FIELD_SPEC)
            _check(
                LIB.fm_sheet_get_pivot_data_field_at(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(data_field_index, "data_field_index", role="position"),
                    ptr,
                )
            )
            d = S.PIVOT_DATA_FIELD_SPEC.unpack(LIB, ptr)
            return PivotDataField(
                name=LIB.read_cstr(d["name"]),
                field_index=d["field_index"],
                aggregation=_enum(PivotAggregation, d["aggregation"]),
                number_format=LIB.read_cstr(d["number_format"]) or None,
                show_as=_enum(PivotShowValuesAs, d["show_as"]),
                show_as_base_field=d["show_as_base_field"] if d["has_show_as_base_field"] else None,
                show_as_base_item=d["show_as_base_item"] if d["has_show_as_base_item"] else None,
            )

    def _pack_data_field_spec(self, spec: PivotDataFieldInput, field_index: int, scope: _ArgScope) -> int:
        ptr = scope.struct(S.PIVOT_DATA_FIELD_SPEC)
        S.PIVOT_DATA_FIELD_SPEC.pack(
            LIB,
            ptr,
            {
                "field_index": _uint(field_index, "spec.field_index", role="position"),
                "aggregation": _sint(
                    PivotAggregation.SUM if spec.aggregation is None else spec.aggregation, "spec.aggregation"
                ),
                "show_as": _sint(PivotShowValuesAs.NORMAL if spec.show_as is None else spec.show_as, "spec.show_as"),
                "has_show_as_base_field": 0 if spec.show_as_base_field is None else 1,
                "show_as_base_field": 0
                if spec.show_as_base_field is None
                else _uint(
                    self._field_index(spec.show_as_base_field, "spec.show_as_base_field"),
                    "spec.show_as_base_field",
                    role="position",
                ),
                "has_show_as_base_item": 0 if spec.show_as_base_item is None else 1,
                "show_as_base_item": 0
                if spec.show_as_base_item is None
                else _uint(spec.show_as_base_item, "spec.show_as_base_item", role="position"),
            },
        )
        S.write_str_field(
            LIB, ptr, S.PIVOT_DATA_FIELD_SPEC, "name", spec.name, scope, path="spec.name", allow_empty=True
        )
        S.write_str_field(
            LIB,
            ptr,
            S.PIVOT_DATA_FIELD_SPEC,
            "number_format",
            spec.number_format,
            scope,
            path="spec.number_format",
            allow_empty=True,
        )
        return ptr

    def add_data_field(self, spec: PivotDataFieldInput) -> int:
        """Append a data-field entry; return its index.

        An omitted or ``None`` ``spec.name`` is derived from the workbook profile,
        as :meth:`get_data_field_default_name` reports it; ``""`` is an empty
        caption.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``spec`` is not a :class:`PivotDataFieldInput`.
          AlreadyExistsError: when a given ``spec.name`` is another data field's
            name, an empty or blank one included, or a field's name; nothing changes.
            ``set_data_field`` lets an entry keep the name it already holds.
          InvalidArgumentError: when a given ``spec.name`` is longer than 255 UTF-16 code units, unless the entry
            :meth:`set_data_field` replaces holds it, or for a new ``spec.number_format`` Excel does not accept
            (see :meth:`WorkbookOoxml.add_number_format`).
          FormulonError: if calculation fails, with ``StatusCode.PRECONDITION_FAILED`` for a
            ``spec.number_format`` :meth:`WorkbookOoxml.add_number_format` refuses at a full table, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        _require_record(spec, (PivotDataFieldInput, PivotDataField), "spec", "PivotDataFieldInput")
        field_index = self._field_index(spec.field_index, "spec.field_index")
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            ptr = self._pack_data_field_spec(spec, field_index, scope)
            _check(
                LIB.fm_sheet_add_pivot_data_field(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                    out,
                )
            )
            return LIB.read_u32(out)

    def set_data_field(self, data_field_index: int, spec: PivotDataFieldInput) -> None:
        """Replace the data-field entry at ``data_field_index`` in place.

        An omitted or ``None`` ``spec.name`` is derived as in :meth:`add_data_field`.
        A field sorted by this entry stays sorted by it. If the entry has no
        caption and an earlier entry has the same source field, no name
        reaches it and the field goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: as in :meth:`add_data_field`.
          AlreadyExistsError: as in :meth:`add_data_field`.
          InvalidArgumentError: as in :meth:`add_data_field`.
          FormulonError: as in :meth:`add_data_field`.
        """
        _require_record(spec, (PivotDataFieldInput, PivotDataField), "spec", "PivotDataFieldInput")
        field_index = self._field_index(spec.field_index, "spec.field_index")
        h, sheet, pivot_index = self._locate()
        with _ArgScope() as scope:
            ptr = self._pack_data_field_spec(spec, field_index, scope)
            _check(
                LIB.fm_sheet_set_pivot_data_field(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(data_field_index, "data_field_index", role="position"),
                    ptr,
                )
            )

    def get_data_field_default_name(
        self,
        field_index: PivotFieldRef,
        aggregation: PivotAggregation,
        exclude_data_field: Optional[int] = None,
    ) -> str:
        """Return the name a new data field over ``field_index`` and ``aggregation`` would get, without adding one.

        ``exclude_data_field`` is the entry :meth:`set_data_field` would
        replace, whose name is not counted as taken; ``None`` for a new data
        field. A default name can pass 255 UTF-16 code units, which a given
        ``spec.name`` may not.
        """
        field_index = self._field_index(field_index)
        h, sheet, pivot_index = self._locate()
        exclude = (
            _PIVOT_NO_DATA_FIELD if exclude_data_field is None else _uint(exclude_data_field, "exclude_data_field")
        )
        return _read_cstr_out(
            LIB.fm_sheet_get_pivot_data_field_default_name,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
            _uint(field_index, "field_index", role="position"),
            _sint(aggregation, "aggregation"),
            exclude,
        )

    def clear_data_fields(self) -> None:
        """Drop every data-field entry from the pivot.

        The value filters scoring a removed data field are removed too, and a
        field sorted by one goes back to manual order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_clear_pivot_data_fields(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(pivot_index, "pivot_index", role="position")
            )
        )

    # -- Filters -----------------------------------------------------------
    def list_filters(self) -> List[PivotFilter]:
        """Every listed filter of the pivot, in order; a filter's position is its ``filter_index``.

        The filter list is saved as the definition's ``<filters>`` block. Every
        entry of a loaded block whose type the engine enumerates appears here,
        naming its field by index, and :meth:`clear_filters` /
        :meth:`remove_filter` remove it. Only entries the model cannot express
        (an unknown type, a member-property or OLAP measure filter, criteria
        that do not decode) are not listed; they filter nothing and are saved
        verbatim in their original position.

        A value filter on a field that is not on the row or column axis is
        listed and saved but filters nothing.
        """
        h, sheet, pivot_index = self._locate()
        count = _read_count(
            LIB.fm_sheet_get_pivot_filter_count,
            h,
            _uint(sheet, "sheet_index", role="sheet"),
            _uint(pivot_index, "pivot_index", role="position"),
        )
        return [self._filter_at((h, sheet, pivot_index), i) for i in range(count)]

    def get_filter(self, filter_index: int) -> PivotFilter:
        """Read filter ``filter_index``; the element :meth:`list_filters` holds there.

        Raises:
          IndexOutOfRangeError: when ``filter_index`` is past the last filter.
        """
        return self._filter_at(self._locate(), filter_index)

    @staticmethod
    def _filter_at(located: Tuple[int, int, int], filter_index: int) -> PivotFilter:
        """Read the filter at ``filter_index`` without mutating it."""
        h, sheet, pivot_index = located
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_FILTER_SPEC)
            _check(
                LIB.fm_sheet_get_pivot_filter_at(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    _uint(filter_index, "filter_index", role="position"),
                    ptr,
                )
            )
            d = S.PIVOT_FILTER_SPEC.unpack(LIB, ptr)
            return PivotFilter(
                field_index=d["field_index"],
                kind=_enum(PivotFilterKind, d["kind"]),
                value=_decode_pivot_filter_operand(d, "value"),
                value_high=_decode_pivot_filter_operand(d, "value_high"),
                data_field_index=d["data_field_index"],
            )

    def add_filter(self, spec: Union[PivotFilterInput, PivotFilter]) -> int:
        """Append a filter to the pivot and return its index; it is saved with it. See :meth:`list_filters`.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``spec`` is neither a :class:`PivotFilterInput` nor a :class:`PivotFilter`, or leaves a
            required field ``None``.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        _require_record(spec, (PivotFilterInput, PivotFilter), "spec", "PivotFilterInput or a PivotFilter")
        field_index = self._field_index(spec.field_index, "spec.field_index")
        h, sheet, pivot_index = self._locate()
        operands = _encode_pivot_filter_operands(spec)
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_FILTER_SPEC)
            S.PIVOT_FILTER_SPEC.pack(
                LIB,
                ptr,
                {
                    "field_index": _uint(field_index, "spec.field_index", role="position"),
                    "kind": _sint(spec.kind, "spec.kind"),
                    "data_field_index": _uint(
                        0 if spec.data_field_index is None else spec.data_field_index,
                        "spec.data_field_index",
                        role="position",
                    ),
                    "value_kind": _sint(operands["value_kind"], "value_kind"),
                    "value_int": _sint(operands.get("value_int", 0), "value_int"),
                    "value_double": float(operands.get("value_double", 0.0)),
                    "value_high_kind": _sint(operands["value_high_kind"], "value_high_kind"),
                    "value_high_int": _sint(operands.get("value_high_int", 0), "value_high_int"),
                    "value_high_double": float(operands.get("value_high_double", 0.0)),
                },
            )
            for name in ("value_text", "value_high_text"):
                S.write_str_field(
                    LIB,
                    ptr,
                    S.PIVOT_FILTER_SPEC,
                    name,
                    operands.get(name),
                    scope,
                    path=f"spec.{name[: -len('_text')]}",
                    allow_empty=True,
                )
            out = scope.out_ptr()
            _check(
                LIB.fm_sheet_add_pivot_filter(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(pivot_index, "pivot_index", role="position"),
                    ptr,
                    out,
                )
            )
            return LIB.read_u32(out)

    def remove_filter(self, filter_index: int) -> None:
        """Remove the filter at ``filter_index``.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_remove_pivot_filter(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(pivot_index, "pivot_index", role="position"),
                _uint(filter_index, "filter_index", role="position"),
            )
        )

    def clear_filters(self) -> None:
        """Drop every listed filter from the pivot.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, pivot_index = self._locate()
        _check(
            LIB.fm_sheet_clear_pivot_filters(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(pivot_index, "pivot_index", role="position")
            )
        )


def _show_details_coordinate_form(self, row: int, col: int) -> Sheet: ...


Pivot.show_details.__signature__ = inspect.signature(_show_details_coordinate_form)  # type: ignore[attr-defined]
del _show_details_coordinate_form

_install_workbook_locks(Pivot)

# Bound last so `typing.get_type_hints` resolves the handle types the annotations above name; those modules
# import this one.
from ._pivot_cache import PivotCache  # noqa: E402
from ._sheet import Sheet  # noqa: E402
