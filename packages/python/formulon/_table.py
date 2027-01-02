"""The :class:`Table` handle: every operation that targets one worksheet table of a workbook.

A :class:`~formulon.Workbook` hands out one :class:`Table` per table and keeps it
pointing at the same table as the table list changes; see :class:`Table`.
"""

from __future__ import annotations

from typing import Mapping, Optional, Sequence, Tuple, Union

from . import _structs as S
from ._auto_filter import _normalize_auto_filter, _read_auto_filter
from ._c import (
    LIB,
    FormulonError,
    _argument_message,
    _call_message,
    _member_context,
    _NoCopy,
    _refuse_none_keys,
    _require_bool,
    _require_record,
    _uint,
)
from ._status import StatusCode
from ._workbook import (
    _PATCH_CLEAR,
    _PATCH_SET,
    UNCHANGED,
    AutoFilter,
    AutoFilterEval,
    AutoFilterInput,
    CellRect,
    SheetRect,
    TableColumn,
    TableColumnPatch,
    TableProperties,
    TableStyleOptions,
    TableTotalsRowFunction,
    Unchanged,
    _ArgScope,
    _check,
    _decode_cell_rect_at,
    _encode_table_column_patch,
    _install_workbook_locks,
    _pack_cell_rect_at,
)

__all__ = ["Table", "TableTotalsRowFunction"]

_STYLE_TOGGLES = ("show_first_column", "show_last_column", "show_row_stripes", "show_column_stripes")


class Table(_NoCopy):
    """One worksheet table of a :class:`Sheet`.

    Obtain a handle from :meth:`Sheet.table`, :meth:`Sheet.list_tables`,
    :meth:`Sheet.add_table` or :meth:`Workbook.table`. A workbook hands out
    one handle per table, so every lookup of the same table returns the same
    object. The handle follows its table when tables are added or removed,
    rows or columns are edited, or the table is renamed. Once the table is
    removed (directly, or with its sheet), every operation except reading
    :attr:`workbook` raises :class:`NotFoundError`. Remove a table with
    :meth:`Sheet.remove_table`.
    """

    __slots__ = ("_workbook", "_runtime_id")

    def __init__(self, *args: object, **kwargs: object) -> None:
        raise TypeError("obtain a Table from Sheet.table(), Sheet.add_table() or Workbook.table()")

    @classmethod
    def _new(cls, workbook: Workbook, runtime_id: int) -> "Table":
        handle = object.__new__(cls)
        handle._workbook = workbook
        handle._runtime_id = runtime_id
        return handle

    @property
    def workbook(self) -> Workbook:
        """The workbook this table belongs to."""
        return self._workbook

    @property
    def sheet(self) -> Sheet:
        """The sheet the table lives on.

        Raises:
          NotFoundError: when the table was removed.
          WorkbookClosedError: when the workbook is closed.
        """
        return self._workbook.sheet(self._locate()[1])

    @property
    def index(self) -> int:
        """The table's current index on its sheet (its position in :meth:`Sheet.list_tables`).

        Raises:
          NotFoundError: when the table was removed.
          WorkbookClosedError: when the workbook is closed.
        """
        return self._locate()[2]

    @property
    def name(self) -> str:
        """The table's current name: the name formulas and :meth:`Workbook.table` use.

        Raises:
          NotFoundError: when the table was removed.
          WorkbookClosedError: when the workbook is closed.
        """
        h, sheet, index = self._locate()
        return self._name(h, sheet, index)

    def __repr__(self) -> str:
        try:
            h, sheet, index = self._locate()
        except MemoryError:
            raise
        except FormulonError:
            return "Table(removed)"
        return f"Table(sheet={sheet}, index={index}, name={self._name(h, sheet, index)!r})"

    def _locate(self) -> Tuple[int, int, int]:
        """The workbook handle, the sheet index and the table's current index, resolved from its runtime id."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            sheet_ptr = scope.out_ptr()
            index_ptr = scope.out_ptr()
            status = LIB.fm_workbook_resolve_table_runtime_id(
                h, _uint(self._runtime_id, "runtime_id"), sheet_ptr, index_ptr
            )
            if status == StatusCode.NOT_FOUND:
                raise FormulonError(StatusCode.NOT_FOUND, _call_message("the table was removed"), "")
            _check(status)
            return h, LIB.read_u32(sheet_ptr), LIB.read_u32(index_ptr)

    @staticmethod
    def _name(h: int, sheet: int, index: int) -> str:
        """The name of the table at ``(sheet, index)``."""
        with _ArgScope() as scope:
            info_ptr = scope.struct(S.TABLE_INFO)
            _check(
                LIB.fm_sheet_get_table_at(
                    h, _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position"), info_ptr
                )
            )
            return LIB.read_cstr(S.TABLE_INFO.unpack(LIB, info_ptr)["name"])

    # -- Properties --------------------------------------------------------
    def get_properties(self) -> TableProperties:
        """Read the table's name, range, header / totals flags and columns."""
        from ._workbook import TableProperties

        h, sheet, index = self._locate()
        sheet_arg, index_arg = _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position")
        with _ArgScope() as scope:
            info_ptr = scope.struct(S.TABLE_INFO)
            column_ptr = scope.struct(S.TABLE_COLUMN_INFO)
            _check(LIB.fm_sheet_get_table_at(h, sheet_arg, index_arg, info_ptr))
            info = S.TABLE_INFO.unpack(LIB, info_ptr)
            name = LIB.read_cstr(info["name"])
            rect = _decode_cell_rect_at(info_ptr + S.TABLE_INFO.offsets["range"][1])
            columns = []
            for c in range(info["column_count"]):
                S.zero_struct(LIB, S.TABLE_COLUMN_INFO, column_ptr)
                _check(
                    LIB.fm_sheet_get_table_column_at(
                        h, sheet_arg, index_arg, _uint(c, "column", role="position"), column_ptr
                    )
                )
                col = S.TABLE_COLUMN_INFO.unpack(LIB, column_ptr)
                columns.append(
                    TableColumn(
                        name=LIB.read_cstr(col["name"]),
                        totals_row_function=col["totals_row_function"],
                        totals_row_label=LIB.read_optional_cstr(col["totals_row_label"]),
                        totals_row_formula=LIB.read_optional_cstr(col["totals_row_formula"]),
                        calculated_formula=LIB.read_optional_cstr(col["calculated_formula"]),
                    )
                )
            return TableProperties(
                name=name,
                range=SheetRect(sheet=sheet, rect=rect),
                header_row=info["header_row_count"] != 0,
                totals_row=info["totals_row_count"] != 0,
                columns=columns,
            )

    def update(
        self,
        *,
        range: Union[SheetRect, CellRect, str, Unchanged] = UNCHANGED,
        header_row: Union[bool, Unchanged] = UNCHANGED,
        totals_row: Union[bool, Unchanged] = UNCHANGED,
        columns: Union[Sequence[Union[TableColumnPatch, TableColumn]], Unchanged] = UNCHANGED,
    ) -> None:
        """Update the table's range, header / totals rows and columns; an omitted argument keeps its setting.

        ``range`` is a :class:`CellRect`, an A1 range (``"A1:C5"``,
        optionally sheet-qualified) or a :class:`SheetRect`; it must lie on
        the table's sheet, overlap the table and start where the table
        starts once the header and totals toggles apply, or the update raises
        ``InvalidArgumentError``. It may change the table's width, as Excel's Resize Table does: columns
        added on the right are named from their header cells' displayed text
        (a repeated name takes ``<name>2`` on), a blank header cell or a table
        without a header row taking the next default name, written into the
        header cell as text; content already on the totals row under an added
        column becomes its totals setting (a number or a boolean its label, as
        text), unless ``columns`` gives the column one; columns dropped from either side leave their
        cells, formulas and totals cells as plain cells, the calculated-column
        mark going with the column, and every structured reference naming a
        dropped column becomes ``#REF!``. A range adding columns on the left
        raises ``InvalidArgumentError``, one adding a column over spill output
        :class:`FormulonError` with ``StatusCode.PRECONDITION_FAILED``. So does a range that overlaps another table,
        a PivotTable, a data table, a multi-cell array formula or a merged range. A range that leaves no data row
        between the header and totals rows raises ``InvalidArgumentError``; one that drops data rows while the table's
        AutoFilter has criteria hiding a data row raises :class:`FormulonError` with
        ``StatusCode.PRECONDITION_FAILED`` (an update that turns ``header_row`` off drops the filter first and is not
        refused). A new range on a table whose creation shifted cells down to make room for its data row also raises
        :class:`FormulonError` with ``StatusCode.PRECONDITION_FAILED`` while the table still records that shift.
        With a totals row, a range ending on another row moves the totals row to its last row: a shrink moves the
        dropped data rows below it and a grow moves the rows it takes in up into the data, references to the moved cells
        following them. Such a resize raises :class:`FormulonError` with ``StatusCode.PRECONDITION_FAILED`` while the
        cells it moves hold a merged range, a PivotTable, another table or part of a multi-cell array formula or data
        table (a column dropped on the left moves with the kept ones unless a column also drops on the right, so on a
        grow the moved cells include its cells below the old totals row), and a shrink also when the rows it drops do
        not fit below the old totals row. The update is all-or-nothing. Rename with :meth:`rename` and change the style
        with :meth:`update_style_options`.

        A cell write beside the table can also grow it (see
        :meth:`Sheet.set_value` and :meth:`Sheet.set_values`). Only a table
        with a header row grows; one with a totals row grows only by columns.
        It does not grow when a cell the grown range newly covers outside the
        write holds a value, a formula or spill output, when the write also
        meets another table's added column or row, when the grown range would
        overlap a merged range, table, PivotTable, array formula or data table,
        or on a protected sheet. Blank writes never grow a table and clearing
        never shrinks one. A host that snapshots a write for undo reads the
        table's range too (:meth:`get_properties`) and restores it with
        ``update(range=...)``.

        Turning ``header_row`` off deletes the header cells, shrinks the range by its top row, drops the AutoFilter
        with its criteria, shows the rows they hid and keeps the column names; while it is off a ``[#Headers]`` reference evaluates to ``#REF!``. Turning it
        on writes the names into the row above the data and grows the range up when that row is empty in the
        table's columns; when it is occupied the table's columns shift down one row (as
        :meth:`Sheet.insert_cells` with ``DOWN``) and the names go into the freed row.

        With ``range`` and a toggle in one call the toggle applies first (header, then totals) and ``range`` is
        checked against the toggled shape; a ``range`` whose first row disagrees raises
        ``InvalidArgumentError``. Any refusal leaves the whole call unapplied.

        Turning ``totals_row`` on inserts one row below the table (the table's columns shift down, as
        :meth:`Sheet.insert_cells` with ``DOWN``); the data rows are kept. A table that has never shown its
        totals row, or lost it to a row delete, gets fresh defaults there (the first column's label in the
        profile language; the last column a sum when every data cell is a non-date number, else a count; a
        one-column table gets the function only); otherwise each column's saved settings are restored. If
        something straddles the table's columns below it (a merge, another table, a PivotTable, an array
        formula, a data table), nothing shifts and the row directly below is used instead when it is free (no
        value, formula, spill output, merge or table cell; format-only cells count as free), else the call is
        refused. Turning it off first checks that no formula or defined name references the totals row (a range
        meeting it, or a ``[#Totals]`` / ``[#All]`` structured reference) and refuses if one does; it then
        shrinks the table by one row and shifts the cells below up. If something straddles the table's columns
        below, the old totals row is only emptied and nothing shifts. The per-column settings are kept for the
        next time it is turned on.

        ``columns`` is a sequence of :class:`TableColumnPatch` (a :class:`TableColumn` read back is accepted, its ``name``
        ignored), applied after the range, header and totals rows, so a column's totals settings take effect on
        the totals row the update leaves: element ``i`` patches column ``i``. The sequence may be shorter than the
        table's column count after ``range`` and an element with every field unchanged changes nothing; a longer
        one raises ``IndexOutOfRangeError``. Every element is checked against the table's final shape before anything
        changes:
        an empty label, formula or ``calculated_formula``, the custom function without a formula, or a
        ``calculated_formula`` that is an array or dynamic-array formula or whose references would leave the grid in
        the last data row raises ``InvalidArgumentError``, and a formula that does not parse raises its parser error;
        one naming a column its table lacks, a column ``range`` adds included, fails with
        ``StatusCode.PARSER_INVALID_STRUCT_REF``. A column's own formula as read is kept unchecked.
        A resize first gives each unmarked column the calculated-column mark its cells imply and fills the blank
        cells of a marked one in the added rows.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when a flag is not a ``bool``, ``range`` has the wrong
            type (``None`` included), or ``columns`` is not a sequence of :class:`TableColumnPatch`.
          FormulaSyntaxError: when ``range`` is text that is not an A1 reference.
          FormulonError: with ``StatusCode.INVALID_ARGUMENT`` when ``range``
            names another sheet, does not overlap the table,
            does not start where the table starts once the toggles apply, adds
            columns on its left or leaves no data row between the header and totals rows; or when an
            element of ``columns`` sets
            ``calculated_formula`` on a column ``range`` adds.
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` when turning the header
            row off leaves no data row, or the shift for turning it on cannot be made;
            when turning the totals row on finds the row below occupied while something
            straddles the table's columns, or the table on the last grid row; or when
            turning it off finds a formula or defined name referencing the totals row;
            or when ``range`` overlaps another table, a PivotTable, a data table, a multi-cell array formula or a
            merged range, adds a column over spill output, drops data rows while the table's
            AutoFilter has criteria hiding a data row, is given for a table that still records the cells its creation
            shifted down, moves a totals row while the cells it moves hold a merged range,
            a PivotTable, another table or part of a multi-cell array formula or data table, or drops more rows than fit
            below the old totals row.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        _refuse_none_keys({"range": range, "header_row": header_row, "totals_row": totals_row, "columns": columns})
        for key, flag in (("header_row", header_row), ("totals_row", totals_row)):
            if flag is not UNCHANGED:
                _require_bool(flag, key)
        if range is not UNCHANGED and not isinstance(range, str):
            _require_record(range, (SheetRect, CellRect), "range", "string, a CellRect or a SheetRect")
        if columns is not UNCHANGED:
            if isinstance(columns, (str, bytes)) or not isinstance(columns, Sequence):
                raise TypeError(_argument_message("columns", "must be a sequence of TableColumnPatch"))
            for i, entry in enumerate(columns):
                if not isinstance(entry, (Mapping, TableColumn)):
                    raise TypeError(_argument_message(f"columns[{i}]", "must be a TableColumnPatch"))
        h, sheet, index = self._locate()
        values = {}
        if range is not UNCHANGED:
            values["range_op"] = _PATCH_SET
        for key, flag in (("header_row", header_row), ("totals_row", totals_row)):
            if flag is not UNCHANGED:
                values[key + "_op"] = _PATCH_SET
                values[key] = int(flag)
        with _ArgScope() as scope:
            ptr = scope.struct(S.TABLE_PATCH)
            if range is not UNCHANGED:
                _pack_cell_rect_at(ptr + S.TABLE_PATCH.offsets["range"][1], self._range_rect(range, sheet), "range")
            if columns is not UNCHANGED:
                values["columns_op"] = _PATCH_SET
                values["columns"] = self._pack_column_patches(scope, columns)
                values["columns_count"] = _uint(len(columns), "count")
            raw = bytearray(LIB.read_bytes(ptr, S.TABLE_PATCH.size))
            S.TABLE_PATCH.pack_into(raw, 0, values)
            LIB.write_bytes(ptr, bytes(raw))
            _check(
                LIB.fm_sheet_update_table(
                    h, _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position"), ptr
                )
            )

    @staticmethod
    def _pack_column_patches(scope: _ArgScope, columns: Sequence[Union[TableColumnPatch, TableColumn]]) -> int:
        """The engine-memory array of ``fm_table_column_patch_t`` for ``columns``; 0 for none."""
        if not columns:
            return 0
        layout = S.TABLE_COLUMN_PATCH
        raw = bytearray(layout.size * len(columns))
        for i, entry in enumerate(columns):
            layout.pack_into(raw, i * layout.size, _encode_table_column_patch(entry, scope, i))
        ptr = scope.alloc(len(raw))
        LIB.write_bytes(ptr, bytes(raw))
        return ptr

    def _range_rect(self, range: Union[SheetRect, CellRect, str], sheet: int) -> CellRect:
        """The rectangle ``range`` names, which must lie on sheet index ``sheet``."""
        if isinstance(range, CellRect):
            return range
        if isinstance(range, SheetRect):
            target, rect = _uint(range.sheet, "range.sheet", role="sheet"), range.rect
        else:
            ref = self._workbook.parse_reference(range)
            rect = ref.range
            target = sheet
            if ref.sheet_name is not None:
                target = self._workbook._find_sheet(ref.sheet_name, path="range")
                if target is None:
                    raise FormulonError(
                        StatusCode.NOT_FOUND,
                        _argument_message("range", "names no sheet of this workbook"),
                        _member_context("range", range),
                    )
        if target != sheet:
            raise FormulonError(
                StatusCode.INVALID_ARGUMENT,
                _argument_message("range", "must be on the table's sheet"),
                f"sheet_index={sheet}",
            )
        return rect

    def rename(self, name: str) -> None:
        """Rename the table.

        A name that collides with another table's as sheet names do (ignoring case and width) raises
        ``AlreadyExistsError``, an empty or malformed one
        ``InvalidArgumentError``. A new name that is, or starts with, a reference in the
        profile locale's R1C1 letters (de ``Z1S1``) is refused the same way; renaming to the
        table's own name stays allowed, so a case-only rename works. Structured references to the old name are
        rewritten in cell, defined-name, conditional-format, validation and
        chart formulas (a bare table name used as a reference is not).
        """
        h, sheet, index = self._locate()
        with _ArgScope() as scope:
            _check(
                LIB.fm_sheet_rename_table(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(index, "table_index", role="position"),
                    scope.cstr(name, path="name"),
                )
            )

    # -- Style -------------------------------------------------------------
    def get_style_options(self) -> Optional[TableStyleOptions]:
        """Return the table's style name and toggles, or ``None`` without a style element."""
        h, sheet, index = self._locate()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.TABLE_STYLE_OPTIONS)
            _check(
                LIB.fm_sheet_get_table_style_options(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(index, "table_index", role="position"),
                    present,
                    ptr,
                )
            )
            if LIB.read_i32(present) == 0:
                return None
            d = S.TABLE_STYLE_OPTIONS.unpack(LIB, ptr)
            return TableStyleOptions(
                style_name=LIB.read_optional_cstr(d["style_name"]),
                show_first_column=d["show_first_column"] != 0,
                show_last_column=d["show_last_column"] != 0,
                show_row_stripes=d["show_row_stripes"] != 0,
                show_column_stripes=d["show_column_stripes"] != 0,
            )

    def update_style_options(
        self,
        *,
        style_name: Union[str, None, Unchanged] = UNCHANGED,
        show_first_column: Union[bool, Unchanged] = UNCHANGED,
        show_last_column: Union[bool, Unchanged] = UNCHANGED,
        show_row_stripes: Union[bool, Unchanged] = UNCHANGED,
        show_column_stripes: Union[bool, Unchanged] = UNCHANGED,
    ) -> None:
        """Update the table's style name and toggles; an omitted argument keeps its setting.

        ``style_name=None`` removes the style name; ``""``, a custom style that does not apply to tables and a
        built-in slicer style (``SlicerStyleLight1``, ...) raise ``InvalidArgumentError``; a new ``style_name`` keeps
        the four toggles. The update is all-or-nothing.

        Raises:
          TypeError: when a toggle is not a ``bool`` (``None`` included) or
            ``style_name`` is neither a ``str`` nor ``None``.
        """
        toggles = {
            "show_first_column": show_first_column,
            "show_last_column": show_last_column,
            "show_row_stripes": show_row_stripes,
            "show_column_stripes": show_column_stripes,
        }
        _refuse_none_keys(toggles)
        for key, value in toggles.items():
            if value is not UNCHANGED:
                _require_bool(value, key)
        if style_name is not UNCHANGED and style_name is not None and not isinstance(style_name, str):
            raise TypeError(_argument_message("style_name", "must be a string"))
        h, sheet, index = self._locate()
        with _ArgScope() as scope:
            ptr = scope.struct(S.TABLE_STYLE_OPTIONS_PATCH)
            values = {}
            if style_name is None:
                values["style_name_op"] = _PATCH_CLEAR
            elif style_name is not UNCHANGED:
                values["style_name_op"] = _PATCH_SET
                values["style_name"] = scope.cstr(style_name, path="style_name")
            for key in _STYLE_TOGGLES:
                if toggles[key] is not UNCHANGED:
                    values[key + "_op"] = _PATCH_SET
                    values[key] = int(_require_bool(toggles[key], key))
            S.TABLE_STYLE_OPTIONS_PATCH.pack(LIB, ptr, values)
            _check(
                LIB.fm_sheet_update_table_style_options(
                    h, _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position"), ptr
                )
            )

    # -- Columns -----------------------------------------------------------
    def rename_column(self, column: int, name: str) -> str:
        """Rename column ``column`` (0-based) and return its final name.

        As typing over the header cell does: an empty ``name`` takes the
        profile's ``Column<N>`` (``列<N>``) with the lowest unused N. If
        ``name`` collides with another column's as sheet names do (ignoring
        case and width), the column further right of the two gains its own
        name plus the lowest unused N >= 2: this column, or the other one when
        it lies to the right, which then changes name while this column keeps
        ``name``. Anything else is kept verbatim. Structured references to a
        renamed column through this table are rewritten in cell,
        totals-row and defined-name formulas and chart series. Writing a
        value to a header cell (``set_text``, ``set_number``, ...) renames the
        same way.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, index = self._locate()
        with _ArgScope() as scope:
            name_ptr = scope.cstr(name, path="name")
            out = scope.out_ptr()
            _check(
                LIB.fm_sheet_rename_table_column(
                    h,
                    _uint(sheet, "sheet_index", role="sheet"),
                    _uint(index, "table_index", role="position"),
                    _uint(column, "column", role="position"),
                    name_ptr,
                    out,
                )
            )
            return LIB.read_cstr(LIB.read_u32(out))

    # -- Inserting rows and columns -----------------------------------------
    def insert_rows(self, first: Optional[int] = None, last: Optional[int] = None) -> None:
        """Insert data rows into the table, as ListRows.Add does.

        The cells of the table's columns from the first new row downwards move
        down, the cells of other columns stay, and the table grows by the
        span. Every calculated column's formula is written into the new rows
        with its relative references moved along; other columns stay blank.
        Structured references and the table's AutoFilter follow the new
        extent.

        Called with neither argument it appends one row, above the totals row
        when the table has one. With ``first`` alone it inserts one row at
        ``first``.

        Args:
          first: the 0-based data-row position of the first new row; the
            data-row count appends. Defaults to the data-row count.
          last: the 0-based data-row position of the last new row, not below
            ``first``; the span is inclusive. Defaults to ``first``. May be
            given only together with ``first``.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``first`` or ``last`` is not an integer, or ``last``
            is given without ``first``.
          IndexOutOfRangeError: when ``first`` is negative or past the
            data-row count.
          InvalidArgumentError: when ``last`` is negative or below ``first``,
            or the span reaches past the last sheet row.
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` when a
            PivotTable lies in the shift path, a multi-cell array formula or
            data table is cut by the band, or a value, formula, note, fill,
            border, merge or the table itself would be pushed past the last
            sheet row; the workbook is unchanged.
          NotFoundError: when the table was removed.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, index = self._locate()
        data_rows, _ = self._extent(h, sheet, index)
        first, last = self._insert_span(first, last, data_rows)
        _check(
            LIB.fm_sheet_insert_table_rows(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(index, "table_index", role="position"),
                _uint(first, "first", role="position"),
                # An omitted last is first, a position; an explicit one was checked as a coordinate above.
                _uint(last, "last", role="position"),
            )
        )

    def insert_columns(self, first: Optional[int] = None, last: Optional[int] = None) -> None:
        """Insert columns into the table, as ListColumns.Add does.

        The cells of the table's rows (header through totals row) from the
        first new column rightwards move right, the cells of other rows stay,
        and the table grows by the span. Each new column is named from its
        left neighbour (``Q2`` gives ``Q3``; a name without trailing digits,
        or no left neighbour, takes the profile's ``Column<N>`` / ``列<N>``
        with the lowest free N) and the name is written to the header cell
        when the table has a header row; the data and totals cells stay blank.

        Called with neither argument it appends one column after the last.
        With ``first`` alone it inserts one column at ``first``.

        Args:
          first: the 0-based table-column position of the first new column;
            the column count appends. Defaults to the column count.
          last: the 0-based table-column position of the last new column, not
            below ``first``; the span is inclusive. Defaults to ``first``. May
            be given only together with ``first``.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError, IndexOutOfRangeError, InvalidArgumentError: as
            :meth:`insert_rows`, with the last sheet column as the bound.
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` as
            :meth:`insert_rows`, if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
          NotFoundError: when the table was removed.
        """
        h, sheet, index = self._locate()
        _, column_count = self._extent(h, sheet, index)
        first, last = self._insert_span(first, last, column_count)
        _check(
            LIB.fm_sheet_insert_table_columns(
                h,
                _uint(sheet, "sheet_index", role="sheet"),
                _uint(index, "table_index", role="position"),
                _uint(first, "first", role="position"),
                # An omitted last is first, a position; an explicit one was checked as a coordinate above.
                _uint(last, "last", role="position"),
            )
        )

    @staticmethod
    def _extent(h: int, sheet: int, index: int) -> Tuple[int, int]:
        """The table's data-row count and column count."""
        with _ArgScope() as scope:
            info_ptr = scope.struct(S.TABLE_INFO)
            _check(
                LIB.fm_sheet_get_table_at(
                    h, _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position"), info_ptr
                )
            )
            info = S.TABLE_INFO.unpack(LIB, info_ptr)
            rect = _decode_cell_rect_at(info_ptr + S.TABLE_INFO.offsets["range"][1])
            data_rows = rect.last_row - rect.first_row + 1 - info["header_row_count"] - info["totals_row_count"]
            return data_rows, info["column_count"]

    @staticmethod
    def _insert_span(first: Optional[int], last: Optional[int], count: int) -> Tuple[int, int]:
        """The ``(first, last)`` of an insert: both omitted appends one at ``count``, ``first`` alone is one at it."""
        if first is None:
            if last is not None:
                raise TypeError(_argument_message("last", "needs first"))
            return count, count
        start = _uint(first, "first", role="position")
        return start, start if last is None else _uint(last, "last", role="coordinate")

    # -- AutoFilter --------------------------------------------------------
    def get_auto_filter(self) -> Optional[AutoFilter]:
        """Return the table's AutoFilter, or ``None`` when it has none."""
        _, sheet, index = self._locate()
        return _read_auto_filter(self._workbook, LIB.fm_sheet_get_table_auto_filter, sheet, index)

    def set_auto_filter(self, filter: Optional[Union[AutoFilterInput, AutoFilter]]) -> None:
        """Replace the table's AutoFilter, or remove it with ``None`` (no-op without one). Row visibility is unchanged.

        ``range`` of the filter, of its sort state and of its sort conditions takes an A1 range too.
        A color-filter or sort-condition ``dxf_index`` that does not name an existing differential format fails with
        ``StatusCode.INDEX_OUT_OF_RANGE``.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        _, sheet, index = self._locate()
        if filter is not None:
            filter = _normalize_auto_filter(filter, self._workbook)
        self._workbook._write_auto_filter(LIB.fm_sheet_set_table_auto_filter, filter, sheet, index)

    def apply_auto_filter(self) -> None:
        """Hide the body rows the table's AutoFilter excludes and show the rest.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, index = self._locate()
        _check(
            LIB.fm_sheet_apply_table_auto_filter(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position")
            )
        )

    def clear_auto_filter_criteria(self) -> None:
        """Drop every column criterion of the table's AutoFilter and show all its body rows.

        The AutoFilter itself stays (remove it with ``set_auto_filter(None)``);
        a filter without criteria is left as it is.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, sheet, index = self._locate()
        _check(
            LIB.fm_sheet_clear_table_auto_filter_criteria(
                h, _uint(sheet, "sheet_index", role="sheet"), _uint(index, "table_index", role="position")
            )
        )

    def evaluate_auto_filter(self) -> AutoFilterEval:
        """Evaluate the table's AutoFilter without changing the sheet, as :meth:`Sheet.evaluate_auto_filter` does."""
        _, sheet, index = self._locate()
        return AutoFilterEval(
            *self._workbook._evaluate_auto_filter(LIB.fm_sheet_evaluate_table_auto_filter, sheet, index)
        )


_install_workbook_locks(Table)

# Bound last so `typing.get_type_hints` resolves the handle types the annotations above name; those modules
# import this one.
from ._sheet import Sheet  # noqa: E402
from ._workbook import Workbook  # noqa: E402
