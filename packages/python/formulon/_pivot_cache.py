"""The :class:`PivotCache` handle: every operation that targets one pivot cache of a workbook.

A :class:`~formulon.Workbook` hands out one :class:`PivotCache` per cache id; see
:class:`PivotCache`.
"""

from __future__ import annotations

from typing import Dict, List, Optional, Union

from . import _structs as S
from ._c import (
    LIB,
    FormulonError,
    _argument_message,
    _member_context,
    _NoCopy,
    _refuse_none_keys,
    _require_bool,
    _sint,
    _uint,
    fm_value_t_size,
)
from ._inputs import date_serial
from ._status import StatusCode
from ._workbook import (
    _PATCH_CLEAR,
    _PATCH_SET,
    UNCHANGED,
    PivotCacheField,
    PivotCacheOptions,
    PivotCacheValue,
    PivotCalculatedItem,
    PivotFieldRef,
    PivotWorksheetSource,
    PivotWorksheetSourceInput,
    SheetRect,
    Unchanged,
    Value,
    _ArgScope,
    _cell_rect_from,
    _check,
    _install_workbook_locks,
    _pack_pivot_worksheet_source,
    _pivot_cache_value_kind,
    _pivot_worksheet_source_from,
    _PivotCacheValue,
    _read_count,
    _read_cstr_out,
    _read_optional_cstr_out,
    to_native,
)

__all__ = ["PivotCache"]


class PivotCache(_NoCopy):
    """One pivot cache of a :class:`Workbook`, named by its :attr:`cache_id`.

    Obtain a handle from :meth:`Workbook.pivot_cache`,
    :meth:`Workbook.list_pivot_caches`, :meth:`Workbook.add_pivot_cache` or
    :meth:`Pivot.cache`. A workbook hands out one handle per cache id, so
    every lookup of the same cache returns the same object. Once the cache is
    removed, every operation except
    reading :attr:`workbook` and :attr:`cache_id` raises
    :class:`NotFoundError`; a cache added again with the same id is addressed
    again. Remove a cache with :meth:`Workbook.remove_pivot_cache`.

    A cache reads its record with ``get_options()`` and
    ``get_worksheet_source()``; it has no ``get_properties()``.
    """

    __slots__ = ("_workbook", "_cache_id")

    def __init__(self, *args: object, **kwargs: object) -> None:
        raise TypeError("obtain a PivotCache from Workbook.pivot_cache() or Workbook.add_pivot_cache()")

    @classmethod
    def _new(cls, workbook: Workbook, cache_id: int) -> "PivotCache":
        handle = object.__new__(cls)
        handle._workbook = workbook
        handle._cache_id = cache_id
        return handle

    @property
    def workbook(self) -> Workbook:
        """The workbook this cache belongs to."""
        return self._workbook

    @property
    def cache_id(self) -> int:
        """The cache's id, the ``cache_id`` a pivot table's input takes."""
        return self._cache_id

    def __repr__(self) -> str:
        return f"PivotCache(cache_id={self._cache_id})"

    def _call(self) -> "tuple[int, int]":
        """The workbook's engine handle and the cache id as the ABI takes it.

        Raises:
          NotFoundError: when the workbook no longer has a cache with this id.
          WorkbookClosedError: when the workbook is closed.
        """
        return self._workbook._require(), _uint(self._cache_id, "cache_id")

    # -- Source and options ------------------------------------------------
    def get_worksheet_source(self) -> Optional[PivotWorksheetSource]:
        """Return the cache's worksheet-source record, or ``None`` when absent."""
        h, cache_id = self._call()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.PIVOT_WORKSHEET_SOURCE)
            _check(LIB.fm_workbook_get_pivot_cache_worksheet_source(h, cache_id, present, ptr))
            if not LIB.read_i32(present):
                return None
            return _pivot_worksheet_source_from(self._workbook, S.PIVOT_WORKSHEET_SOURCE.unpack(LIB, ptr))

    def get_worksheet_source_range(self) -> Optional[SheetRect]:
        """Return the sheet and rectangle the cache's worksheet source resolves to now, or ``None``.

        That is the current range of its table (header row through the last data
        row, without the totals row) or defined name, or its range as written;
        the one :meth:`refresh` reads. ``None`` when the source does not resolve:
        no source, a source of another kind or in another workbook, a table or
        name that is missing or does not name one rectangle on one sheet, or a
        missing sheet. A deleted table or name leaves the source as that name, so
        this reads ``None`` while ``get_worksheet_source().name`` still reports it.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            present = scope.out_ptr()
            ptr = scope.struct(S.SHEET_RECT)
            _check(LIB.fm_workbook_get_pivot_cache_worksheet_source_range(h, cache_id, present, ptr))
            if not LIB.read_i32(present):
                return None
            r = S.SHEET_RECT.unpack(LIB, ptr)
            return SheetRect(sheet=r["sheet_index"], rect=_cell_rect_from(r["rect"]))

    def set_worksheet_source(self, source: Optional[Union[PivotWorksheetSourceInput, PivotWorksheetSource]]) -> None:
        """Set the cache's worksheet source from a record, or clear it with ``None``.

        A :class:`PivotWorksheetSource` read back is accepted in place of a
        :class:`PivotWorksheetSourceInput`.

        Records come from :meth:`add_field` / :meth:`add_record` /
        :meth:`set_record_value`. Setting the source does not re-read the
        range, and neither does :meth:`Pivot.project` or a cell edit;
        :meth:`refresh` rebuilds the records from it.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``source`` is neither a source record nor ``None``.
          InvalidArgumentError: when the range's sheet disagrees with ``sheet``, or neither names one.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            ptr = 0 if source is None else _pack_pivot_worksheet_source(scope, self._workbook, source)
            _check(LIB.fm_workbook_set_pivot_cache_worksheet_source(h, cache_id, ptr))

    def refresh(self) -> None:
        """Rebuild the cache from its worksheet source and re-project every pivot table drawing from it.

        The source is a range, a defined name or a table of this workbook.
        Pending cells are calculated first and the source values are read as
        they stand, as Excel's Refresh does. The cache, the pivots'
        definitions and their report cells change together or not at all. A
        refreshed report whose new range is occupied or runs past the sheet
        edge is blocked (see :class:`Pivot`); when two refreshed reports meet,
        the one growing into the other's current report is blocked, and of two
        whose new ranges alone overlap, the one created first renders.

        The slicers over a field the source no longer has are removed, as in
        Excel, except those held in an ``.xlsb`` book's binary parts.

        A sort by the values of one item names it by its position in the item
        list. A refresh keeps the position, not the item, so when the list
        changes the sort can follow another item. The sorted field goes back to
        manual order when the item at that position is kept as missing, or when
        the field sorted by leaves the source.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: with ``code == StatusCode.PRECONDITION_FAILED`` when
            the source does not resolve (none, an external or non-worksheet
            source, a missing sheet, name or table, a ``#REF!`` or dynamic
            name); with
            ``SECURITY_RESOURCE_LIMIT`` when (rows - 1) x columns of the
            source exceeds the record cell limit; with ``PRECONDITION_FAILED``
            also when a numeric or multi-day date group would hold more items
            than a field does. Also raised if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(LIB.fm_workbook_refresh_pivot_cache(h, cache_id))

    def get_options(self) -> PivotCacheOptions:
        """Read the options of the cache; see :class:`PivotCacheOptions`."""
        h, cache_id = self._call()
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_CACHE_OPTIONS)
            _check(LIB.fm_workbook_get_pivot_cache_options(h, cache_id, ptr))
            d = S.PIVOT_CACHE_OPTIONS.unpack(LIB, ptr)
            return PivotCacheOptions(
                save_data=d["save_data"] != 0,
                missing_items_limit=d["missing_items_limit"] if d["has_missing_items_limit"] else None,
                refresh_on_load=d["refresh_on_load"] != 0,
            )

    def update_options(
        self,
        *,
        save_data: Union[bool, Unchanged] = UNCHANGED,
        missing_items_limit: Union[int, None, Unchanged] = UNCHANGED,
        refresh_on_load: Union[bool, Unchanged] = UNCHANGED,
    ) -> None:
        """Update the options of the cache; an omitted argument keeps its setting.

        See :class:`PivotCacheOptions` for the members. ``missing_items_limit``
        given as ``None`` makes the limit automatic.

        Raises:
          TypeError: when ``save_data`` or ``refresh_on_load`` is not a ``bool``.
          InvalidArgumentError: for a negative ``missing_items_limit``.
        """
        _refuse_none_keys({"save_data": save_data, "refresh_on_load": refresh_on_load})
        values: Dict[str, object] = {}
        for name, flag in (("save_data", save_data), ("refresh_on_load", refresh_on_load)):
            if flag is not UNCHANGED:
                values[name + "_op"] = _PATCH_SET
                values[name] = int(_require_bool(flag, name))
        if missing_items_limit is not UNCHANGED:
            if missing_items_limit is None:
                values["missing_items_limit_op"] = _PATCH_CLEAR
            else:
                values["missing_items_limit_op"] = _PATCH_SET
                values["missing_items_limit"] = _sint(missing_items_limit, "missing_items_limit")
        h, cache_id = self._call()
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_CACHE_OPTIONS_PATCH)
            S.PIVOT_CACHE_OPTIONS_PATCH.pack(LIB, ptr, values)
            _check(LIB.fm_workbook_update_pivot_cache_options(h, cache_id, ptr))

    # -- Fields ------------------------------------------------------------
    def _field_ref(self, field: PivotFieldRef, path: str = "field") -> int:
        """The cache field index ``field`` names: an index as it is, a name the engine resolves as it resolves sheet names.

        Raises:
          NotFoundError: when no cache field has the name.
        """
        if isinstance(field, str):
            h, cache_id = self._call()
            with _ArgScope() as scope:
                out = scope.out_ptr()
                present = scope.out_ptr()
                name_ptr = scope.cstr(field, path=path)
                _check(LIB.fm_workbook_get_pivot_cache_field_index(h, cache_id, name_ptr, present, out))
                if LIB.read_i32(present):
                    return LIB.read_u32(out)
            raise FormulonError(
                StatusCode.NOT_FOUND, _argument_message(path, "names no field"), _member_context(path, field)
            )
        if isinstance(field, bool):
            raise TypeError(_argument_message("field", "must be an integer or a string"))
        return _uint(field, "field", role="position")

    def list_fields(self) -> List[PivotCacheField]:
        """Every field of the cache, in field order; a field's position is its ``field_index``."""
        h, cache_id = self._call()
        fields: List[PivotCacheField] = []
        for i in range(_read_count(LIB.fm_workbook_get_pivot_cache_field_count, h, cache_id)):
            with _ArgScope() as scope:
                ptr = scope.struct(S.PIVOT_CACHE_FIELD_TYPES_INFO)
                field_index = _uint(i, "field_index", role="position")
                _check(LIB.fm_workbook_get_pivot_cache_field_types(h, cache_id, field_index, ptr))
                types = S.PIVOT_CACHE_FIELD_TYPES_INFO.unpack(LIB, ptr)
            fields.append(
                PivotCacheField(
                    name=_read_cstr_out(
                        LIB.fm_workbook_get_pivot_cache_field_name,
                        h,
                        cache_id,
                        _uint(i, "field_index", role="position"),
                    ),
                    formula=_read_optional_cstr_out(
                        LIB.fm_workbook_get_pivot_cache_field_formula,
                        h,
                        cache_id,
                        _uint(i, "field_index", role="position"),
                    ),
                    contains_number=types["contains_number"] != 0,
                    contains_integer=types["contains_integer"] != 0,
                    contains_string=types["contains_string"] != 0,
                    contains_blank=types["contains_blank"] != 0,
                    contains_date=types["contains_date"] != 0,
                    contains_mixed_types=types["contains_mixed_types"] != 0,
                    contains_semi_mixed_types=types["contains_semi_mixed_types"] != 0,
                    contains_non_date=types["contains_non_date"] != 0,
                )
            )
        return fields

    def add_field(self, name: str) -> int:
        """Append a field named ``name`` to the cache; return its index.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            name_ptr = scope.cstr(name, path="name")
            out = scope.out_ptr()
            _check(LIB.fm_workbook_add_pivot_cache_field(h, cache_id, name_ptr, out))
            return LIB.read_u32(out)

    def clear_fields(self) -> None:
        """Drop every field (with every record and calculated item) from the cache.

        Every pivot table on the cache loses its fields too, with its data fields, filters and the formats on them.
        The slicers over the fields go as well, except those held in an ``.xlsb`` book's binary parts.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(LIB.fm_workbook_clear_pivot_cache_fields(h, cache_id))

    # -- Calculated fields and items ---------------------------------------
    def add_calculated_field(self, name: str, formula: str) -> int:
        """Add calculated field ``name`` as the last cache field; return its index.

        The formula is in English canonical form and names cache fields only,
        quoting a name with spaces as ``'Amt Net'``. A leading ``=`` is optional.
        A tab or carriage return outside quoted text, or whitespace between a
        built-in's name and its ``(``, is a syntax error.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            name_ptr = scope.cstr(name, path="name")
            formula_ptr = scope.cstr(formula, path="formula")
            out = scope.out_ptr()
            _check(LIB.fm_workbook_add_pivot_cache_calculated_field(h, cache_id, name_ptr, formula_ptr, out))
            return LIB.read_u32(out)

    def set_calculated_field_formula(self, field: PivotFieldRef, formula: str) -> None:
        """Replace the formula of calculated field ``field``.

        The formula refuses the whitespace :meth:`add_calculated_field` refuses.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            formula_ptr = scope.cstr(formula, path="formula")
            _check(
                LIB.fm_workbook_set_pivot_cache_calculated_field_formula(
                    h, cache_id, _uint(self._field_ref(field), "field_index", role="position"), formula_ptr
                )
            )

    def remove_calculated_field(self, field: PivotFieldRef) -> None:
        """Remove calculated field ``field`` and its data fields in every pivot table.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(
            LIB.fm_workbook_remove_pivot_cache_calculated_field(
                h, cache_id, _uint(self._field_ref(field), "field_index", role="position")
            )
        )

    def list_calculated_items(self) -> List[PivotCalculatedItem]:
        """Every calculated item of the cache, in solve order; its position is the ``calculated_item_index``."""
        h, cache_id = self._call()
        count = _read_count(LIB.fm_workbook_get_pivot_cache_calculated_item_count, h, cache_id)
        items: List[PivotCalculatedItem] = []
        with _ArgScope() as scope:
            ptr = scope.struct(S.PIVOT_CALCULATED_ITEM)
            for i in range(count):
                S.zero_struct(LIB, S.PIVOT_CALCULATED_ITEM, ptr)
                _check(
                    LIB.fm_workbook_get_pivot_cache_calculated_item_at(
                        h, cache_id, _uint(i, "calculated_item_index", role="position"), ptr
                    )
                )
                d = S.PIVOT_CALCULATED_ITEM.unpack(LIB, ptr)
                items.append(
                    PivotCalculatedItem(
                        field_index=d["field_index"],
                        name=LIB.read_cstr(d["name"]),
                        formula=LIB.read_cstr(d["formula"]),
                        scoped=d["scoped"] != 0,
                    )
                )
        return items

    def add_calculated_item(self, field: PivotFieldRef, name: str, formula: str) -> int:
        """Add calculated item ``name`` to cache field ``field``; return its position, last in solve order.

        The formula names items of the same field, as ``North``, ``'North East'``,
        ``Region[North]``, ``Region[2]`` or ``Region[-1]``. It refuses the
        whitespace :meth:`add_calculated_field` refuses.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            name_ptr = scope.cstr(name, path="name")
            formula_ptr = scope.cstr(formula, path="formula")
            out = scope.out_ptr()
            _check(
                LIB.fm_workbook_add_pivot_cache_calculated_item(
                    h,
                    cache_id,
                    _uint(self._field_ref(field), "field_index", role="position"),
                    name_ptr,
                    formula_ptr,
                    out,
                )
            )
            return LIB.read_u32(out)

    def set_calculated_item_formula(self, calculated_item_index: int, formula: str) -> None:
        """Replace the formula of calculated item ``calculated_item_index``.

        The formula refuses the whitespace :meth:`add_calculated_field` refuses.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            formula_ptr = scope.cstr(formula, path="formula")
            _check(
                LIB.fm_workbook_set_pivot_cache_calculated_item_formula(
                    h, cache_id, _uint(calculated_item_index, "calculated_item_index", role="position"), formula_ptr
                )
            )

    def move_calculated_item(self, calculated_item_index: int, new_index: int) -> None:
        """Move calculated item ``calculated_item_index`` to position ``new_index`` in solve order.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(
            LIB.fm_workbook_move_pivot_cache_calculated_item(
                h,
                cache_id,
                _uint(calculated_item_index, "calculated_item_index", role="position"),
                _uint(new_index, "new_index", role="position"),
            )
        )

    def remove_calculated_item(self, calculated_item_index: int) -> None:
        """Remove calculated item ``calculated_item_index``.

        A file can give one item of a cache field several formulas, each its own calculated item; the last one
        takes the item along, in the cache field and in every pivot table.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, with ``StatusCode.PRECONDITION_FAILED`` for an item's last formula
            while another calculated item names the item, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(
            LIB.fm_workbook_remove_pivot_cache_calculated_item(
                h, cache_id, _uint(calculated_item_index, "calculated_item_index", role="position")
            )
        )

    # -- Shared items ------------------------------------------------------
    def list_field_shared_items(self, field: PivotFieldRef) -> List[PivotCacheValue]:
        """Every shared item of cache field ``field``, in item order.

        A date item holds its serial number as a number and has ``is_date`` set.
        """
        h, cache_id = self._call()
        field_index = _uint(self._field_ref(field), "field_index", role="position")
        count = _read_count(LIB.fm_workbook_get_pivot_cache_field_shared_item_count, h, cache_id, field_index)
        items: List[PivotCacheValue] = []
        with _ArgScope() as scope:
            value_ptr = scope.alloc(fm_value_t_size)
            date_ptr = scope.out_ptr()
            for i in range(count):
                item = _uint(i, "calculated_item_index", role="position")
                _check(
                    LIB.fm_workbook_get_pivot_cache_field_shared_item_value(h, cache_id, field_index, item, value_ptr)
                )
                value = Value._from_wasm(value_ptr)
                _check(LIB.fm_workbook_is_pivot_cache_field_shared_item_date(h, cache_id, field_index, item, date_ptr))
                items.append(PivotCacheValue(value=to_native(value), is_date=LIB.read_i32(date_ptr) != 0))
        return items

    def _typed_value(self, value: object) -> "tuple[str, object]":
        """The typed C writer for ``value`` and its argument; a date's argument is its serial.

        A :class:`PivotCacheValue` read back stores as it reads: a date keeps its serial and its date flag.
        """
        if isinstance(value, PivotCacheValue):
            if value.is_date and _pivot_cache_value_kind(value.value) == "number":
                return "date", float(value.value)
            value = value.value
        kind = _pivot_cache_value_kind(value)
        if kind == "date":
            return kind, date_serial(value, date1904=self._workbook.get_date1904())[0]
        return kind, value

    def add_field_shared_item(self, field: PivotFieldRef, value: Union[_PivotCacheValue, PivotCacheValue]) -> int:
        """Append a shared item to cache field ``field`` and return its index.

        ``value`` is a number, a ``str``, a ``bool``, ``None`` (blank) or an
        :class:`ExcelError`, or a ``date`` / ``datetime`` (a date item stored as
        its serial in the workbook's date system, saved to the second); a number
        is a number. The index is the field's shared-item count before the call.

        A :class:`PivotCacheValue` read back is accepted.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``value`` is none of the above.
          AlreadyExistsError: when the field already holds ``value``; text
            that differs only in case is the same item, while a date and the
            number of its serial are different items.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        kind, value = self._typed_value(value)
        h, cache_id = self._call()
        field_index = _uint(self._field_ref(field), "field_index", role="position")
        with _ArgScope() as scope:
            out = scope.out_ptr()
            if kind == "date":
                _check(LIB.fm_workbook_add_pivot_cache_field_shared_item_date(h, cache_id, field_index, value, out))
            elif kind == "number":
                _check(
                    LIB.fm_workbook_add_pivot_cache_field_shared_item_number(
                        h, cache_id, field_index, float(value), out
                    )
                )
            elif kind == "bool":
                _check(
                    LIB.fm_workbook_add_pivot_cache_field_shared_item_bool(
                        h, cache_id, field_index, int(_require_bool(value, "value")), out
                    )
                )
            elif kind == "blank":
                _check(LIB.fm_workbook_add_pivot_cache_field_shared_item_blank(h, cache_id, field_index, out))
            elif kind == "error":
                _check(
                    LIB.fm_workbook_add_pivot_cache_field_shared_item_error(
                        h, cache_id, field_index, _sint(value.code, "error"), out
                    )
                )
            else:
                _check(
                    LIB.fm_workbook_add_pivot_cache_field_shared_item_text(
                        h, cache_id, field_index, scope.cstr(value, path="value"), out
                    )
                )
            return LIB.read_u32(out)

    def clear_field_shared_items(self, field: PivotFieldRef) -> None:
        """Drop every shared item from cache field ``field``.

        The field's calculated items go too, and later calculated items move up in solve order.

        A record that stores an item's position keeps it, so add the items again in the same order: in
        another order the record means a different item. While its item is missing, such a record reads
        as blank or as the bare position number.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(
            LIB.fm_workbook_clear_pivot_cache_field_shared_items(
                h, cache_id, _uint(self._field_ref(field), "field_index", role="position")
            )
        )

    # -- Records -----------------------------------------------------------
    def get_record_count(self) -> int:
        """Return the number of records on the cache."""
        h, cache_id = self._call()
        return _read_count(LIB.fm_workbook_get_pivot_cache_record_count, h, cache_id)

    def add_record(self) -> int:
        """Append an empty record to the cache; return its index.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        with _ArgScope() as scope:
            out = scope.out_ptr()
            _check(LIB.fm_workbook_add_pivot_cache_record(h, cache_id, out))
            return LIB.read_u32(out)

    def clear_records(self) -> None:
        """Drop every record from the cache.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        h, cache_id = self._call()
        _check(LIB.fm_workbook_clear_pivot_cache_records(h, cache_id))

    def get_record_value(self, record_index: int, field: PivotFieldRef) -> PivotCacheValue:
        """Read cache cell ``(record_index, field_index)`` as a native value.

        A cell that indexes a shared item reads the item's value, as the report does, and ``None`` when its
        position has no item. A picture item reads its caption text. A cell its record does not reach reads
        ``None``, and a date reads as its serial number with ``is_date`` set, as a shared item does.

        Raises:
          IndexOutOfRangeError: when ``record_index`` is not below the record count or ``field`` not
            below the cache's field count.
        """
        h, cache_id = self._call()
        record = _uint(record_index, "record_index", role="position")
        field_index = _uint(self._field_ref(field), "field_index", role="position")
        with _ArgScope() as scope:
            value_ptr = scope.alloc(fm_value_t_size)
            date_ptr = scope.out_ptr()
            _check(LIB.fm_workbook_get_pivot_cache_record_value(h, cache_id, record, field_index, value_ptr))
            value = to_native(Value._from_wasm(value_ptr))
            _check(LIB.fm_workbook_is_pivot_cache_record_value_date(h, cache_id, record, field_index, date_ptr))
            return PivotCacheValue(value=value, is_date=LIB.read_i32(date_ptr) != 0)

    def set_record_value(
        self, record_index: int, field: PivotFieldRef, value: Union[_PivotCacheValue, PivotCacheValue]
    ) -> None:
        """Set cache cell ``(record_index, field_index)``; ``value`` as in :meth:`add_field_shared_item`.

        On a field that lists shared items, a number is the position of an item, a whole number counted from
        0; a position past the last item reads as ``None``. A negative number, a fraction and a number above
        4294967295 are refused there. A :class:`PivotCacheValue` read back is accepted, except a number that
        is refused as a position. While a record holds a position past the last item, layout edits, new
        reports and Show Details on the cache raise :class:`FormulonError` with
        ``StatusCode.PRECONDITION_FAILED``; writing the cell again clears it. On a field without shared
        items, and on one whose items the engine built from the record values (a refresh, an axis placement
        or a numeric grouping; a field read from a file lists its items), a number is the value itself. Add
        a field's items before writing its records: a number written earlier can turn into a position.
        Where a number is a position, writing back the number read from a cell does not copy that cell.

        In automatic calculation mode, this edit can calculate before returning.

        Raises:
          TypeError: when ``value`` is not an accepted kind.
          InvalidArgumentError: when a number that is a position is negative, fractional or above 4294967295.
          FormulonError: if calculation fails, or with
            ``StatusCode.GRAPH_RECALC_REENTRANT`` when called from a calculation callback.
        """
        kind, value = self._typed_value(value)
        h, cache_id = self._call()
        record = _uint(record_index, "record_index", role="position")
        field_index = _uint(self._field_ref(field), "field_index", role="position")
        if kind == "date":
            _check(LIB.fm_workbook_set_pivot_cache_record_date(h, cache_id, record, field_index, value))
        elif kind == "number":
            _check(LIB.fm_workbook_set_pivot_cache_record_number(h, cache_id, record, field_index, float(value)))
        elif kind == "bool":
            flag = int(_require_bool(value, "value"))
            _check(LIB.fm_workbook_set_pivot_cache_record_bool(h, cache_id, record, field_index, flag))
        elif kind == "blank":
            _check(LIB.fm_workbook_set_pivot_cache_record_blank(h, cache_id, record, field_index))
        elif kind == "error":
            _check(
                LIB.fm_workbook_set_pivot_cache_record_error(
                    h, cache_id, record, field_index, _sint(value.code, "error")
                )
            )
        else:
            with _ArgScope() as scope:
                text = scope.cstr(value, path="value")
                _check(LIB.fm_workbook_set_pivot_cache_record_text(h, cache_id, record, field_index, text))


_install_workbook_locks(PivotCache)

# Bound last so `typing.get_type_hints` resolves the handle types the annotations above name; those modules
# import this one.
from ._workbook import Workbook  # noqa: E402
