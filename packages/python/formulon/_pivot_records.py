"""The pivot records: properties, layout, options, style options and grand totals, the source, cache fields and
cache values, fields, items, calculated items, date and numeric groups, data fields, filters and the cell reads.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

import datetime
from dataclasses import dataclass
from typing import List, Optional, Union

from ._coordinates import CellRect, SheetRect
from ._enums import (
    PivotAggregation,
    PivotAxis,
    PivotCalendar,
    PivotCellExpansion,
    PivotCellKind,
    PivotDatePeriod,
    PivotFilterKind,
    PivotReportLayout,
    PivotShowValuesAs,
    PivotSortOrder,
)
from ._value_records import NativeValue


@dataclass(frozen=True)
class PivotGrandTotals:
    """Grand-total flags read back by :meth:`Pivot.get_grand_totals`."""

    #: Whether the grand total band for the rows shows.
    rows: bool
    #: Whether the grand total band for the columns shows.
    columns: bool


@dataclass(frozen=True)
class PivotCell:
    """One projected PivotTable layout cell."""

    #: The absolute 0-based sheet row of the cell.
    row: int
    #: The absolute 0-based sheet column of the cell.
    col: int
    #: The cell's value; a date item label reads as its serial number, and ``number_format`` tells it is a date.
    value: NativeValue
    #: What the cell is in the layout: a header, a row or column label, a data value, a subtotal, a grand total or a
    #: blank.
    kind: PivotCellKind
    #: The nesting depth of a header cell; 0 for data cells.
    depth: int
    #: The name of the source field the cell belongs to; ``None`` when the cell has no source field.
    field_name: Optional[str]
    #: The number format code of the cell, as :meth:`WorkbookOoxml.get_number_format` reads it: the data field's for a
    #: value cell, the item field's for a label cell; ``None`` when it has none.
    number_format: Optional[str]
    #: The cell's expand / collapse button: ``COLLAPSED`` for a row or column item label whose inner-field items are
    #: hidden by ``show_detail``, ``EXPANDED`` when they are shown; ``None`` when the cell has no button (an
    #: innermost-field label, a subtotal, a grand total, a header or a data cell).
    expansion: Optional[PivotCellExpansion]


@dataclass(frozen=True)
class PivotLayout:
    """The projected rectangular layout of a PivotTable."""

    #: The rectangle the layout covers in absolute sheet coordinates; ``None`` when it spans no cell.
    range: Optional[CellRect]
    #: The projected cells, sparse and in row-major order.
    cells: List[PivotCell]


@dataclass(frozen=True)
class PivotWorksheetSource:
    """A pivot cache's worksheet source, as :meth:`PivotCache.get_worksheet_source` reads it."""

    #: The source range with its sheet, a qualifier in the stored reference first; ``None`` when the source has no A1
    #: reference or its sheet is missing.
    range: Optional[SheetRect] = None
    #: The defined name or table the source reads; ``None`` when absent.
    name: Optional[str] = None


@dataclass
class PivotDateGroupInput:
    """A date grouping :meth:`Pivot.set_field_date_group` applies.

    ``None`` on ``calendar`` or ``interval_days`` takes its default.
    """

    #: The date periods to group by, an OR of ``PivotDatePeriod`` bits.
    periods: PivotDatePeriod
    #: The calendar the periods follow; Gregorian by default.
    calendar: PivotCalendar = PivotCalendar.GREGORIAN
    #: The length in days of each group when grouping by days alone, 1 to 32767; 1 groups by single days.
    interval_days: int = 1
    #: The first bound of the grouping, a ``date`` or a ``datetime`` (a naive local wall clock); the field's first value
    #: when not given.
    start: Optional[Union[datetime.datetime, datetime.date]] = None
    #: The last bound of the grouping, a ``date`` or a ``datetime`` (a naive local wall clock); the field's last value
    #: when not given.
    end: Optional[Union[datetime.datetime, datetime.date]] = None
    #: ``True`` makes the first bound follow the field's data whatever ``start`` holds; ``False`` requires ``start``.
    auto_start: Optional[bool] = None
    #: ``True`` makes the last bound follow the field's data whatever ``end`` holds; ``False`` requires ``end``.
    auto_end: Optional[bool] = None


@dataclass(frozen=True)
class PivotDateGroup:
    """A date grouping as :meth:`Pivot.get_field_date_group` reads it.

    The members are those of :class:`PivotDateGroupInput`. A read record is accepted as it is by
    :meth:`Pivot.set_field_date_group`; a bound whose ``auto_*`` is true follows the data and its stored value is
    not written.
    """

    #: The ``PivotDatePeriod`` bits the field is grouped by.
    periods: PivotDatePeriod
    #: The calendar the periods follow.
    calendar: PivotCalendar
    #: The length in days of each group when grouping by days alone; 1 otherwise.
    interval_days: int
    #: The first bound as stored (a naive local wall clock), even where ``auto_start`` says it follows the data.
    start: datetime.datetime
    #: The last bound as stored (a naive local wall clock), even where ``auto_end`` says it follows the data.
    end: datetime.datetime
    #: Whether the first bound follows the field's smallest value.
    auto_start: bool
    #: Whether the last bound follows the field's largest value.
    auto_end: bool


@dataclass
class PivotNumericGroupInput:
    """A numeric grouping :meth:`Pivot.set_field_numeric_group` applies."""

    #: The width of each group.
    interval: float
    #: The first bound; the field's smallest value when not given.
    start: Optional[float] = None
    #: The last bound; the field's largest value when not given.
    end: Optional[float] = None
    #: ``True`` makes the first bound follow the field's data whatever ``start`` holds; ``False`` requires ``start``.
    auto_start: Optional[bool] = None
    #: ``True`` makes the last bound follow the field's data whatever ``end`` holds; ``False`` requires ``end``.
    auto_end: Optional[bool] = None


@dataclass(frozen=True)
class PivotNumericGroup:
    """A numeric grouping as :meth:`Pivot.get_field_numeric_group` reads it.

    A read record is accepted as it is by :meth:`Pivot.set_field_numeric_group`; a bound whose ``auto_*`` is true
    follows the data and its stored value is not written.
    """

    #: The width of each group.
    interval: float
    #: The first bound as stored, even where ``auto_start`` says it follows the data.
    start: float
    #: The last bound as stored, even where ``auto_end`` says it follows the data.
    end: float
    #: Whether the first bound follows the field's smallest value.
    auto_start: bool
    #: Whether the last bound follows the field's largest value.
    auto_end: bool


@dataclass(frozen=True)
class PivotProperties:
    """A pivot table's definition, as :meth:`Pivot.get_properties` returns it, composed of what the separate
    getters read. ``style_options`` is ``None`` when the definition has no style element."""

    #: The pivot's name.
    name: str
    #: The id of the pivot cache the pivot draws from.
    cache_id: int
    #: The report layout form: compact, outline or tabular.
    report_layout: PivotReportLayout
    #: Whether the row and column grand total bands show.
    grand_totals: PivotGrandTotals
    #: The table style of the pivot; ``None`` when the definition has no style element.
    style_options: Optional[PivotStyleOptions]


@dataclass(frozen=True)
class PivotCacheField:
    """One pivot-cache field.

    The ``contains_*`` flags are the field's ``<sharedItems>`` content flags, read-only: an attribute the file
    omits reads as its schema default, and a field with none of its own reads as the flags derived from its values.
    Adding or clearing records discards the flags read from the file on every field, and writing a record cell or
    changing shared items discards them on that field; a field with a calculated item keeps them.
    """

    #: The name of the field.
    name: str
    #: A calculated field's formula, leading ``=`` included; ``None`` for a source field.
    formula: Optional[str]
    #: Whether the field holds a number.
    contains_number: bool = False
    #: Whether every number the field holds is an integer.
    contains_integer: bool = False
    #: Whether the field holds text, a boolean or an error.
    contains_string: bool = False
    #: Whether the field holds a blank.
    contains_blank: bool = False
    #: Whether the field holds a date.
    contains_date: bool = False
    #: Whether the field mixes two or more of text, numbers and dates.
    contains_mixed_types: bool = False
    #: Whether the field holds text or a blank.
    contains_semi_mixed_types: bool = False
    #: Whether the field holds text or a number, something that is not a date.
    contains_non_date: bool = False


@dataclass(frozen=True)
class PivotCacheValue:
    """One pivot-cache value, a shared item or a record value; a date reads as its serial number and has ``is_date`` set."""

    #: The cache value; a blank is ``None`` and a date reads as its serial number, which ``is_date`` tells apart.
    value: NativeValue
    #: Whether the value is a date.
    is_date: bool


@dataclass(frozen=True)
class PivotField:
    """A pivot field's definition, as read by :meth:`Pivot.list_fields`.

    Read a grouping with :meth:`Pivot.get_field_date_group` or :meth:`Pivot.get_field_numeric_group`. A text the
    field does not state is ``None``.
    """

    #: The name of the bound cache field.
    source_name: str
    #: The report name of the field; ``None`` when the field has no report name.
    custom_name: Optional[str]
    #: The axis the field sits on; ``None`` when it sits on no axis.
    axis: Optional[PivotAxis]
    #: Whether subtotals show on the group's own heading row (true) or at the bottom (false).
    subtotal_top: bool
    #: The number format code of the field, as :meth:`WorkbookOoxml.get_number_format` reads it; ``None`` for none or
    #: an unregistered id.
    number_format: Optional[str]
    #: The index of the bound pivot-cache field, ``None`` when the cache does not cover this field. Pivot field i binds
    #: to cache field i.
    cache_field_index: Optional[int]
    #: How the field's items are ordered.
    sort_order: PivotSortOrder
    #: The data field the items sort by; ``None`` without one. The items then sort by label, except on a loaded field
    #: sorted by the values of one item of a field on the other axis, which ``sort_order`` gives the direction of;
    #: patching ``sort_order`` or ``sort_by_field`` replaces that sort. A data field with an empty caption is named by
    #: its source field; the value follows a rename of the data field.
    sort_by_field: Optional[str]
    #: For a group field, the index of the field it groups; ``None`` otherwise.
    group_base_index: Optional[int]
    #: Whether the automatic subtotal shows; false whenever ``subtotal_functions`` is non-empty, since custom functions
    #: replace it.
    default_subtotal: bool
    #: The custom subtotal functions, in ascending aggregation order; empty when there are none.
    subtotal_functions: List[PivotAggregation]
    #: Whether a blank row follows each item block of the field.
    insert_blank_row: bool = False
    #: Whether the field's item labels repeat on every row of its block.
    fill_down_labels: bool = False
    #: Whether the field lists items without data.
    show_all: bool = False
    #: True only when every item and the field's default expand marker are expanded; a field without items reads true.
    show_detail: bool = True


@dataclass(frozen=True)
class PivotItem:
    """One pivot-field item, as read by :meth:`Pivot.get_field_item`."""

    #: The item's label: the one it was added with, else its shared item's value;
    #: ``None`` for the blank item or an item bound to nothing. A loaded item reads the same.
    name: Optional[str]
    #: The index into the bound cache field's shared items, ``None`` for an item bound by label only.
    cache_index: Optional[int]
    #: Whether the item is shown.
    visible: bool
    #: The caption shown instead of the item's value; ``None`` when it has none, ``""`` for an item renamed to an
    #: empty label.
    caption: Optional[str] = None
    #: Whether the item is expanded; false for a collapsed item.
    show_detail: bool = True


@dataclass(frozen=True)
class PivotStyleOptions:
    """A pivot table's style, as read by :meth:`Pivot.get_style_options`.

    ``style_name`` is ``None`` when the style element carries no style name.
    :meth:`Pivot.update_style_options` takes these fields as keyword arguments.
    """

    #: The name of the table style; ``None`` when the style element carries no name.
    style_name: Optional[str]
    #: Whether the style formats the row headers.
    show_row_headers: bool
    #: Whether the style formats the column headers.
    show_column_headers: bool
    #: Whether the style bands the rows.
    show_row_stripes: bool
    #: Whether the style bands the columns.
    show_column_stripes: bool
    #: Whether the style formats the last column.
    show_last_column: bool


@dataclass(frozen=True)
class PivotOptions:
    """The PivotTable Options of one pivot table, as read by :meth:`Pivot.get_options`.

    A read fills every member; a string option reads ``None`` when unset.
    :meth:`Pivot.update_options` takes these fields as keyword arguments.
    """

    #: Whether error cells show ``error_caption``; the caption is kept while this is off.
    show_error: bool
    #: The text error cells show while ``show_error`` is on; ``None`` when unset.
    error_caption: Optional[str]
    #: Whether empty value cells show ``missing_caption``.
    show_missing: bool
    #: The text empty value cells show while ``show_missing`` is on; a caption of exactly ``-`` is written as the number
    #: 0. ``None`` when unset.
    missing_caption: Optional[str]
    #: Whether field captions and filter drop-downs show.
    show_headers: bool
    #: Whether the expand / collapse buttons show.
    show_drill: bool
    #: Whether contextual tooltips show.
    show_data_tips: bool
    #: Whether the classic layout with drop zones drawn on the grid is used.
    grid_drop_zones: bool
    #: Whether items without data show on rows; the layout follows each field's own show-all setting.
    show_empty_row: bool
    #: Whether items without data show on columns; the layout follows each field's own show-all setting.
    show_empty_column: bool
    #: Whether the field drop-down buttons show.
    show_data_drop_down: bool
    #: Whether the expand / collapse buttons are printed.
    print_drill: bool
    #: Whether field captions repeat as print titles on each printed page.
    field_print_titles: bool
    #: Whether row labels repeat on each printed page.
    item_print_titles: bool
    #: Whether item labels are merged and centered.
    merge_item: bool
    #: The indent per level of compact-form labels, 0 to 126 (the dialog shows this plus one).
    indent: int
    #: Whether report filter fields fill across before they go down.
    page_over_then_down: bool
    #: The number of report filter fields per column or row before wrapping, 0 to 255; 0 does not wrap.
    page_wrap: int
    #: Whether a field may carry more than one filter type.
    multiple_field_filters: bool
    #: Whether cell formatting is kept when the report updates.
    preserve_formatting: bool
    #: Whether custom lists take part in sorting.
    custom_list_sort: bool
    #: The alternative-text title of the PivotTable; ``None`` when unset.
    alt_text: Optional[str]
    #: The alternative-text description of the PivotTable; ``None`` when unset.
    alt_text_summary: Optional[str]
    #: The grand total label shown in place of the locale's word; ``None`` when unset.
    grand_total_caption: Optional[str]
    #: Whether column widths autofit when the report updates.
    auto_formatting: bool
    #: Whether Show Details is allowed.
    enable_drill: bool


@dataclass(frozen=True)
class PivotCacheOptions:
    """The options of one pivot cache, as read by :meth:`PivotCache.get_options`."""

    #: Whether the source records are saved with the file; off, the records part is left out and the reports keep their
    #: sheet cells.
    save_data: bool
    #: The number of items kept per field after they leave the source, 0 to 1048576; ``None`` is automatic.
    missing_items_limit: Optional[int]
    #: Whether the data refreshes when the file opens.
    refresh_on_load: bool


@dataclass(frozen=True)
class PivotCalculatedItem:
    """One calculated item, as read by :meth:`PivotCache.list_calculated_items`."""

    #: The index of the cache field the item belongs to.
    field_index: int
    #: The item's name.
    name: str
    #: The formula text, leading ``=`` included, spelled as the sheet formula getter spells formulas.
    formula: str
    #: Whether the entry was read from a file and applies its formula only where the item meets items of other fields.
    scoped: bool


@dataclass(frozen=True)
class PivotDataField:
    """One data field of a pivot, as :meth:`Pivot.list_data_fields` reads it.

    The fields read as in :class:`PivotDataFieldInput`.
    """

    #: The display name of the data field, the key GETPIVOTDATA looks it up by.
    name: str
    #: The index of the pivot field the data field aggregates.
    field_index: int
    #: The aggregation function applied to the source field.
    aggregation: PivotAggregation
    #: The number format code of the data field's values, as :meth:`WorkbookOoxml.get_number_format` reads it; ``None``
    #: for none.
    number_format: Optional[str]
    #: How the value is derived from the data: as is, or as a difference, percentage, running total or rank against a
    #: base.
    show_as: PivotShowValuesAs
    #: The index of the base pivot field a relative show-as mode compares against; ``None`` when unset.
    show_as_base_field: Optional[int]
    #: The base item of a relative show-as mode: an index into the base field's items, or the previous or next marker;
    #: ``None`` when unset.
    show_as_base_item: Optional[int]


@dataclass(frozen=True, kw_only=True)
class PivotFilter:
    """One stored filter of a pivot, as :meth:`Pivot.list_filters` reads it.

    The fields read as in :class:`PivotFilterInput`.
    """

    #: The index of the filtered pivot field.
    field_index: int
    #: The kind of the filter: a value, label, date or relative-period filter, and its comparison.
    kind: PivotFilterKind
    #: The operand, a number or a string; ``None`` when the filter has no operand. For a range kind this is the lower
    #: bound.
    value: Optional[Union[float, str]]
    #: The upper bound of a range kind; ``None`` when the filter has no upper bound.
    value_high: Optional[Union[float, str]]
    #: The index of the data field a value filter scores; label and date filters ignore it.
    data_field_index: int
