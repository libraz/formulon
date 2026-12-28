"""The records of a sheet or table AutoFilter: its columns and their criteria, its sort state, the input that sets
one, and the rows it shows.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Sequence, Union

from ._coordinates import CellRect
from ._enums import (
    ComparisonOperator,
    DateTimeGrouping,
    DynamicFilterType,
    FilterKind,
    IconSetName,
    SortBy,
    SortMethod,
    _enum,
)


@dataclass
class AutoFilterDateGroup:
    """One ``<dateGroupItem>`` of a values filter.

    ``grouping`` says how many leading fields the item states, from ``year`` down to its granularity. A stated field
    is range-checked: outside its range the setter raises :class:`InvalidArgumentError` and a file loads its
    AutoFilter opaque. A field finer than ``grouping`` is never matched; it is kept as given, an xlsb save writes it
    back (a month or day of 0 as 1, as Excel's year items store), and an xlsx save drops it, as Excel's own does.
    """

    #: Calendar year, 0 to 32767. Required: 0 is a valid year.
    year: int
    #: Month of the year, 1 to 12 when the grouping is month or finer; otherwise kept as stored, 0 to 65535.
    month: int = 0
    #: Day of the month, 1 to 31 (not checked against the month) when the grouping is day or finer; otherwise kept
    #: as stored, 0 to 4294967295.
    day: int = 0
    #: Hour of the day, 0 to 23 when the grouping is hour or finer; otherwise 0 to 65535.
    hour: int = 0
    #: Minute of the hour, 0 to 59 when the grouping is minute or finer; otherwise 0 to 65535.
    minute: int = 0
    #: Second of the minute, 0 to 59 when the grouping is second; otherwise 0 to 65535.
    second: int = 0
    #: The granularity the item matches at.
    grouping: DateTimeGrouping = DateTimeGrouping.YEAR

    def __post_init__(self) -> None:
        object.__setattr__(self, "grouping", _enum(DateTimeGrouping, self.grouping))


@dataclass(frozen=True)
class AutoFilterCondition:
    """One custom condition of an AutoFilter column: a comparison ``operator`` and its ``value`` text."""

    #: The comparison applied to the cell; any comparison other than between and not-between. Required.
    operator: ComparisonOperator
    #: The text the cell is compared with (``customFilter val``). Required.
    value: str

    def __post_init__(self) -> None:
        object.__setattr__(self, "operator", _enum(ComparisonOperator, self.operator))


@dataclass
class AutoFilterColumn:
    """One ``<filterColumn>``; only the fields of the criterion selected by ``kind`` are read."""

    #: The column's 0-based offset from the filter range's first column. Required.
    column_offset: int
    #: ``True`` when the column's filter button is hidden.
    hidden_button: bool = False
    #: ``True`` when the column's filter button is shown; default ``True``.
    show_button: bool = True
    #: Which criterion the column filters on; only that criterion's fields are meaningful.
    kind: FilterKind = FilterKind.NONE
    #: ``True`` when the values filter also matches blank cells.
    filter_blank: bool = False
    #: The displayed texts the values filter keeps.
    values: List[str] = field(default_factory=list)
    #: The date-group items the values filter keeps.
    date_groups: List[AutoFilterDateGroup] = field(default_factory=list)
    #: ``True`` when the two custom conditions are joined by AND, ``False`` when by OR.
    custom_and: bool = False
    #: The one or two custom conditions; empty unless the kind is custom.
    conditions: List[AutoFilterCondition] = field(default_factory=list)
    #: ``True`` when the top-10 filter keeps the top items, ``False`` for the bottom ones.
    top: bool = True
    #: ``True`` when ``top_value`` is a percentage rather than an item count.
    percent: bool = False
    #: The top-10 filter's rank: how many items, or what percentage, stored truncated toward zero as Excel does.
    #: Writing NaN, infinity, or a value that truncates to below 1, or to above 500 items, raises
    #: ``InvalidArgumentError``. The value the column stores now, written back unchanged, is kept as stored.
    top_value: float = 0.0
    #: The cell value Excel last stored as the top-10 threshold; ``None`` when absent. Must be finite; writing NaN or
    #: infinity raises ``InvalidArgumentError``. Applying the filter stores the value the column compared against, as
    #: Excel does; a column over no numbers keeps the one it had, and so does every column of a filter read from a file
    #: that the setters would refuse.
    filter_value: Optional[float] = None
    #: Which dynamic criterion the column filters on, such as above average or this month.
    dynamic_type: DynamicFilterType = DynamicFilterType.NULL
    #: The lower bound Excel last stored for the dynamic filter; ``None`` when absent. Must be finite; writing NaN or
    #: infinity raises ``InvalidArgumentError``.
    dynamic_value: Optional[float] = None
    #: The upper bound Excel last stored for the dynamic filter; ``None`` when absent. Must be finite; writing NaN or
    #: infinity raises ``InvalidArgumentError``.
    dynamic_max_value: Optional[float] = None
    #: The ISO date text of the dynamic filter's lower bound, kept as written; ``None`` when absent.
    value_iso: Optional[str] = None
    #: The ISO date text of the dynamic filter's upper bound, kept as written; ``None`` when absent.
    max_value_iso: Optional[str] = None
    #: The index of the differential format whose fill or font colour the color filter matches; ``None`` when the column
    #: names none.
    dxf_index: Optional[int] = None
    #: ``True`` when the color filter matches the cell fill, ``False`` when it matches the font colour.
    cell_color: bool = False
    #: The icon set the icon filter's icon comes from, one of the built-in sets (``THREE_ARROWS`` .. ``FIVE_QUARTERS``);
    #: a later set raises :class:`InvalidArgumentError`, because the core ``iconFilter`` cannot name one.
    icon_set: IconSetName = IconSetName.THREE_ARROWS
    #: The index of the icon the icon filter keeps; ``None`` when the filter names no icon. A file can store an index
    #: past 2147483647; it reads as 2147483647, and setting that value back keeps the stored index.
    icon_index: Optional[int] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "kind", _enum(FilterKind, self.kind))
        object.__setattr__(self, "dynamic_type", _enum(DynamicFilterType, self.dynamic_type))
        object.__setattr__(self, "icon_set", _enum(IconSetName, self.icon_set))


@dataclass
class AutoFilterSortCondition:
    """One ``<sortCondition>`` of an AutoFilter sort state."""

    #: The cells the condition sorts by, the key column of the sorted range.
    range: CellRect
    #: ``True`` sorts in descending order.
    descending: bool = False
    #: What the condition sorts by: the value, the cell colour, the font colour or the icon.
    sort_by: SortBy = SortBy.VALUE
    #: The custom sort list, as comma-separated items; ``None`` or an empty string when the condition uses none.
    custom_list: Optional[str] = None
    #: The index of the differential format whose colour the condition sorts by; ``None`` when it names none.
    dxf_index: Optional[int] = None
    #: The icon set the condition's icon comes from, one of the built-in sets (``THREE_ARROWS`` .. ``FIVE_QUARTERS``);
    #: a later set raises :class:`InvalidArgumentError`, because the core ``sortCondition`` cannot name one.
    icon_set: IconSetName = IconSetName.THREE_ARROWS
    #: The index of the icon the condition sorts by; ``None`` when it names no icon. A file can store an index past
    #: 2147483647; it reads as 2147483647, and setting that value back keeps the stored index.
    icon_index: Optional[int] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "sort_by", _enum(SortBy, self.sort_by))
        object.__setattr__(self, "icon_set", _enum(IconSetName, self.icon_set))


@dataclass
class AutoFilterSortState:
    """The ``<sortState>`` of an AutoFilter; ``sort_method`` is a :class:`SortMethod`."""

    #: The cells the sort applies to.
    range: CellRect
    #: ``True`` when the sort is by columns (left to right) rather than by rows.
    column_sort: bool = False
    #: ``True`` when text comparison is case-sensitive.
    case_sensitive: bool = False
    #: How East Asian text is ordered: by default order, by pinyin or by stroke count.
    sort_method: SortMethod = SortMethod.NONE
    #: The sort conditions, in priority order.
    conditions: List[AutoFilterSortCondition] = field(default_factory=list)

    def __post_init__(self) -> None:
        object.__setattr__(self, "sort_method", _enum(SortMethod, self.sort_method))


@dataclass(frozen=True)
class AutoFilter:
    """A sheet or table AutoFilter; ``range`` includes the header row, ``sort`` may be ``None``."""

    #: The filtered range, header row included.
    range: CellRect
    #: The filter columns, in strictly ascending column-offset order.
    columns: List[AutoFilterColumn] = field(default_factory=list)
    #: The AutoFilter's sort state; ``None`` when it has none.
    sort: Optional[AutoFilterSortState] = None


@dataclass
class AutoFilterInput:
    """An AutoFilter :meth:`Sheet.set_auto_filter` writes.

    An :class:`AutoFilter` read back is accepted in its place. A field given as ``None`` takes its default, on the
    record and on each record it holds; a ``None`` list is empty.
    """

    #: The filtered range, header row included, as a ``CellRect`` or an unqualified A1 range.
    range: Union[CellRect, str]
    #: The filter columns, in strictly ascending column-offset order; omitted is empty.
    columns: Sequence[AutoFilterColumn] = ()
    #: The AutoFilter's sort state; omitted or ``None`` is none.
    sort: Optional[AutoFilterSortState] = None


@dataclass(frozen=True)
class AutoFilterEval:
    """Rows an AutoFilter shows: body row ``first_row + i`` matches when ``match[i]`` is true."""

    #: The sheet row of the first body row the result covers.
    first_row: int
    #: One entry per body row: ``True`` when body row ``first_row + i`` satisfies the criteria.
    match: List[bool]
