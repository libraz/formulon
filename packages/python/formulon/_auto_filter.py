"""AutoFilter helpers shared by :class:`Sheet` and :class:`Table`: an AutoFilter input resolved, and one read back.

Loads from ``_workbook``'s tail: it reads ``Workbook`` from ``_workbook`` and ``cell_rect`` from ``_inputs``, so it
is not a leaf module. It imports neither ``_sheet`` nor ``_table``, which both import it.
``_sheet`` re-exports each name, so ``formulon._sheet.<name>`` keeps resolving.
"""

from __future__ import annotations

import dataclasses
from typing import Optional, Union

from . import _structs as S
from ._auto_filter_records import (
    AutoFilter,
    AutoFilterColumn,
    AutoFilterInput,
    AutoFilterSortCondition,
    AutoFilterSortState,
)
from ._c import LIB, _argument_message, _require_record, _require_sequence, _uint
from ._filter_codec import _decode_auto_filter
from ._inputs import cell_rect
from ._marshal import _ArgScope, _check
from ._workbook import Workbook


def _normalize_auto_filter(auto_filter: Union[AutoFilterInput, AutoFilter], workbook: Workbook) -> AutoFilter:
    """The :class:`AutoFilter` ``auto_filter`` describes, with the A1 text of its ranges resolved."""
    if not isinstance(auto_filter, (AutoFilterInput, AutoFilter)):
        raise TypeError(_argument_message("filter", "must be an AutoFilterInput"))
    columns = () if auto_filter.columns is None else auto_filter.columns
    _require_sequence(columns, "filter.columns")
    for i, column in enumerate(columns):
        _require_record(column, AutoFilterColumn, f"filter.columns[{i}]", "AutoFilterColumn")
    sort = auto_filter.sort
    if sort is not None:
        if not isinstance(sort, AutoFilterSortState):
            raise TypeError(_argument_message("filter.sort", "must be an AutoFilterSortState or None"))
        conditions = () if sort.conditions is None else sort.conditions
        _require_sequence(conditions, "filter.sort.conditions")
        for i, condition in enumerate(conditions):
            _require_record(
                condition, AutoFilterSortCondition, f"filter.sort.conditions[{i}]", "AutoFilterSortCondition"
            )
        sort = dataclasses.replace(
            sort,
            range=cell_rect(workbook, sort.range, "filter.sort.range"),
            conditions=[
                dataclasses.replace(c, range=cell_rect(workbook, c.range, f"filter.sort.conditions[{i}].range"))
                for i, c in enumerate(conditions)
            ],
        )
    return AutoFilter(
        range=cell_rect(workbook, auto_filter.range, "filter.range"),
        columns=list(columns),
        sort=sort,
    )


def _read_auto_filter(workbook: "Workbook", fn, *indices: int) -> Optional[AutoFilter]:
    """Call a ``(..., out_present*, out_filter*)`` AutoFilter getter; ``None`` when the target has no filter."""
    h = workbook._require()
    with _ArgScope() as scope:
        present = scope.out_ptr()
        ptr = scope.struct(S.AUTO_FILTER)
        _check(fn(h, *(_uint(i, "index", role="position") for i in indices), present, ptr))
        if LIB.read_u32(present) == 0:
            return None
        return _decode_auto_filter(ptr)
