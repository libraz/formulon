"""Resolve a table or pivot reference to its index.

A reference is a 0-based index, a name or its handle. A name is a table's
display name or a pivot's name; the engine resolves it as it resolves sheet
names (exact, then case-only, then a unique width fold); a numeric-looking
string is still a name. A handle resolves to its object's current index.
"""

from __future__ import annotations

import operator
from typing import Any, Callable, Optional, Union

from ._c import FormulonError, _argument_message, _member_context
from ._status import StatusCode


def _handle_index(ref: Any, owner: Any, what: str) -> Optional[int]:
    """The current index of ``ref`` when it is the handle ``owner`` resolves, else ``None``.

    A :class:`Sheet` owner resolves its :class:`Pivot` handles, a
    :class:`Workbook` owner its :class:`Table` handles.

    Raises:
      InvalidArgumentError: when ``ref`` is such a handle of another sheet or workbook.
    """
    from ._pivot import Pivot
    from ._sheet import Sheet
    from ._table import Table

    if isinstance(owner, Sheet):
        if not isinstance(ref, Pivot):
            return None
        parent, noun, place = ref.sheet, "Pivot", "sheet"
    else:
        if not isinstance(ref, Table):
            return None
        parent, noun, place = ref.workbook, "Table", "workbook"
    if parent is not owner:
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT, _argument_message(what, f"must be a {noun} of this {place}"), ""
        )
    return ref.index


def resolve_ref(ref: Union[int, str, Any], lookup: Callable[[str], Optional[int]], what: str, owner: Any = None) -> int:
    """Return the index ``ref`` addresses.

    Args:
      ref: an index, returned unchanged so the caller's index checks apply;
        a name resolved by ``lookup``; or a :class:`Table`
        or :class:`Pivot` handle, resolved to its object's current index.
      lookup: resolves a name to its index, or ``None`` when it names nothing;
        called only for a ``str`` reference.
      what: the collection's noun for the error message (``"table"``).
      owner: the :class:`Workbook` whose :class:`Table` handles, or the
        :class:`Sheet` whose :class:`Pivot` handles, ``ref`` may be; ``None``
        accepts no handle.

    Raises:
      TypeError: when ``ref`` is a ``bool`` or neither an integer, a ``str``
        nor a handle.
      NotFoundError: when no entry carries the name ``ref``, or the handle's
        object was removed.
      InvalidArgumentError: when ``ref`` is a handle of another workbook or sheet.
    """
    if isinstance(ref, str):
        found = lookup(ref)
        if found is not None:
            return found
        raise FormulonError(
            StatusCode.NOT_FOUND, _argument_message(what, f"names no {what}"), _member_context(what, ref)
        )
    if isinstance(ref, bool):
        raise TypeError(_argument_message(what, "must be an int, a str or a handle"))
    index = None if owner is None else _handle_index(ref, owner, what)
    if index is not None:
        return index
    try:
        return operator.index(ref)
    except TypeError:
        raise TypeError(_argument_message(what, "must be an int, a str or a handle")) from None
