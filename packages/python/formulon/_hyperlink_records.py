"""The records of a sheet hyperlink and the input that sets one.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, Union

from ._coordinates import CellRect


@dataclass(frozen=True)
class Hyperlink:
    """A sheet hyperlink covering the cells of ``range``; an attribute the link does not state is ``None``."""

    #: The cells the hyperlink covers.
    range: CellRect
    #: The absolute or relative target (URL, email address, file); ``None`` for an in-workbook link.
    target: Optional[str]
    #: The in-workbook destination; ``None`` for an external target.
    location: Optional[str]
    #: The display text override; ``None`` when the hyperlink has none.
    display: Optional[str]
    #: The tooltip text; ``None`` when the hyperlink has none.
    tooltip: Optional[str]


@dataclass
class HyperlinkInput:
    """A hyperlink :meth:`Sheet.set_hyperlink` and :meth:`Sheet.insert_hyperlink_at` take.

    A :class:`Hyperlink` read back is accepted in its place. An empty ``target`` or ``location`` is refused with
    ``StatusCode.INVALID_ARGUMENT`` (api-conventions §5 rule 30); an empty ``display`` or ``tooltip`` is none.
    """

    #: The cells the link covers, a ``CellRect`` or an A1 range (``"B2"`` for one cell). Required: it is the key
    #: :meth:`Sheet.set_hyperlink` replaces on.
    range: Union[CellRect, str]
    #: The absolute or relative target (URL, email address, file); ``None`` makes an in-workbook link, which needs
    #: ``location``.
    target: Optional[str]
    #: The in-workbook destination as an A1 reference; omitted or ``None`` for an external target.
    location: Optional[str] = None
    #: The display text override; omitted or ``None`` is none.
    display: Optional[str] = None
    #: The tooltip text; omitted or ``None`` is none.
    tooltip: Optional[str] = None
