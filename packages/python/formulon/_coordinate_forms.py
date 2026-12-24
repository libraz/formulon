"""Coordinate-form signatures: the registry the ``Sheet`` and ``SheetOoxml`` stubs record their signature in.

The decorators run when each class body is defined, and ``_sheet`` reads the registry once both classes exist.
``_sheet`` re-exports each name, so ``formulon._sheet.<name>`` keeps resolving.
"""

from __future__ import annotations

import inspect
from typing import Any, Callable, Dict, TypeVar

_F = TypeVar("_F", bound=Callable[..., Any])
_COORDINATE_FORMS: Dict[str, inspect.Signature] = {}


def _coordinate_form(stub: _F) -> _F:
    """Record ``stub``, a method's coordinate-form overload, as that method's ``inspect`` signature."""
    _COORDINATE_FORMS[stub.__qualname__] = inspect.signature(stub)
    return stub


def _span_form(stub: _F) -> _F:
    """Record ``stub``, a method's number-pair overload of a row or column span, as its ``inspect`` signature."""
    _COORDINATE_FORMS[stub.__qualname__] = inspect.signature(stub)
    return stub
