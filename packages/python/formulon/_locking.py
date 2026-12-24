"""Handle locking: wraps every public operation of a handle class so one complete operation runs under the engine's
host-call lock.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

from functools import wraps
from inspect import isgeneratorfunction
from typing import Callable, Tuple

from ._c import LIB, _call_label

# Members a host function callback may use; an iterative progress callback may use none.
_HOST_CALLBACK_MEMBERS = frozenset({"has_pending_host_calls"})


def _wrapped_call_label(method: Callable[..., object], args: Tuple[object, ...]) -> str:
    """``Class.method`` of a public method about to run on ``args[0]``; else the public call on the stack, if any."""
    name = method.__name__
    if args and not name.startswith("_"):
        owner = args[0] if isinstance(args[0], type) else type(args[0])
        if not owner.__name__.startswith("_"):
            return f"{owner.__name__}.{name}"
    return _call_label()


def _lock_workbook_method(method):
    """Serialize one complete public operation on the shared engine instance.

    A normal method can make several ABI calls while it copies borrowed
    pointers into Python objects.  Locking only those individual calls leaves
    the handle and borrowed memory exposed between calls.  Generators need a
    slightly different shape: hold the lock through one ``next`` call so the
    item is decoded before it is yielded, then release it while the consumer
    examines the item.  Closing the underlying generator is also serialized
    so its scratch buffers are released before another operation starts.
    """

    if isgeneratorfunction(method):

        @wraps(method)
        def locked_generator(*args, **kwargs):
            iterator = method(*args, **kwargs)
            try:
                while True:
                    with LIB._host_call_scope():
                        LIB._require_no_host_callback(
                            _wrapped_call_label(method, args), allowed=method.__name__ in _HOST_CALLBACK_MEMBERS
                        )
                        try:
                            item = next(iterator)
                        except StopIteration:
                            return
                    yield item
            finally:
                with LIB._host_call_scope():
                    close = getattr(iterator, "close", None)
                    if close is not None:
                        close()

        return locked_generator

    if getattr(method, "__name__", None) == "__del__":

        @wraps(method)
        def locked_finalizer(*args, **kwargs):
            # Keep the destructor's no-raise contract even when interpreter
            # teardown has already cleared LIB. During normal execution the
            # same RLock also covers the nested close() call.
            try:
                with LIB._host_call_scope():
                    return method(*args, **kwargs)
            except Exception:  # noqa: BLE001 - finalizers must not raise
                return None

        return locked_finalizer

    @wraps(method)
    def locked(*args, **kwargs):
        with LIB._host_call_scope():
            LIB._require_no_host_callback(
                _wrapped_call_label(method, args), allowed=method.__name__ in _HOST_CALLBACK_MEMBERS
            )
            return method(*args, **kwargs)

    return locked


def _install_workbook_locks(cls: type) -> None:
    """Wrap every operation of ``cls`` (``Workbook`` or ``Sheet``) while preserving its descriptors."""

    for name, descriptor in list(cls.__dict__.items()):
        if isinstance(descriptor, property):
            setattr(
                cls,
                name,
                property(
                    _lock_workbook_method(descriptor.fget) if descriptor.fget is not None else None,
                    _lock_workbook_method(descriptor.fset) if descriptor.fset is not None else None,
                    _lock_workbook_method(descriptor.fdel) if descriptor.fdel is not None else None,
                    descriptor.__doc__,
                ),
            )
        elif isinstance(descriptor, classmethod):
            setattr(cls, name, classmethod(_lock_workbook_method(descriptor.__func__)))
        elif isinstance(descriptor, staticmethod):
            setattr(cls, name, staticmethod(_lock_workbook_method(descriptor.__func__)))
        elif callable(descriptor):
            setattr(cls, name, _lock_workbook_method(descriptor))
