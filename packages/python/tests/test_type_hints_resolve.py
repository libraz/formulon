"""Every annotation the package exports resolves at run time through ``typing.get_type_hints``."""

from __future__ import annotations

import inspect
import typing
import unittest

import formulon


def _functions(cls: type) -> "list[tuple[str, object]]":
    out = []
    for name, descriptor in cls.__dict__.items():
        if isinstance(descriptor, property):
            functions = [f for f in (descriptor.fget, descriptor.fset) if f is not None]
        elif isinstance(descriptor, (classmethod, staticmethod)):
            functions = [descriptor.__func__]
        elif inspect.isfunction(descriptor):
            functions = [descriptor]
        else:
            continue
        out.extend((f"{cls.__name__}.{name}", f) for f in functions)
    return out


def _unresolved() -> "list[str]":
    failures = []
    for name in formulon.__all__:
        obj = getattr(formulon, name)
        if not (inspect.isclass(obj) or inspect.isfunction(obj)):
            continue
        targets = [(name, obj)] + (_functions(obj) if inspect.isclass(obj) else [])
        for label, target in targets:
            try:
                typing.get_type_hints(target)
            except Exception as error:  # noqa: BLE001
                failures.append(f"{label}: {type(error).__name__}: {error}")
    return failures


class TypeHintsResolveTest(unittest.TestCase):
    def test_every_exported_class_and_function_resolves(self) -> None:
        self.assertEqual(_unresolved(), [])


if __name__ == "__main__":
    unittest.main()
