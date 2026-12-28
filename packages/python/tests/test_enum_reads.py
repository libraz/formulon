"""An enum the engine reports reads through ``_enum``, which keeps an integer the binding has no member for.

The static sweep finds every direct ``SomeEnum(x)`` construction in the package. A direct construction raises
``ValueError`` on an integer with no member, so a read of an engine value newer than the binding would fail where
the same read through ``_enum`` returns the integer, as the JavaScript bindings return the number. A direct call
stays only where raising is the contract: inside a ``try`` that turns the ``ValueError`` into the binding's own
argument error, on a caller argument already checked by ``_sint`` / ``_enum_input``, or in the value-struct codec,
whose kind selects the payload and whose records refuse a code they do not name.
"""

from __future__ import annotations

import ast
import enum
import unittest
from pathlib import Path

from formulon import SheetViewMode
from formulon._enums import _enum

_PKG = Path(__file__).resolve().parent.parent / "formulon"

# Modules that construct an enum from a value only after the kind has selected how to decode it.
_VALUE_CODEC = {"_value_records.py"}

# Helpers that hand back a caller argument already checked against the enum.
_CHECKED_ARGUMENT = {"_sint", "_enum_input"}


def _enum_classes(trees: dict) -> set:
    names = set()
    for tree in trees.values():
        for node in tree.body:
            if isinstance(node, ast.ClassDef) and any(
                ast.unparse(base) in ("IntEnum", "IntFlag") for base in node.bases
            ):
                names.add(node.name)
    return names


def _catches_value_error(node: ast.Try) -> bool:
    for handler in node.handlers:
        caught = handler.type
        names = caught.elts if isinstance(caught, ast.Tuple) else [caught]
        if any(isinstance(n, ast.Name) and n.id in ("ValueError", "Exception") for n in names):
            return True
    return False


def direct_enum_reads(package: Path) -> list:
    """``file:line Enum`` for each direct construction the rule above does not allow."""
    trees = {p.name: ast.parse(p.read_text(encoding="utf-8")) for p in sorted(package.glob("*.py"))}
    enums = _enum_classes(trees)
    found = []

    def visit(name: str, node: ast.AST, guarded: bool) -> None:
        if isinstance(node, ast.Try):
            inner = guarded or _catches_value_error(node)
            for child in node.body:
                visit(name, child, inner)
            for child in node.handlers + node.orelse + node.finalbody:
                visit(name, child, guarded)
            return
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in enums and node.args:
            arg = node.args[0]
            checked = isinstance(arg, ast.Call) and isinstance(arg.func, ast.Name) and arg.func.id in _CHECKED_ARGUMENT
            if not (guarded or checked):
                found.append(f"{name}:{node.lineno} {node.func.id}")
        for child in ast.iter_child_nodes(node):
            visit(name, child, guarded)

    for name, tree in trees.items():
        if name == "_enums.py" or name in _VALUE_CODEC:
            continue
        visit(name, tree, False)
    return found


class EnumReadTests(unittest.TestCase):
    def test_an_engine_enum_is_never_constructed_directly(self) -> None:
        self.assertEqual(direct_enum_reads(_PKG), [])

    def test_an_integer_with_no_member_reads_as_the_integer(self) -> None:
        self.assertIs(_enum(SheetViewMode, int(SheetViewMode.NORMAL)), SheetViewMode.NORMAL)
        unknown = max(int(m) for m in SheetViewMode) + 1
        value = _enum(SheetViewMode, unknown)
        self.assertNotIsInstance(value, enum.Enum)
        self.assertEqual(value, unknown)


if __name__ == "__main__":
    unittest.main()
