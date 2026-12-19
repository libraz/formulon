"""Unit tests for check_python_messages.py."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_python_messages as check  # noqa: E402


def _reasons(source: str, module: str = "_workbook.py") -> list:
    return [reason for _, reason in check.check_source(module, source)]


class SourceTest(unittest.TestCase):
    def test_a_message_written_in_place_is_refused(self) -> None:
        for raise_line in (
            'raise TypeError(f"name must be a str, got {type(name).__name__}")',
            'raise ValueError("date must be naive")',
            'raise TypeError("x " + label)',
            'raise _invalid(f"{label}: {value!r} is not a single cell")',
        ):
            with self.subTest(raise_line=raise_line):
                self.assertEqual(len(_reasons(f"def set_name(self, name):\n    {raise_line}\n")), 1)

    def test_a_message_built_by_the_helper_or_passed_through_is_accepted(self) -> None:
        source = (
            "def set_name(self, name):\n"
            '    raise TypeError(_argument_message("name", "must be a string"))\n'
            "def again(error):\n"
            "    raise TypeError(message) from error\n"
        )
        self.assertEqual(_reasons(source), [])

    def test_an_exempt_function_may_write_its_message(self) -> None:
        self.assertEqual(_reasons('def __iter__(self):\n    raise TypeError("not iterable")\n', "_sheet.py"), [])
        # The exemption is per module: the same function name elsewhere is checked.
        self.assertEqual(len(_reasons('def __iter__(self):\n    raise TypeError("not iterable")\n', "_table.py")), 1)

    def test_an_exempt_message_may_not_report_the_value_unless_it_is_a_call_shape_refusal(self) -> None:
        source = 'def __post_init__(self):\n    raise TypeError(f"Value.text must be a str, got {x!r}")\n'
        self.assertEqual(_reasons(source), ["TypeError message reports the value (got ...)"])
        source = 'def _bind(self):\n    raise TypeError(f"{label}() got an unexpected keyword argument {k!r}")\n'
        self.assertEqual(_reasons(source, "_sheet.py"), [])

    def test_a_string_helper_without_path_is_refused(self) -> None:
        self.assertEqual(_reasons("def f(scope, v):\n    return scope.cstr(v)\n"), ["cstr is called without path="])
        self.assertEqual(_reasons('def f(scope, v):\n    return scope.opt_cstr(v, path="v")\n'), [])

    def test_a_constraint_that_reports_the_value_is_refused(self) -> None:
        source = (
            'def f(self, v):\n    raise TypeError(_argument_message("v", f"must be a str, got {type(v).__name__}"))\n'
        )
        self.assertEqual(_reasons(source), ["an _argument_message constraint reports the value (got ...)"])

    def test_the_package_prefix_is_refused_anywhere(self) -> None:
        self.assertEqual(_reasons('LABEL = "formulon: a label"\n'), ['a message starts with "formulon: "'])


class RepositoryTest(unittest.TestCase):
    def test_the_python_package_builds_every_argument_message_through_the_helper(self) -> None:
        self.assertEqual(check.check_package(), [])


if __name__ == "__main__":
    unittest.main()
