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
        source = 'def __post_init__(self):\n    raise TypeError(f"Value.text must be a str, got {x}")\n'
        self.assertIn("TypeError message reports the value (got ...)", _reasons(source, "_value_records.py"))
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


class StatusMessageTest(unittest.TestCase):
    def test_a_constant_message_of_any_code_must_be_built_by_a_helper(self) -> None:
        for code in ("INVALID_ARGUMENT", "INDEX_OUT_OF_RANGE", "NOT_FOUND", "BINDING_INVALID_HANDLE"):
            with self.subTest(code=code):
                source = f'def f(self):\n    raise FormulonError(StatusCode.{code}, "the workbook is closed", "")\n'
                self.assertEqual(len(_reasons(source)), 1)

    def test_a_helper_message_is_accepted(self) -> None:
        source = (
            "def f(self):\n"
            '    raise FormulonError(StatusCode.NOT_FOUND, _call_message("the sheet was removed"), "")\n'
            "def g(self):\n"
            '    raise FormulonError(StatusCode.INVALID_ARGUMENT, _argument_message("key", "names no sheet"), "")\n'
            "def h(self):\n"
            '    raise FormulonError(StatusCode.GRAPH_RECALC_REENTRANT, _call_message("cannot do that", label))\n'
        )
        self.assertEqual(_reasons(source), [])

    def test_an_interpolated_or_forwarded_message_is_refused_outside_the_exempt_sites(self) -> None:
        for message in ('f"no table named {name}"', "message", '"a " + label'):
            with self.subTest(message=message):
                source = f"def f(self):\n    raise FormulonError(StatusCode.NOT_FOUND, {message}, '')\n"
                self.assertEqual(len(_reasons(source)), 1)
        self.assertEqual(
            _reasons(
                "def _invalid(message):\n    return FormulonError(StatusCode.X, message, '')\n", "_scalar_inputs.py"
            ),
            [],
        )


class EchoTest(unittest.TestCase):
    def test_a_constraint_that_echoes_the_value_is_refused(self) -> None:
        for constraint in (
            'f"{value!r} is bad"',
            'f"must not be {value!a}"',
            "repr(value)",
            'json.dumps(value) + " is bad"',
        ):
            with self.subTest(constraint=constraint):
                source = f'def f(self, value):\n    raise TypeError(_argument_message("v", {constraint}))\n'
                self.assertGreaterEqual(len(_reasons(source)), 1)
        self.assertGreaterEqual(
            len(_reasons('def f(self, v):\n    raise TypeError(_argument_message("v", f"{v} is bad"))\n')), 1
        )

    def test_a_constraint_that_states_the_rule_is_accepted(self) -> None:
        source = 'def f(self, noun):\n    raise TypeError(_argument_message("v", f"must be a {noun} of this sheet"))\n'
        self.assertEqual(_reasons(source), [])

    def test_an_exempt_message_may_not_echo_the_value(self) -> None:
        source = 'def __post_init__(self):\n    raise TypeError(f"Value.text is {self.text!r}")\n'
        self.assertEqual(_reasons(source, "_value_records.py"), ["TypeError message echoes the value"])

    def test_a_path_that_interpolates_beside_spaces_is_refused_unless_it_is_a_position_refusal(self) -> None:
        refused = 'def f(self, a, b):\n    raise TypeError(_argument_message(f"{a} {b}", "must be a string"))\n'
        self.assertEqual(len(_reasons(refused)), 1)
        refused = 'def f(self, a, b):\n    raise TypeError(_argument_message(f"{a} {b}", f"is not {b}"))\n'
        self.assertGreaterEqual(len(_reasons(refused)), 1)
        for constraint in ('"is out of range"', '"is outside the grid"', '_past_count(n, "item")'):
            with self.subTest(constraint=constraint):
                source = (
                    f'def f(self, a, b, n):\n    raise TypeError(_argument_message(f"{{a}} {{b}}", {constraint}))\n'
                )
                self.assertEqual(_reasons(source), [])
        # A constant path may hold spaces, and an interpolated one without them names a member.
        accepted = (
            'def f(self):\n    raise TypeError(_argument_message("item and cache_index", "must have exactly one given"))\n'
            'def g(self, p):\n    raise TypeError(_argument_message(f"{p}.text", "is required"))\n'
        )
        self.assertEqual(_reasons(accepted), [])


class HardenedEchoTest(unittest.TestCase):
    def test_a_path_with_a_conversion_is_refused(self) -> None:
        source = 'def f(self, a, b):\n    raise TypeError(_argument_message(f"{a!r} {b}", "is out of range"))\n'
        self.assertGreaterEqual(len(_reasons(source)), 1)

    def test_a_message_keyword_is_checked_like_the_positional_message(self) -> None:
        refused = 'def f(self):\n    raise FormulonError(StatusCode.INVALID_ARGUMENT, message="bad value")\n'
        self.assertEqual(len(_reasons(refused)), 1)
        accepted = (
            'def f(self):\n    raise FormulonError(StatusCode.NOT_FOUND, message=_call_message("no such part"))\n'
        )
        self.assertEqual(_reasons(accepted), [])

    def test_a_spaced_path_with_another_constraint_is_refused(self) -> None:
        for constraint in ('"must be a string"', 'f"is not {b}"', '"is out of range (3 items)"'):
            with self.subTest(constraint=constraint):
                source = f'def f(self, a, b):\n    raise TypeError(_argument_message(f"{{a}} {{b}}", {constraint}))\n'
                self.assertGreaterEqual(len(_reasons(source)), 1)

    def test_a_position_path_has_a_name_or_constant_label_and_a_bare_name_index(self) -> None:
        accepted = (
            'def f(self, a, i):\n    raise TypeError(_argument_message(f"{a} {i}", "is out of range"))\n'
            'def g(self, i):\n    raise TypeError(_argument_message(f"scope {i}", "is outside the grid"))\n'
        )
        self.assertEqual(_reasons(accepted), [])
        for path in ('f"scope {i + 1}"', 'f"scope {self.i}"', 'f"{a.b} {i}"', 'f"two words {i}"', 'f"{a} {i}!"'):
            with self.subTest(path=path):
                source = f'def f(self, a, i):\n    raise TypeError(_argument_message({path}, "is out of range"))\n'
                self.assertEqual(len(_reasons(source)), 1)

    def test_str_format_and_percent_of_a_value_are_refused(self) -> None:
        for constraint in ("str(value) + ' is bad'", '"{} is bad".format(value)', '"%s is bad" % value'):
            with self.subTest(constraint=constraint):
                source = f'def f(self, value):\n    raise TypeError(_argument_message("v", {constraint}))\n'
                self.assertGreaterEqual(len(_reasons(source)), 1)
        accepted = 'def f(self):\n    raise TypeError(_argument_message("v", "{} is bad".format("x")))\n'
        self.assertEqual(_reasons(accepted), [])

    def test_an_interpolated_value_is_refused_and_wording_is_accepted(self) -> None:
        for field in ("value", "self.value", "values[0]"):
            with self.subTest(field=field):
                source = f'def f(self, value, values):\n    raise TypeError(_argument_message("v", f"must be {{{field}}}"))\n'
                self.assertEqual(len(_reasons(source)), 1)
        accepted = 'def f(self, noun, cls):\n    raise TypeError(_argument_message("v", f"must be a {noun} of {cls.__name__}"))\n'
        self.assertEqual(_reasons(accepted), [])


class EmptyPathTest(unittest.TestCase):
    def test_an_empty_first_argument_is_refused(self) -> None:
        for call in ('_argument_message("", "takes one")', '_call_message("")'):
            with self.subTest(call=call):
                self.assertEqual(len(_reasons(f"def f(self):\n    raise TypeError({call})\n")), 1)

    def test_a_named_path_and_a_call_message_are_accepted(self) -> None:
        source = (
            'def f(self):\n    raise TypeError(_argument_message("name", "takes one"))\n'
            'def g(self):\n    raise TypeError(_call_message("requires a STREAM host call"))\n'
        )
        self.assertEqual(_reasons(source), [])


class StaleExemptionTest(unittest.TestCase):
    def test_a_row_whose_function_left_its_module_is_reported(self) -> None:
        sources = {module: "" for module, _ in check._exempt_sites()}
        sources["_sheet.py"] = "def _bind():\n    pass\n"
        stale = check.stale_exemptions(sources)
        self.assertIn(
            f"{check.PACKAGE_DIR}/_sheet.py: EXEMPT lists _split_cell_args, which the module does not define", stale
        )
        self.assertNotIn(f"{check.PACKAGE_DIR}/_sheet.py: EXEMPT lists _bind, which the module does not define", stale)

    def test_a_row_whose_module_is_gone_is_reported(self) -> None:
        stale = check.stale_exemptions({})
        self.assertEqual(len(stale), len(check._exempt_sites()))


class RepositoryTest(unittest.TestCase):
    def test_the_python_package_builds_every_argument_message_through_the_helper(self) -> None:
        self.assertEqual(check.check_package(), [])


if __name__ == "__main__":
    unittest.main()
