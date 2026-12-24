#!/usr/bin/env python3
"""Check that the Python binding builds every argument message through ``_argument_message``.

api-conventions §2 rule 14 gives an argument error the shape ``<Class>.<method> <path> <constraint>``, which the
package builds only with ``_argument_message`` (``packages/python/formulon/_c.py``). Over every module of
``packages/python/formulon`` this refuses:

- a ``FormulonError`` message that is not an ``_argument_message`` / ``_call_message`` call, whatever its status
  code: every refusal leads with the call; written text (constant, interpolated, concatenated or forwarded) is
  accepted only in ``EXEMPT``;
- an echoed value: an ``r`` / ``a`` conversion, a ``repr`` / ``ascii`` / ``json.dumps`` call, a constraint
  that opens with an interpolation, or an ``_argument_message`` path that interpolates beside spaces, unless
  the path is ``f"{name} {index}"`` with the constraint ``_past_count(...)``, ``"is out of range"`` or
  ``"is outside the grid"`` (a position refusal names the index and its bound, and nothing else echoes);
- an ``_argument_message`` / ``_call_message`` call whose first argument is the empty string;

- a ``TypeError`` / ``ValueError`` raised with message text written in place (a literal, an f-string or a
  concatenation), and a hand-written ``_invalid(...)`` message, outside the functions ``EXEMPT`` lists;
- a call of ``cstr`` / ``opt_cstr`` / ``nonempty_cstr`` / ``write_str_field`` without ``path=``, which names the
  argument in that helper's refusal;
- a constraint given to ``_argument_message``, or an exempt message other than a call-shape refusal, that reports
  the value (``got ...``);
- any string that starts with ``formulon: ``.

``EXEMPT`` holds the raises that are not argument messages, each under its reason. Exit 0 when nothing is refused;
otherwise print ``path:line: reason`` per finding and exit 1.
"""

from __future__ import annotations

import ast
import sys
from pathlib import Path
from typing import Dict, Iterator, List, Optional, Tuple

REPO_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_DIR = "packages/python/formulon"

#: The marshalling helpers whose refusal names the argument they were given.
PATH_HELPERS = frozenset({"cstr", "opt_cstr", "nonempty_cstr", "write_str_field"})
#: The exceptions an argument check raises.
ARGUMENT_EXCEPTIONS = frozenset({"TypeError", "ValueError", "_invalid"})

#: The reason for the refusals that keep Python's own call-shape wording, ``got`` included.
CALL_SHAPE = "the call-shape refusals Python itself words, already led by the call label"

#: The builders of a message that names its call.
MESSAGE_BUILDERS = frozenset({"_argument_message", "_call_message"})
#: The names an f-string of a message may interpolate: wording (a noun, a label, a kind of thing, the name of a
#: field the record lacks), never a caller's value. Anything else interpolated is an echo.
WORDING_NAMES = frozenset(
    {
        "noun",
        "place",
        "what",
        "word",
        "label",
        "kind",
        "key",
        "field",
        "name",
        "required",
        "patch_name",
        "_CALLBACK_RESULT_LABEL",
    }
)
#: Names holding a bound the call states (an expected size or a limit), which a refusal may report.
BOUND_NAMES = frozenset({"rows", "cols", "width", "_GET_VALUES_CELL_CAP"})
#: ``<name>.<attribute>`` pairs that are wording: the name of an enum member.
WORDING_ATTRIBUTES = frozenset({"kind.name"})
#: The constant constraints of a position refusal; ``_past_count(...)`` is the other form.
POSITION_CONSTRAINTS = frozenset({"is out of range", "is outside the grid"})

#: ``(module, function)`` whose hand-written raises are not argument messages, by reason.
EXEMPT: Dict[str, Tuple[Tuple[str, str], ...]] = {
    "a handle class constructed directly, or a protocol the handle does not support": (
        ("_c.py", "_refuse_copy"),
        ("_drawing.py", "__init__"),
        ("_ooxml.py", "__init__"),
        ("_pivot.py", "__init__"),
        ("_pivot_cache.py", "__init__"),
        ("_sheet.py", "__init__"),
        ("_sheet.py", "__iter__"),
        ("_sheet.py", "__contains__"),
        ("_sheet_ooxml.py", "__init__"),
        ("_table.py", "__init__"),
        ("_workbook.py", "__init__"),
    ),
    CALL_SHAPE: (
        ("_sheet.py", "_bind"),
        ("_sheet.py", "_split_cell_args"),
        ("_sheet.py", "_span_args"),
        ("_sheet.py", "update_cell_format"),
    ),
    "record construction, where no public call is on the stack": (
        ("_value_records.py", "__post_init__"),
        ("_value_records.py", "_array_payload"),
    ),
    "an internal invariant no caller's argument reaches": (("_c.py", "decode_cstr"),),
    "a message already built or forwarded": (
        ("_c.py", "_call_or_poison"),
        ("_scalar_inputs.py", "_invalid"),
    ),
    "a host callback's result, which is not an argument of the call": (
        ("_host_functions.py", "_callback_scalar_value"),
        ("_host_functions.py", "_write_callback_result"),
        ("_host_functions.py", "_invoke"),
    ),
}


def _exempt_sites() -> frozenset:
    return frozenset(site for sites in EXEMPT.values() for site in sites)


def _callee(node: ast.Call) -> str:
    func = node.func
    if isinstance(func, ast.Attribute):
        return func.attr
    return func.id if isinstance(func, ast.Name) else ""


def _written_in_place(node: ast.expr) -> bool:
    """True for message text spelled at the raise: a string, an f-string, ``+`` / ``%`` of one, or ``.format``."""
    if isinstance(node, ast.Constant):
        return isinstance(node.value, str)
    if isinstance(node, ast.JoinedStr):
        return True
    if isinstance(node, ast.BinOp):
        return _written_in_place(node.left) or _written_in_place(node.right)
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute) and node.func.attr == "format":
        return _written_in_place(node.func.value)
    return False


def _reports_the_value(node: ast.expr) -> bool:
    """True when the constraint text says ``got``: rule 14 states the constraint and nothing about the value."""
    return any(
        isinstance(part, ast.Constant) and isinstance(part.value, str) and "got " in part.value
        for part in ast.walk(node)
    )


def _literal(node: ast.expr) -> bool:
    """True for a constant, or a tuple of them: text no caller's value reaches."""
    if isinstance(node, ast.Constant):
        return True
    return isinstance(node, ast.Tuple) and all(_literal(item) for item in node.elts)


def _is_wording(value: ast.expr) -> bool:
    """True for an interpolated name, ``<x>.__name__`` or enum-member name that is wording or a stated bound."""
    if isinstance(value, ast.Name):
        return value.id in WORDING_NAMES or value.id in BOUND_NAMES
    if isinstance(value, ast.Attribute):
        if value.attr == "__name__":
            return True
        return isinstance(value.value, ast.Name) and f"{value.value.id}.{value.attr}" in WORDING_ATTRIBUTES
    return False


def _echoes(node: ast.expr, wording_only: bool = True) -> bool:
    """True when the expression puts a caller's value into the text.

    That is a ``!r`` / ``!a`` conversion, a ``repr`` / ``ascii`` / ``json.dumps`` call, ``str(...)``, ``.format(...)``
    or ``%`` with a non-literal argument, and (when ``wording_only``) an f-string field that is a bare name,
    attribute or subscript other than ``<x>.__name__`` and the ``WORDING_NAMES``.
    """
    for part in ast.walk(node):
        if isinstance(part, ast.FormattedValue):
            if part.conversion in (ord("r"), ord("a")):
                return True
            value = part.value
            if wording_only and isinstance(value, (ast.Name, ast.Attribute, ast.Subscript)):
                if not _is_wording(value):
                    return True
        if isinstance(part, ast.Call):
            callee = _callee(part)
            if callee in ("repr", "ascii", "dumps"):
                return True
            if callee == "str" and isinstance(part.func, ast.Name) and not all(_literal(a) for a in part.args):
                return True
            if (
                callee == "format"
                and isinstance(part.func, ast.Attribute)
                and not all(_literal(a) for a in [*part.args, *(k.value for k in part.keywords)])
            ):
                return True
        if isinstance(part, ast.BinOp) and isinstance(part.op, ast.Mod) and not _literal(part.right):
            return True
    return False


def _opens_with_value(node: ast.expr) -> bool:
    """True for an f-string whose first element is an interpolation."""
    return isinstance(node, ast.JoinedStr) and bool(node.values) and isinstance(node.values[0], ast.FormattedValue)


def _spaced_interpolation(node: ast.expr) -> bool:
    """True for an f-string whose literal parts hold whitespace: the path ``f"{name} {index}"`` form."""
    return isinstance(node, ast.JoinedStr) and any(
        isinstance(part, ast.Constant) and isinstance(part.value, str) and any(c.isspace() for c in part.value)
        for part in node.values
    )


def _position_path(node: ast.expr) -> bool:
    """True for ``f"<label> {index}"`` and ``f"{name} {index}"``: the label a constant or a name, the index a name."""
    if not isinstance(node, ast.JoinedStr) or any(
        isinstance(part, ast.FormattedValue) and part.conversion != -1 for part in node.values
    ):
        return False
    parts = node.values
    if len(parts) == 2:
        label, index = parts
        return (
            isinstance(label, ast.Constant)
            and isinstance(label.value, str)
            and label.value.endswith(" ")
            and len(label.value.split()) == 1
            and isinstance(index, ast.FormattedValue)
            and isinstance(index.value, ast.Name)
        )
    if len(parts) == 3:
        first, space, index = parts
        return (
            isinstance(first, ast.FormattedValue)
            and isinstance(first.value, ast.Name)
            and isinstance(space, ast.Constant)
            and space.value == " "
            and isinstance(index, ast.FormattedValue)
            and isinstance(index.value, ast.Name)
        )
    return False


def _is_position_constraint(node: ast.expr) -> bool:
    if isinstance(node, ast.Constant):
        return node.value in POSITION_CONSTRAINTS
    return isinstance(node, ast.Call) and _callee(node) == "_past_count"


def _message_argument(node: ast.Call) -> Optional[ast.expr]:
    """The message of a ``FormulonError(code, message, ...)`` call: its second positional or ``message=``."""
    if len(node.args) > 1:
        return node.args[1]
    return next((keyword.value for keyword in node.keywords if keyword.arg == "message"), None)


def check_source(module: str, source: str) -> Iterator[Tuple[int, str]]:
    """``(line, reason)`` for each refusal in the module ``module`` (its file name) with text ``source``."""
    tree = ast.parse(source)
    exempt = _exempt_sites()
    enclosing: Dict[int, str] = {}
    for function in ast.walk(tree):
        if isinstance(function, (ast.FunctionDef, ast.AsyncFunctionDef)):
            for inner in ast.walk(function):
                enclosing[id(inner)] = function.name
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str) and node.value.startswith("formulon: "):
            yield node.lineno, 'a message starts with "formulon: "'
        if not isinstance(node, ast.Call):
            continue
        name = _callee(node)
        if name in PATH_HELPERS and not any(keyword.arg == "path" for keyword in node.keywords):
            yield node.lineno, f"{name} is called without path="
        if name == "_argument_message" and len(node.args) > 1 and _reports_the_value(node.args[1]):
            yield node.lineno, "an _argument_message constraint reports the value (got ...)"
        if name in MESSAGE_BUILDERS and node.args:
            if isinstance(node.args[0], ast.Constant) and node.args[0].value == "":
                yield node.lineno, f"{name} is given an empty first argument"
            constraint = node.args[-1] if name == "_argument_message" and len(node.args) > 1 else node.args[0]
            if name == "_call_message" or len(node.args) > 1:
                if _echoes(constraint):
                    yield node.lineno, f"a {name} constraint echoes the value"
                if _opens_with_value(constraint):
                    yield node.lineno, f"a {name} constraint opens with an interpolated value"
            if name == "_argument_message":
                path = node.args[0]
                if _echoes(path, wording_only=False):
                    yield node.lineno, "an _argument_message path echoes the value"
                if _spaced_interpolation(path) and not (
                    len(node.args) > 1 and _is_position_constraint(node.args[1]) and _position_path(path)
                ):
                    yield node.lineno, "an _argument_message path interpolates a value; only a position refusal may"
        if name == "FormulonError":
            message = _message_argument(node)
            site = (module, enclosing.get(id(node), ""))
            if message is not None and not (isinstance(message, ast.Call) and _callee(message) in MESSAGE_BUILDERS):
                if site in exempt:
                    if _echoes(message):
                        yield node.lineno, "an exempt FormulonError message echoes the value"
                    if site not in EXEMPT[CALL_SHAPE] and _reports_the_value(message):
                        yield node.lineno, "a FormulonError message reports the value (got ...)"
                else:
                    yield node.lineno, "a FormulonError message is not built by _argument_message or _call_message"
        if name in ARGUMENT_EXCEPTIONS and node.args and _written_in_place(node.args[0]):
            site = (module, enclosing.get(id(node), ""))
            if site not in exempt:
                yield node.lineno, f"{name} message is written in place; build it with _argument_message"
            elif site not in EXEMPT[CALL_SHAPE]:
                if _reports_the_value(node.args[0]):
                    yield node.lineno, f"{name} message reports the value (got ...)"
                if _echoes(node.args[0]):
                    yield node.lineno, f"{name} message echoes the value"


def stale_exemptions(sources: Dict[str, str]) -> List[str]:
    """An ``EXEMPT`` row whose module, keyed by file name in ``sources``, no longer defines its function."""
    defined: Dict[str, frozenset] = {}
    for module, source in sources.items():
        defined[module] = frozenset(
            node.name
            for node in ast.walk(ast.parse(source))
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        )
    return [
        f"{PACKAGE_DIR}/{module}: EXEMPT lists {function}, which the module does not define"
        for module, function in sorted(_exempt_sites())
        if function not in defined.get(module, frozenset())
    ]


def check_package(root: Path = REPO_ROOT) -> List[str]:
    """``path:line: reason`` for every refusal in the package under ``root``, then every stale ``EXEMPT`` row."""
    findings = []
    sources = {}
    for path in sorted((root / PACKAGE_DIR).glob("*.py")):
        sources[path.name] = path.read_text(encoding="utf-8")
        for line, reason in check_source(path.name, sources[path.name]):
            findings.append(f"{path.relative_to(root)}:{line}: {reason}")
    return findings + stale_exemptions(sources)


def main() -> int:
    findings = check_package()
    for finding in findings:
        print(finding)
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
