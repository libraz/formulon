#!/usr/bin/env python3
"""Check that the Python binding builds every argument message through ``_argument_message``.

api-conventions §2 rule 14 gives an argument error the shape ``<Class>.<method> <path> <constraint>``, which the
package builds only with ``_argument_message`` (``packages/python/formulon/_c.py``). Over every module of
``packages/python/formulon`` this refuses:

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
from typing import Dict, Iterator, List, Tuple

REPO_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_DIR = "packages/python/formulon"

#: The marshalling helpers whose refusal names the argument they were given.
PATH_HELPERS = frozenset({"cstr", "opt_cstr", "nonempty_cstr", "write_str_field"})
#: The exceptions an argument check raises.
ARGUMENT_EXCEPTIONS = frozenset({"TypeError", "ValueError", "_invalid"})

#: The reason for the refusals that keep Python's own call-shape wording, ``got`` included.
CALL_SHAPE = "the call-shape refusals Python itself words, already led by the call label"

#: ``(module, function)`` whose hand-written raises are not argument messages, by reason.
EXEMPT: Dict[str, Tuple[Tuple[str, str], ...]] = {
    "a handle class constructed directly, or a protocol the handle does not support": (
        ("_c.py", "_refuse_copy"),
        ("_drawing.py", "__init__"),
        ("_pivot.py", "__init__"),
        ("_pivot_cache.py", "__init__"),
        ("_sheet.py", "__init__"),
        ("_sheet.py", "__iter__"),
        ("_sheet.py", "__contains__"),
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
        ("_workbook.py", "__post_init__"),
        ("_workbook.py", "_array_payload"),
    ),
    "an internal invariant no caller's argument reaches": (("_c.py", "decode_cstr"),),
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
        if name in ARGUMENT_EXCEPTIONS and node.args and _written_in_place(node.args[0]):
            site = (module, enclosing.get(id(node), ""))
            if site not in exempt:
                yield node.lineno, f"{name} message is written in place; build it with _argument_message"
            elif site not in EXEMPT[CALL_SHAPE] and _reports_the_value(node.args[0]):
                yield node.lineno, f"{name} message reports the value (got ...)"


def check_package(root: Path = REPO_ROOT) -> List[str]:
    """``path:line: reason`` for every refusal in the package under ``root``."""
    findings = []
    for path in sorted((root / PACKAGE_DIR).glob("*.py")):
        for line, reason in check_source(path.name, path.read_text(encoding="utf-8")):
            findings.append(f"{path.relative_to(root)}:{line}: {reason}")
    return findings


def main() -> int:
    findings = check_package()
    for finding in findings:
        print(finding)
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
