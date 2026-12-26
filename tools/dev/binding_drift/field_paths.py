"""A WASM reader nested under a record path names each key it reads by that path.

A WASM helper that reads one record of a larger argument takes the record's message path as a parameter (`field`,
`parent` or `path`). A key it reads must report `<that path>.<key>`: a bare string literal as the message path of a
`reader.<method>(owner, "key", ..., "<path>")` call drops the parent, so the refusal names `input.text` where the
caller passed `input.title`. The native reader derives paths from the owner it registered, so only WASM is checked.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import List

from .patch_reads import _functions
from .surface_files import REPO_ROOT

_WASM_DIR = REPO_ROOT / "src" / "wasm"
_PATH_PARAM = re.compile(r"(?:const\s+char\s*\*|std::string_view|const\s+std::string\s*&)\s*(field|parent|path)\b")
_CALL = re.compile(r"\b(\w+)(?:\.|->)(\w+)\(")
_KEY = re.compile(r'"\w+"')
_LITERAL = re.compile(r'"[^"]*"')


def _arguments(text: str, at: int) -> List[str]:
    """The top-level arguments of the call whose `(` ends just before `text[at]`."""
    depth, current, out = 0, "", []
    i = at
    while i < len(text):
        c = text[i]
        if c == '"':
            j = i + 1
            while j < len(text) and text[j] != '"':
                j += 2 if text[j] == "\\" else 1
            current += text[i : j + 1]
            i = j + 1
            continue
        if c in "([{":
            depth += 1
        elif c in ")]}":
            if depth == 0:
                out.append(current.strip())
                return out
            depth -= 1
        if c == "," and depth == 0:
            out.append(current.strip())
            current = ""
        else:
            current += c
        i += 1
    return out


def check_text(rel: str, text: str) -> List[str]:
    """One problem per keyed read in a path-taking function of `text` whose message path is a bare literal."""
    problems: List[str] = []
    for fn in _functions(rel, text):
        param = _PATH_PARAM.search(fn.sig)
        if param is None:
            continue
        for call in _CALL.finditer(fn.body):
            args = _arguments(fn.body, call.end())
            if len(args) < 3 or not _KEY.fullmatch(args[1]):
                continue
            for arg in args[2:]:
                if _LITERAL.fullmatch(arg):
                    problems.append(
                        f"field-paths: {rel}:{fn.line}: {fn.short} reads {args[1]} with the message path {arg}; "
                        f"derive it from `{param.group(1)}` (binding::field_path)"
                    )
    return problems


def check_field_paths(root: Path = _WASM_DIR) -> List[str]:
    """Runs `check_text` over every `.cpp` and `.h` under `root`."""
    problems: List[str] = []
    for path in sorted([*root.rglob("*.cpp"), *root.rglob("*.h")]):
        rel = path.relative_to(REPO_ROOT).as_posix() if path.is_relative_to(REPO_ROOT) else path.as_posix()
        problems.extend(check_text(rel, path.read_text(encoding="utf-8")))
    return problems
