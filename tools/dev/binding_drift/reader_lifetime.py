"""A native-addon spec reader lives as long as the C call that consumes what it read.

`CheckedSpecReader` owns the strings and colour-transform lists it hands out (`KeepString`, `KeepTransforms`), so a
record filled by `Read*(reader, ..., record)` points into the reader. A reader declared in a block narrower than the
`fm_*` call that takes the record frees that storage first. This check flags a reader declared inside a nested block
that fills a variable declared outside the block, when that variable reaches an `fm_*` call after the block closes.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import List

from .surface_files import REPO_ROOT

_NODE_ADDON_DIR = REPO_ROOT / "src" / "node_addon"
_DECL = re.compile(r"^(\s+)CheckedSpecReader\s+(\w+)\s*\(")
_STRING = re.compile(r'"(?:\\.|[^"\\])*"')


def _code(line: str) -> str:
    """`line` without string literals and its trailing `//` comment."""
    return _STRING.sub('""', line).split("//", 1)[0]


def _filled_outer_names(block: List[str], reader: str) -> List[str]:
    """Bare names passed beside `reader` to a free function in `block` and not declared inside it."""
    text = "\n".join(_code(line) for line in block)
    names: List[str] = []
    for match in re.finditer(r"\b\w+\(\s*" + reader + r"\s*,([^;]*)\)", text):
        for arg in match.group(1).split(","):
            name = re.match(r"\s*&?\s*([A-Za-z_]\w*)", arg)
            if name is None or name.group(1) in names:
                continue
            ident = name.group(1)
            if re.search(r"\b[\w:<>]+[\s*&]+" + ident + r"\s*[;=({]", text):
                continue
            names.append(ident)
    return names


def check_file(path: Path) -> List[str]:
    """One problem per reader in `path` that goes out of scope before the `fm_*` call that takes its record."""
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    problems: List[str] = []
    for start, line in enumerate(lines):
        decl = _DECL.match(line)
        if decl is None or len(decl.group(1)) <= 2:
            continue
        depth = 0
        end = start
        while end < len(lines):
            code = _code(lines[end])
            depth += code.count("{") - code.count("}")
            if depth < 0:
                break
            end += 1
        names = _filled_outer_names(lines[start:end], decl.group(2))
        tail = end + 1
        statement = ""
        while tail < len(lines) and not lines[tail].startswith("}"):
            statement += " " + _code(lines[tail])
            if ";" in statement or "{" in statement:
                call = re.search(r"\bfm_\w+\(", statement)
                for name in list(names) if call else []:
                    if re.search(r"\b" + name + r"\b", statement[call.start() :]):
                        rel = path.relative_to(REPO_ROOT) if path.is_relative_to(REPO_ROOT) else path
                        problems.append(
                            f"reader-lifetime: {rel}:{start + 1}: `{decl.group(2)}` is declared in a block that "
                            f"closes before `{name}` reaches an fm_* call at line {tail + 1}"
                        )
                        names.remove(name)
                statement = ""
            tail += 1
    return problems


def check_reader_lifetime(root: Path = _NODE_ADDON_DIR) -> List[str]:
    """Runs `check_file` over every `.cc` under `root`."""
    problems: List[str] = []
    for path in sorted(root.rglob("*.cc")):
        problems.extend(check_file(path))
    return problems
