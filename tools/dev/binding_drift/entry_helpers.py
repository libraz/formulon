"""The closed list of C API helpers an `extern "C"` entry may hand its sheet guard and counted edit to.

An entry whose body calls a helper in `ENTRY_HELPERS` by name owns that helper's body for the sheet-kind-guard and
R34 checks, as if it were written in the entry. Only this list is followed and only one level deep, so an arbitrary
callee never satisfies a check and a helper calling another helper adds nothing. A helper's definition is looked
up in the entry's own file first, then anywhere under src/c_api when exactly one file defines it (`static`, a
`template <...>` line and namespaces are allowed); a name defined in several other files gives the entry nothing.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict

ENTRY_HELPERS = (
    "cell_shift_edit",
    "patch_entry",
    "pivot_table_edit",
    "prepare_hyperlink",
    "row_col_edit",
    "set_field_order",
)

_BLANKED_RE = re.compile(r"//[^\n]*|/\*.*?\*/|\"(?:\\.|[^\"\\\n])*\"|'(?:\\.|[^'\\\n])*'", re.S)
_DEFINITION_RE = re.compile(
    r"^(?:(?:static|inline)\s+)*[A-Za-z_][\w:]*(?:<[^<>\n]*>)?[\s*&]+(" + "|".join(ENTRY_HELPERS) + r")\s*\(",
    re.M,
)
_CALL_RE = re.compile(r"\b(" + "|".join(ENTRY_HELPERS) + r")\s*(?:<[^<>;{}]*>\s*)?\(")


def blank(text: str) -> str:
    """`text` with comments and literals replaced by spaces, offsets and newlines kept."""
    return _BLANKED_RE.sub(lambda m: re.sub(r"[^\n]", " ", m.group(0)), text)


def c_scan(clean: str, start: int, stop: str) -> int:
    """Index of the first `stop` at bracket depth 0 from `start` in blanked C++, or `len(clean)`.

    Angle brackets are not brackets here: `->`, `<` and `>` are operators in a body.
    """
    depth = 0
    for i in range(start, len(clean)):
        char = clean[i]
        if depth == 0 and char == stop:
            return i
        if char in "([{":
            depth += 1
        elif char in ")]}":
            depth -= 1
    return len(clean)


def helper_definitions(c_api_dir: Path) -> Dict[str, Dict[str, str]]:
    """`{helper: {defining file: blanked body}}` for the listed helpers defined in the .cpp files under `c_api_dir`."""
    found: Dict[str, Dict[str, str]] = {}
    for path in sorted(c_api_dir.rglob("*.cpp")) if c_api_dir.is_dir() else ():
        clean = blank(path.read_text(encoding="utf-8", errors="replace"))
        for match in _DEFINITION_RE.finditer(clean):
            brace = c_scan(clean, match.end(), ")") + 1
            while brace < len(clean) and clean[brace].isspace():
                brace += 1
            if brace >= len(clean) or clean[brace] != "{":
                continue
            end = c_scan(clean, brace + 1, "}")
            found.setdefault(match.group(1), {}).setdefault(str(path), clean[brace : end + 1])
    return found


def expand(body: str, path: Path, helpers: Dict[str, Dict[str, str]]) -> str:
    """`body` (of an entry defined in `path`) followed by the body of each listed helper it calls outside comments
    and literals, once each."""
    out = [body]
    for name in dict.fromkeys(match.group(1) for match in _CALL_RE.finditer(blank(body))):
        sites = helpers.get(name, {})
        own = sites.get(str(path))
        if own is None and len(sites) == 1:
            own = next(iter(sites.values()))
        if own is not None:
            out.append(own)
    return "\n".join(out)
