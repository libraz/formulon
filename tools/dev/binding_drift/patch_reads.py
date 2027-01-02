"""A patch reader is used only on a `_patch_t`, and a `_patch_t` is read only through one.

A function of the WASM / Node glue that calls a patch primitive (`ClassifyPatchKey`, `Probe`, `Read*Op`, `Patch*`,
`js_patch_*`, `read_patch_arg`, a `WR*` field-table row) must resolve every read to a C record whose name ends in
`_patch_t`: through the `_op` argument, the `&var.member` destination or the `var.x_op =` target of the call, else
through the C record types the function mentions. A function that mentions a record with `fm_patch_op_t` members,
reads properties of a JS object (a typed reader call included) and assigns `_op` members must be a patch reader itself
or reach one by name; one that only sets `_op` from positional arguments is not a patch read. A function that assigns
`_op` members must not classify null or undefined by hand (`isNull()`, `= FM_PATCH_OP_CLEAR`) outside a reader call.
No header struct outside `_patch_t` may carry an `fm_patch_op_t` member. The reader definitions (`EXEMPT_FILES` and
the part of chart_patch.cc before its edits section) are not judged.

`EXCEPTION` is the one struct that carries patch operations under a `_spec_t` name, with the sites that read it. The
check reports the row itself once the struct or any site no longer matches. Names are matched, not types: a function
that reads a whole record and a patch through the same patch reader without naming `_op` is not told apart.
"""

from __future__ import annotations

import re
from typing import Dict, List, Mapping, Optional, Set, Tuple

from .surface_files import CAPI_HEADER, REPO_ROOT, _read

#: `(struct, ((site file, site function), ...), reason)`: a struct with `fm_patch_op_t` members that is not named
#: `_patch_t`, with every function that reads it.
EXCEPTION = (
    "fm_chart_preview_overrides_spec_t",
    (
        ("src/node_addon/parts/chart_read.cc", "PreviewChartData"),
        ("src/wasm/parts/workbook_chart_read.cpp", "previewChartData"),
    ),
    "carries keep/set members under a `_spec_t` name; the C type name is pending",
)

#: Files that define the patch readers, and `(file, marker)`: the functions of a file before its marker line define
#: readers too.
EXEMPT_FILES = (
    "src/node_addon/parts/addon_common.h",
    "src/node_addon/parts/argument_reader.cc",
    "src/node_addon/parts/chart_internal.h",
    "src/wasm/parts/embind_common.h",
    "src/wasm/parts/embind_patch.cpp",
)
EXEMPT_BEFORE = (("src/node_addon/parts/chart_patch.cc", "// ---- Creation and edits"),)

#: C records a patch reader may touch without being a patch: leaf values every record embeds.
LEAF_TYPES = frozenset({"fm_cell_rect_t", "fm_color_spec_t", "fm_gradient_stop_t", "fm_status_t", "fm_patch_op_t"})

_PRIMITIVE_RE = re.compile(
    r"\b(?:ClassifyPatchKey|Probe|Read(?:U32|I32|Double|Bool|String|Color|DrawingColor)?Op|ReadSource|Read\w*Patch"
    r"|Patch(?:Bool|I32|U32|I64|Color|Double|String|Nullable\w+|Rects|Ranges|Object|Array)"
    r"|js_patch_\w+|read_patch_arg|clear_unset)\s*\("
)
_CLASSIFIER_RE = re.compile(r"\b(?:ClassifyPatchKey|js_patch_key)\s*\(")
_HELPER_SIG_RE = re.compile(r"\bfm_patch_op_t\b|\bWrField\b")
_TABLE_ROW_RE = re.compile(r"\bWRN?(?:_SRC|_OBJ|_OBJ_OP)?\(\s*\"[^\"]*\"\s*,\s*(fm_\w+_t)\b")
_STRUCT_RE = re.compile(r"typedef\s+struct\s*\{(.*?)\}\s*(fm_[A-Za-z0-9_]+)\s*;", re.S)
_TYPE_RE = re.compile(r"\bfm_\w+_t\b")
_OP_ARG_RE = re.compile(r"(\w+)\s*(?:\.|->)\s*\w+_op\b")
_OP_ASSIGN_RE = re.compile(r"\b\w+_op\s*=(?!=)|(?<![=!<>])=(?!=)\s*(?:static_cast<[^>]*>\(\s*)?FM_PATCH_OP_")
_HAND_CLASSIFY_RE = re.compile(
    r"\b(?:isNull|IsNull|isUndefined|IsUndefined)\(\)|(?<![=!<>])=(?!=)\s*FM_PATCH_OP_CLEAR\b"
)
_DEST_RE = re.compile(r"&\s*(\w+)\s*(?:\.|->)")
_TARGET_RE = re.compile(r"(\w+)\s*(?:\.|->)\s*\w+_op\s*=\s*$")
_DIRECTIVE_RE = re.compile(r"^[ \t]*#(?:[^\n]*\\\n)*[^\n]*", re.M)
_OBJECT_READ_RE = re.compile(
    r"\.Get\(|\bHas\(|\bjs_value_present\(|\b(?!info\b)\w+\[\s*(?:\"[^\"]*\"|key)\s*\]"
    r"|\b(?:reader|r)\.[A-Za-z_]\w*\(\s*[\w.>-]+\s*,\s*(?:\"|key\b)"
)
_NAME_RE = re.compile(r"([A-Za-z_][\w:]*)\s*\(")
_FUNCTION_END_RE = re.compile(r"\)\s*(?:const\s*)?(?:noexcept\s*)?(?:override\s*)?$")


def _mask(text: str, strings: bool) -> str:
    """`text` with comments (and, if asked, string and char literals) blanked, newlines and offsets kept."""
    out: List[str] = []
    i, n = 0, len(text)
    while i < n:
        two = text[i : i + 2]
        if two == "//":
            j = text.find("\n", i)
            j = n if j < 0 else j
        elif two == "/*":
            j = text.find("*/", i + 2)
            j = n if j < 0 else j + 2
        elif strings and text[i] in "\"'":
            j = i + 1
            while j < n and text[j] != text[i] and text[j] != "\n":
                j += 2 if text[j] == "\\" else 1
            j = min(j + 1, n)
        else:
            out.append(text[i])
            i += 1
            continue
        out.append("".join(c if c == "\n" else " " for c in text[i:j]))
        i = j
    return "".join(out)


class _Function:
    """One function: its signature and body text, its first line and the line of its body."""

    def __init__(self, path: str, name: str, sig: str, body: str, line: int) -> None:
        self.path, self.name, self.sig, self.body, self.line = path, name, sig, body, line
        self.text = sig + body

    @property
    def short(self) -> str:
        return self.name.rsplit("::", 1)[-1]


def _functions(path: str, text: str) -> List[_Function]:
    """The functions of one source file: a signature ending in `)` followed by a brace-matched body."""
    code = _DIRECTIVE_RE.sub(lambda m: re.sub(r"[^\n]", " ", m.group(0)), _mask(text, strings=True))
    found: List[_Function] = []
    scope_start = 0
    i, n = 0, len(code)
    while i < n:
        c = code[i]
        if c in ";}":
            scope_start = i + 1
        elif c == "{":
            head = code[scope_start:i]
            head_text = head.strip()
            depth, j = 1, i + 1
            while j < n and depth:
                depth += (code[j] == "{") - (code[j] == "}")
                j += 1
            if re.match(r"(?:namespace|extern|class|struct)\b", head_text) and "(" not in head_text:
                scope_start = i + 1
                i += 1
                continue
            if _FUNCTION_END_RE.search(head_text) and "=" not in head_text.split("(", 1)[0]:
                match = _NAME_RE.search(head_text)
                if match:
                    start = scope_start + len(head) - len(head.lstrip())
                    found.append(
                        _Function(
                            path,
                            match.group(1),
                            _mask(text[start:i], strings=False),
                            _mask(text[i:j], strings=False),
                            text.count("\n", 0, start) + 1,
                        )
                    )
            i = scope_start = j
            continue
        i += 1
    return found


def _header_structs(header: str) -> Dict[str, str]:
    return {name: body for body, name in _STRUCT_RE.findall(_mask(header, strings=False))}


def _call_args(text: str, open_at: int) -> str:
    depth, j = 0, open_at
    while j < len(text):
        depth += (text[j] == "(") - (text[j] == ")")
        j += 1
        if depth == 0:
            break
    return text[open_at:j]


def _exempt(path: str, text: str, line: int) -> bool:
    if path in EXEMPT_FILES:
        return True
    return any(
        p == path and marker in text and line < text[: text.index(marker)].count("\n") + 1
        for p, marker in EXEMPT_BEFORE
    )


def _call_spans(body: str) -> List[Tuple[int, int]]:
    """`(start, end)` offsets of every patch primitive call of `body`, arguments included."""
    return [(m.start(), m.end() - 1 + len(_call_args(body, m.end() - 1))) for m in _PRIMITIVE_RE.finditer(body)]


def _record_types(fn: _Function, structs: Mapping[str, str]) -> Set[str]:
    return {t for t in _TYPE_RE.findall(fn.text) if t in structs and t not in LEAF_TYPES}


def _declared(fn: _Function, var: str, structs: Mapping[str, str]) -> Optional[str]:
    decl = re.search(r"\b(fm_\w+_t)\s*[&*]?\s*(?:const\s*)?\b" + re.escape(var) + r"\b", fn.text)
    return decl.group(1) if decl and decl.group(1) in structs else None


def _resolve(fn: _Function, structs: Mapping[str, str]) -> Tuple[Set[str], Set[str]]:
    """`(named, fallback)`: the records each call reads (its `_op` argument, `&var.member` destination or `var.x_op =`
    target), and the function's records when a call names none."""
    named: Set[str] = set()
    fallback: Set[str] = set()
    for call in _PRIMITIVE_RE.finditer(fn.body):
        args = _call_args(fn.body, call.end() - 1)
        names = [m.group(1) for m in _OP_ARG_RE.finditer(args)] + [m.group(1) for m in _DEST_RE.finditer(args)]
        target = _TARGET_RE.search(fn.body[: call.start()])
        if target:
            names.append(target.group(1))
        found = {t for t in (_declared(fn, v, structs) for v in names) if t}
        if found:
            named |= found
        else:
            fallback = _record_types(fn, structs)
    return named, fallback


def check_patch_reads(sources: Optional[Mapping[str, str]] = None, header: Optional[str] = None) -> List[str]:
    """Problems of the patch-reader rule, as `file:line: text`; `sources` maps repo paths to text."""
    if header is None:
        header = _read(CAPI_HEADER)
    if sources is None:
        sources = {}
        for root, suffixes in (("src/node_addon", (".cc", ".h")), ("src/wasm", (".cpp", ".h"))):
            for path in sorted((REPO_ROOT / root).rglob("*")):
                if path.suffix in suffixes:
                    sources[path.relative_to(REPO_ROOT).as_posix()] = path.read_text(encoding="utf-8")
    structs = _header_structs(header)
    op_structs = {name for name, body in structs.items() if "fm_patch_op_t" in body}
    problems: List[Tuple[str, int, str]] = []
    row_struct, row_sites, reason = EXCEPTION
    row_header = False
    row_matched: Set[Tuple[str, str]] = set()

    for name in sorted(op_structs):
        if not name.endswith("_patch_t"):
            if name == row_struct:
                row_header = True
            else:
                problems.append(("formulon_c.h", 0, f"{name} carries fm_patch_op_t members but is not a _patch_t"))

    functions = [
        f for path, text in sorted(sources.items()) for f in _functions(path, text) if not _exempt(path, text, f.line)
    ]
    readers = {f.short for f in functions if _PRIMITIVE_RE.search(f.body)}
    grew = True
    while grew:
        grew = False
        for f in functions:
            if f.short not in readers and any(re.search(r"\b" + re.escape(r) + r"\s*\(", f.body) for r in readers):
                readers.add(f.short)
                grew = True

    for path, text in sorted(sources.items()):
        if path in EXEMPT_FILES:
            continue
        for match in _TABLE_ROW_RE.finditer(_mask(text, strings=False)):
            line = text.count("\n", 0, match.start()) + 1
            if match.group(1) not in structs or not match.group(1).endswith("_patch_t"):
                problems.append((path, line, f"field table row reads {match.group(1)}, which is not a _patch_t"))

    def row_site(f: _Function, record: str) -> bool:
        if record == row_struct and (f.path, f.short) in row_sites:
            row_matched.add((f.path, f.short))
            return True
        return False

    for f in functions:
        if _HELPER_SIG_RE.search(f.sig) or _PRIMITIVE_RE.match(f.short + "("):
            continue
        op_types = {t for t in _TYPE_RE.findall(f.text) if t in op_structs}
        if _OP_ASSIGN_RE.search(f.body):
            spans = _call_spans(f.body)
            if any(not any(a <= m.start() < b for a, b in spans) for m in _HAND_CLASSIFY_RE.finditer(f.body)):
                problems.append(
                    (f.path, f.line, f"{f.short} classifies null or undefined by hand where it sets patch operations")
                )
        if _PRIMITIVE_RE.search(f.body):
            named, fallback = _resolve(f, structs)
            bad = {t for t in named if not t.endswith("_patch_t")}
            if fallback and not any(t.endswith("_patch_t") for t in fallback | named):
                bad |= fallback
            for t in sorted(bad):
                if not row_site(f, t):
                    problems.append(
                        (f.path, f.line, f"{f.short} reads {t} through a patch reader; it is not a _patch_t")
                    )
            if (
                not named
                and not fallback
                and any(not _CLASSIFIER_RE.match(m.group(0)) for m in _PRIMITIVE_RE.finditer(f.body))
            ):
                problems.append((f.path, f.line, f"{f.short} calls a patch reader on no C record"))
        elif op_types and f.short not in readers and _OP_ASSIGN_RE.search(f.body) and _OBJECT_READ_RE.search(f.body):
            forwarder = all(re.search(r"const\s+" + t + r"\s*[&*]", f.sig) for t in op_types) and not re.search(
                r"\b" + "|".join(op_types) + r"\b\s+\w+\s*[;={]", f.body
            )
            if not forwarder and not any(row_site(f, t) for t in sorted(op_types)):
                problems.append((f.path, f.line, f"{f.short} sets patch operations without a patch reader"))

    if not (row_header and row_matched == set(row_sites)):
        problems.append(
            (
                "tools/dev/binding_drift/patch_reads.py",
                0,
                f"exception row for {row_struct} ({reason}) no longer matches its struct and every site; update it",
            )
        )
    return [f"{path}:{line}: {text}" for path, line, text in sorted(set(problems))]
