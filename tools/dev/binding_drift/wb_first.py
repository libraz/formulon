"""Every C entry point that takes `wb` refuses a NULL `wb` first among its NULL-pointer refusals, and by name.

An entry point is an `extern "C"` definition under src/c_api/parts or src/c_api/generated with a parameter named
`wb`. Its body is read in source order up to its first NULL-pointer refusal: a `null_argument(...)` call or a direct
`kBindingNullPointer` status, either in the body or reached through a call to a function defined under src/c_api.
That refusal must sit under `if (wb == nullptr)` (or `if (!wb)`) and read `null_argument("wb")`.

A helper is trusted by reading it, not by name: a call that passes `wb` is followed into the callee with the
callee's own parameter in its place, and a call that does not pass it counts as a refusal of something else when
the callee can refuse a NULL pointer. Value checks (finite numbers, record sizes, enum domains, `null_field` on a
record member) are not refusals, so they may run before `wb` is checked.

An out reset is the one write through a parameter allowed before `wb` is checked: `if (out != nullptr) { *out = v; }`
with `v` a zero, `nullptr`, `false`, an `FM_` constant or a value-initialised record, so an out the entry point clears
on failure is cleared even when `wb` is NULL. Any other write through a parameter ahead of the `wb` refusal
(unguarded, or storing a computed value) fails. An entry point with no NULL-pointer refusal at all
(`fm_workbook_destroy`) passes.

Every pointer given to `check_wb_pointers` or `check_wb_args` is evaluated before any of them is tested, so none may
reach through another (`p->x`, `p.x`, `*p`, `p[i]`): a member of a record is tested after the record pointer, in its
own guard.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from .surface_files import REPO_ROOT

_C_API_DIR = REPO_ROOT / "src" / "c_api"
_KEYWORDS = frozenset(
    {"if", "for", "while", "switch", "return", "sizeof", "static_cast", "reinterpret_cast", "const_cast", "catch"}
)
_HEAD_RE = re.compile(r"^(?!\s|#|}|namespace\b|using\b|struct\b|class\b|enum\b|typedef\b)[^;{}()]*?\b(\w+)\(", re.M)
_CALL_RE = re.compile(r"\b([A-Za-z_]\w*)\s*\(")
_REFUSAL_RE = re.compile(r"\bnull_argument\s*\(|\bkBindingNullPointer\b")
_GUARD_CALL_RE = re.compile(r"\bcheck_wb_(?:pointers|args)\s*\(")
_PLAIN_POINTER_RE = re.compile(r"^[A-Za-z_]\w*$")
# A statement storing through a parameter: `*p`, `p->m` or `p[i]` as the target of `=` or a compound assignment,
# after a statement boundary, an unbraced `if (...)`/`for (...)` head or `else`.
_WRITE_RE = re.compile(
    r"(?:(?<=[;{})])|(?<=\belse)|^)\s*(?:\*\s*(\w+)|(\w+)\s*->\s*\w+|(\w+)\s*\[[^\];]*\])"
    r"\s*((?:<<|>>|[-+*/%&|^])?=)(?!=)\s*([^;]*);"
)
_RESET_VALUE_RE = re.compile(r"^(?:nullptr|0[uU]?|false|FM_[A-Z0-9_]+|\w*\{\})$")


class Definition:
    """One function definition: its name, parameters, body text and source location."""

    def __init__(
        self,
        name: str,
        params: List[str],
        body: str,
        raw: str,
        path: str,
        line: int,
        extern: bool,
        signature: str,
        body_line: int,
    ):
        self.name = name
        self.params = params
        self.body = body
        self.raw = raw
        self.path = path
        self.line = line
        self.extern = extern
        self.signature = signature
        self.body_line = body_line


def _scrub(text: str) -> str:
    """`text` with comments blanked and string/char literal contents replaced, offsets kept."""
    out = list(text)
    i = 0
    n = len(text)
    while i < n:
        c = text[i]
        if text.startswith("//", i):
            j = text.find("\n", i)
            j = n if j < 0 else j
            out[i:j] = " " * (j - i)
            i = j
        elif text.startswith("/*", i):
            j = text.find("*/", i + 2)
            j = n if j < 0 else j + 2
            out[i:j] = [ch if ch == "\n" else " " for ch in text[i:j]]
            i = j
        elif c in "\"'":
            j = i + 1
            while j < n and text[j] != c:
                j += 2 if text[j] == "\\" else 1
            out[i + 1 : j] = "x" * (j - i - 1)
            i = j + 1
        else:
            i += 1
    return "".join(out)


def _close(text: str, start: int, opening: str, closing: str) -> int:
    """Index of the bracket closing the one at `start`."""
    depth = 0
    for i in range(start, len(text)):
        if text[i] == opening:
            depth += 1
        elif text[i] == closing:
            depth -= 1
            if depth == 0:
                return i
    return -1


def _split_args(text: str) -> List[str]:
    """Top-level comma split of an argument or parameter list."""
    parts: List[str] = []
    depth = 0
    cur = []
    for i, c in enumerate(text):
        if c in "(<[{":
            depth += 1
        elif c in ")>]}" and text[i - 1 : i + 1] != "->":
            depth -= 1
        if c == "," and depth == 0:
            parts.append("".join(cur).strip())
            cur = []
        else:
            cur.append(c)
    if "".join(cur).strip():
        parts.append("".join(cur).strip())
    return parts


def _param_name(param: str) -> str:
    param = param.split("=")[0].strip()
    m = re.search(r"(\w+)\s*(?:\[\s*\w*\s*\])?$", param)
    return m.group(1) if m else ""


def collect_definitions(c_api_dir: Path = _C_API_DIR) -> Dict[str, List[Definition]]:
    """Every function definition at namespace level in src/c_api (sources and headers), keyed by name."""
    defs: Dict[str, List[Definition]] = {}
    paths = sorted(c_api_dir.rglob("*.cpp")) + sorted(c_api_dir.rglob("*.h"))
    for path in paths:
        raw = path.read_text(encoding="utf-8", errors="replace")
        text = _scrub(raw)
        for m in _HEAD_RE.finditer(text):
            name = m.group(1)
            if name in _KEYWORDS:
                continue
            open_paren = m.end() - 1
            close_paren = _close(text, open_paren, "(", ")")
            if close_paren < 0:
                continue
            rest = re.match(r"\s*(?:const\s*)?(?:noexcept\s*)?(?:->\s*[\w:<>*& ]+)?\s*\{", text[close_paren + 1 :])
            if rest is None:
                continue
            brace = close_paren + rest.end()
            end = _close(text, brace, "{", "}")
            if end < 0:
                continue
            params = [_param_name(p) for p in _split_args(text[open_paren + 1 : close_paren])]
            defs.setdefault(name, []).append(
                Definition(
                    name,
                    params,
                    text[brace + 1 : end],
                    raw[brace + 1 : end],
                    path.relative_to(c_api_dir).as_posix(),
                    text.count("\n", 0, m.start()) + 1,
                    'extern "C"' in raw[m.start() : m.start() + 12],
                    text[open_paren + 1 : close_paren],
                    text.count("\n", 0, brace + 1) + 1,
                )
            )
    return defs


OK = "ok"
NONE = "none"


def _enclosing_condition(body: str, pos: int) -> Optional[str]:
    """The condition of the innermost `if (...)` whose block or statement contains `pos`."""
    best = None
    for m in re.finditer(r"\bif\s*\(", body[:pos]):
        open_paren = m.end() - 1
        close_paren = _close(body, open_paren, "(", ")")
        if close_paren < 0 or close_paren > pos:
            continue
        after = body[close_paren + 1 :].lstrip()
        start = len(body) - len(after)
        if after.startswith("{"):
            end = _close(body, start, "{", "}")
        else:
            end = body.find(";", start)
        if start <= pos <= end:
            best = body[open_paren + 1 : close_paren]
    return best


def _normalize(cond: str) -> str:
    cond = re.sub(r"\s+", "", cond)
    while cond.startswith("(") and _close(cond, 0, "(", ")") == len(cond) - 1:
        cond = cond[1:-1]
    return cond


def _write_target(m: re.Match) -> str:
    return m.group(1) or m.group(2) or m.group(3)


def _is_out_reset(body: str, m: re.Match) -> bool:
    """True for `*p = <literal>;` directly under `if (p != nullptr)`."""
    target = m.group(1)
    if target is None or m.group(4) != "=" or not _RESET_VALUE_RE.match(re.sub(r"\s+", "", m.group(5))):
        return False
    cond = _enclosing_condition(body, m.start(1))
    return cond is not None and _normalize(cond) in (f"{target}!=nullptr", f"nullptr!={target}", target)


class Analyzer:
    def __init__(self, defs: Dict[str, List[Definition]]):
        self.defs = defs
        self.memo: Dict[Tuple[int, Optional[str]], str] = {}

    def verdict(self, d: Definition, param: Optional[str], stack: Tuple[int, ...] = ()) -> str:
        """OK when the first NULL-pointer refusal names `param`, NONE with no refusal, else the failure text."""
        key = (id(d), param)
        if key in self.memo:
            return self.memo[key]
        if id(d) in stack:
            return NONE
        result = self._scan(d, param, stack + (id(d),))
        self.memo[key] = result
        return result

    def _scan(self, d: Definition, param: Optional[str], stack: Tuple[int, ...]) -> str:
        body = d.body
        raw = d.raw
        events: List[Tuple[int, str, re.Match]] = []
        for m in _REFUSAL_RE.finditer(body):
            events.append((m.start(), "refusal", m))
        for m in _WRITE_RE.finditer(body):
            if _write_target(m) in d.params and not _REFUSAL_RE.search(m.group(5)):
                events.append((m.start(), "write", m))
        for m in _CALL_RE.finditer(body):
            name = m.group(1)
            if name in _KEYWORDS or name == "null_argument" or name not in self.defs or name == d.name:
                continue
            events.append((m.start(), "call", m))
        events.sort(key=lambda e: e[0])
        for pos, kind, m in events:
            if kind == "refusal":
                return self._judge_refusal(body, raw, pos, m, param)
            if kind == "write":
                if param is not None and not _is_out_reset(body, m):
                    target = _write_target(m)
                    guard = f"`if ({target} != nullptr)`"
                    return f"writes through `{target}` before wb is checked, outside an {guard} reset"
                continue
            close = _close(body, m.end() - 1, "(", ")")
            args = _split_args(body[m.end() : close]) if close > 0 else []
            result = self._judge_call(m.group(1), args, param, stack)
            if result != NONE:
                return result
        return NONE

    def _judge_refusal(self, body: str, raw: str, pos: int, m: re.Match, param: Optional[str]) -> str:
        cond = _enclosing_condition(body, pos)
        literal = ""
        if m.group(0).startswith("null_argument"):
            close = _close(body, m.end() - 1, "(", ")")
            literal = raw[m.end() : close].strip()
        if param is not None and cond is not None:
            c = _normalize(cond)
            if c in (f"{param}==nullptr", f"!{param}", f"nullptr=={param}"):
                return OK if literal == '"wb"' else f"refuses a NULL wb as {literal or 'a direct status'}, not by name"
            if re.search(rf"\b{re.escape(param)}\b", cond):
                return f"tests wb together with another condition (`{_normalize(cond)}`) under one refusal"
        what = f"`{_normalize(cond)}`" if cond is not None else "a NULL pointer"
        return f"refuses {what} before naming wb"

    def _judge_call(self, name: str, args: Sequence[str], param: Optional[str], stack: Tuple[int, ...]) -> str:
        candidates = [c for c in self.defs[name] if len(c.params) == len(args)] or self.defs[name]
        results = []
        for cand in candidates:
            callee_param = None
            if param is not None:
                for i, a in enumerate(args):
                    if re.sub(r"\s+", "", a) == param and i < len(cand.params):
                        callee_param = cand.params[i]
                        break
            r = self.verdict(cand, callee_param, stack)
            if r not in (OK, NONE):
                r = f"calls {name}, which {r}"
            results.append(r)
        failures = [r for r in results if r not in (OK, NONE)]
        if failures:
            return failures[0]
        if OK in results:
            return OK
        return NONE


def wb_first_failures(c_api_dir: Path = _C_API_DIR) -> List[Tuple[str, str, int, str]]:
    """(entry, file, line, reason) for each entry point whose first NULL-pointer refusal is not the named wb one."""
    defs = collect_definitions(c_api_dir)
    analyzer = Analyzer(defs)
    failures = []
    for name, group in sorted(defs.items()):
        for d in group:
            if not d.extern or not name.startswith("fm_") or "wb" not in d.params:
                continue
            r = analyzer.verdict(d, "wb")
            if r not in (OK, NONE):
                failures.append((name, d.path, d.line, r))
    return failures


def guard_argument_problems(c_api_dir: Path = _C_API_DIR) -> List[str]:
    """One problem per `check_wb_pointers` or `check_wb_args` pointer that reaches through a pointer."""
    problems: List[str] = []
    for path in sorted(c_api_dir.rglob("*.cpp")):
        text = _scrub(path.read_text(encoding="utf-8", errors="replace"))
        for m in _GUARD_CALL_RE.finditer(text):
            close = _close(text, m.end() - 1, "(", ")")
            args = _split_args(text[m.end() : close])
            if len(args) != 2 or not (args[1].startswith("{") and args[1].endswith("}")):
                continue
            for arg in _split_args(args[1][1:-1]):
                arg = arg.strip()
                if arg.startswith("{"):
                    arg = _split_args(arg[1:-1])[0]
                if not _PLAIN_POINTER_RE.match(arg.strip()):
                    line = text.count("\n", 0, m.start()) + 1
                    rel = path.relative_to(c_api_dir).as_posix()
                    problems.append(
                        f"wb-first: src/c_api/{rel}:{line} passes `{arg.strip()}` to {m.group(0)[:-1].strip()}; "
                        "every argument is read before any is tested, so test a member in its own guard"
                    )
    return problems


def check_wb_first(c_api_dir: Path = _C_API_DIR) -> List[str]:
    """One problem per entry point that does not refuse a NULL wb first and by name."""
    problems: List[str] = guard_argument_problems(c_api_dir)
    for name, path, line, reason in wb_first_failures(c_api_dir):
        problems.append(f"wb-first: {name} (src/c_api/{path}:{line}) {reason}")
    return problems
