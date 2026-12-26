"""A WASM reader nested under a record path names each field it reads by that path.

A WASM helper that reads one record of a larger argument takes the record's message path as a string parameter. A
call it makes must pass a label derived from that path: a bare string literal in a label position drops the parent,
so the refusal names `input.text` where the caller passed `input.title`.

Both sides are read from declarations, never from a name list or an argument position:

* the parent path of a function is a string parameter its body builds labels from: the first argument of
  `field_path` / `element_path`, an argument of `record_path`, an operand of `+ "."` / `+ "["`, or an argument
  passed whole into a label parameter of another call;
* the label parameters of a callee (a `JsNarrowNumericReader` method or a free function under `src/wasm`) are its
  string parameters named `field`, `label`, `path`, `where` or `parent` (or ending in `_path`), and those its own
  body builds labels from by the rule above, to a fixed point.

The native reader derives paths from the owner it registered at run time, so only WASM is checked.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, NamedTuple, Optional, Set, Tuple

from .patch_reads import _functions, _mask
from .surface_files import REPO_ROOT

_WASM_DIR = REPO_ROOT / "src" / "wasm"
_STRING_TYPE = re.compile(
    r"^(?:const\s+char\s*\*(?:\s*const)?|(?:const\s+)?std::string_view\s*&?|(?:const\s+)?std::string\s*&?)$"
)
_LABEL_NAMES = {"field", "label", "path", "where", "parent"}
_IDENT = re.compile(r"[A-Za-z_]\w*")
_CALL = re.compile(r"(?:(?:\.|->)\s*)?\b([A-Za-z_]\w*)\s*\(")
_DECL = re.compile(r"(?<![\w.>:])(?:[A-Za-z_][\w:]*::)?([A-Za-z_]\w*)\s*\(")
_DECL_END = re.compile(r"\s*(?:const\s*)?(?:noexcept\s*)?(?:override\s*)?(?:=\s*0\s*)?[;{]")
_LITERAL = re.compile(r'"(?:[^"\\]|\\.)*"')
_KEYWORDS = {
    "if",
    "for",
    "while",
    "switch",
    "return",
    "sizeof",
    "static_cast",
    "reinterpret_cast",
    "const_cast",
    "decltype",
    "alignof",
    "catch",
}


class Param(NamedTuple):
    type: str
    name: str
    has_default: bool


class Signature(NamedTuple):
    params: Tuple[Param, ...]
    labels: frozenset  # indices of the label parameters


def _matching(text: str, at: int) -> int:
    """The index of the `)` closing the `(` at `text[at - 1]`, or -1."""
    depth, i = 0, at
    while i < len(text):
        c = text[i]
        if c == '"':
            m = _LITERAL.match(text, i)
            i = m.end() if m else i + 1
            continue
        if c in "([{":
            depth += 1
        elif c in ")]}":
            if depth == 0:
                return i
            depth -= 1
        i += 1
    return -1


def _split(text: str, angles: bool = False) -> List[str]:
    """The top-level comma-separated parts of `text`, string literals and brackets kept whole; with `angles`,
    template argument lists too (a declaration's parameters, where `<` and `>` are not comparisons)."""
    depth, current, out, i = 0, "", [], 0
    while i < len(text):
        c = text[i]
        if c == '"':
            m = _LITERAL.match(text, i)
            end = m.end() if m else i + 1
            current += text[i:end]
            i = end
            continue
        if c in "([{" or (angles and c == "<" and text[i + 1 : i + 2] not in ("<", "=") and text[i - 1 : i] != "<"):
            depth += 1
        elif c in ")]}" or (angles and c == ">" and depth and text[i - 1 : i] != "-"):
            depth -= 1
        if c == "," and depth == 0:
            out.append(current.strip())
            current = ""
        else:
            current += c
        i += 1
    if current.strip():
        out.append(current.strip())
    return out


def _params(text: str) -> Optional[Tuple[Param, ...]]:
    """The parameters of a declaration's list, or None when a part is not `type name`."""
    out: List[Param] = []
    for part in _split(text, angles=True):
        if part == "void":
            continue
        decl, _, default = part.partition("=")
        decl = re.sub(r"\[\s*\]$", "", decl.strip())
        m = re.search(r"([A-Za-z_]\w*)$", decl)
        if m is None:
            return None
        type_text = decl[: m.start()].strip()
        if not type_text or not _IDENT.search(type_text):
            return None
        out.append(Param(re.sub(r"\s+", " ", type_text), m.group(1), bool(default.strip())))
    return tuple(out)


def _is_string(param: Param) -> bool:
    return bool(_STRING_TYPE.match(param.type.replace(" *", "*").replace(" &", "&")))


def _passed(arg: str, name: str) -> bool:
    """Whether call argument `arg` is parameter `name` passed whole (or its `c_str()`, or a null guard on it)."""
    arg = re.sub(r"\s+", "", arg)
    return bool(
        re.fullmatch(rf"(?:std::string(?:_view)?\()?{name}\)?(?:\.c_str\(\)|\.data\(\))?", arg)
        or re.match(rf"{name}!=nullptr\?{name}:", arg)
    )


class _Call(NamedTuple):
    name: str
    offset: int  # of the callee name in the body
    args: List[str]


def _calls(body: str) -> List[_Call]:
    out: List[_Call] = []
    for m in _CALL.finditer(body):
        if m.group(1) in _KEYWORDS:
            continue
        close = _matching(body, m.end())
        if close < 0:
            continue
        out.append(_Call(m.group(1), m.start(1), _split(body[m.end() : close])))
    return out


class Index:
    """The signatures of the functions `sources` declare, beside those of `base`, with their label parameters."""

    def __init__(self, sources: Dict[str, str], base: Optional["Index"] = None) -> None:
        self.signatures: Dict[str, List[Signature]] = {}
        self._bodies: List[Tuple[str, Tuple[Param, ...], str]] = []
        found: Dict[str, Set[Tuple[Param, ...]]] = {}
        for rel, text in sources.items():
            code = _mask(text, strings=False)
            for m in _DECL.finditer(code):
                head = code[max(0, m.start() - 1) : m.start()]
                if m.group(1) in _KEYWORDS or not re.match(r"[\s*&>]", head or " "):
                    continue
                before = code[: m.start()].rstrip()
                if not before or not re.search(r"[\w*&>]$", before) or re.search(r"\b(?:return|new|else)$", before):
                    continue
                close = _matching(code, m.end())
                if close < 0 or not _DECL_END.match(code, close + 1):
                    continue
                params = _params(code[m.end() : close])
                if params is None:
                    continue
                found.setdefault(m.group(1), set()).add(params)
            for fn in _functions(rel, text):
                params = self._sig_params(fn.sig, fn.short)
                if params is not None:
                    self._bodies.append((fn.short, params, fn.body))
        labels: Dict[Tuple[str, Tuple[Param, ...]], Set[int]] = {}
        for name, sigs in (base.signatures if base else {}).items():
            for sig in sigs:
                labels[(name, sig.params)] = set(sig.labels)
        for name, all_params in found.items():
            for params in all_params:
                labels.setdefault((name, params), set()).update(
                    i
                    for i, p in enumerate(params)
                    if _is_string(p) and (p.name in _LABEL_NAMES or p.name.endswith("_path"))
                )
        for name, params, _body in self._bodies:
            labels.setdefault((name, params), set())
        changed = True
        while changed:
            changed = False
            self.signatures = {}
            for (name, params), indices in labels.items():
                self.signatures.setdefault(name, []).append(Signature(params, frozenset(indices)))
            for name, params, body in self._bodies:
                derived = {i for i, p in enumerate(params) if _is_string(p) and self.builds_labels(body, p.name)}
                key = (name, params)
                if not derived <= labels[key]:
                    labels[key] |= derived
                    changed = True

    @staticmethod
    def _sig_params(sig: str, name: str) -> Optional[Tuple[Param, ...]]:
        m = re.search(rf"\b{re.escape(name)}\s*\(", sig)
        if m is None:
            return None
        close = _matching(sig, m.end())
        return _params(sig[m.end() : close]) if close >= 0 else None

    def label_indices(self, name: str, count: int) -> Optional[frozenset]:
        """The label positions of a call to `name` with `count` arguments; None when unknown or ambiguous."""
        fits = [
            s.labels
            for s in self.signatures.get(name, ())
            if len(s.params) >= count and sum(not p.has_default for p in s.params) <= count
        ]
        if not fits:
            return None
        below = {frozenset(i for i in labels if i < count) for labels in fits}
        return next(iter(below)) if len(below) == 1 else None

    def builds_labels(self, body: str, name: str) -> bool:
        """Whether `body` builds message labels from parameter `name`."""
        if re.search(rf"\b(?:field_path|element_path)\(\s*(?:std::string(?:_view)?\()?{name}\b", body):
            return True
        if re.search(rf"\brecord_path\([^;]*\b{name}\b", body):
            return True
        if re.search(rf'\b{name}\)?\s*\+\s*"[.\[]', body):
            return True
        for call in _calls(body):
            labels = self.label_indices(call.name, len(call.args))
            if labels and any(_passed(call.args[i], name) for i in labels):
                return True
        return False


def _sources(root: Path) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for path in sorted([*root.rglob("*.cpp"), *root.rglob("*.h")]):
        rel = path.relative_to(REPO_ROOT).as_posix() if path.is_relative_to(REPO_ROOT) else path.as_posix()
        out[rel] = path.read_text(encoding="utf-8")
    return out


_TREE_INDEX: Optional[Index] = None


def _tree_index() -> Index:
    global _TREE_INDEX
    if _TREE_INDEX is None:
        _TREE_INDEX = Index(_sources(_WASM_DIR))
    return _TREE_INDEX


def check_text(rel: str, text: str, index: Optional[Index] = None) -> List[str]:
    """One problem per bare literal a path-taking function of `text` passes as a label; callees resolve through
    `index`, which holds `text`'s declarations (the WASM tree's with those of `text` added when not given)."""
    index = index or Index({rel: text}, base=_tree_index())
    problems: List[str] = []
    for fn in _functions(rel, text):
        params = Index._sig_params(fn.sig, fn.short)
        if not params:
            continue
        parents = [p.name for p in params if _is_string(p) and index.builds_labels(fn.body, p.name)]
        if not parents:
            continue
        for call in _calls(fn.body):
            labels = index.label_indices(call.name, len(call.args))
            if not labels:
                continue
            for i in sorted(labels):
                if not _LITERAL.fullmatch(call.args[i]):
                    continue
                line = fn.line + fn.sig.count("\n") + fn.body.count("\n", 0, call.offset)
                key = _key_argument(index, call)
                what = f"reads {key} with the message path" if key else f"passes {call.name} the message path"
                problems.append(
                    f"field-paths: {rel}:{line}: {fn.short} {what} {call.args[i]}; "
                    f"derive it from `{parents[0]}` (binding::field_path)"
                )
    return problems


def _key_argument(index: Index, call: _Call) -> Optional[str]:
    """The literal `key` argument of `call`, when its declaration names one."""
    for sig in index.signatures.get(call.name, ()):
        for i, p in enumerate(sig.params):
            if p.name == "key" and i < len(call.args) and _LITERAL.fullmatch(call.args[i]):
                return call.args[i]
    return None


def check_field_paths(root: Path = _WASM_DIR) -> List[str]:
    """Runs `check_text` over every `.cpp` and `.h` under `root`."""
    sources = _sources(root)
    index = Index(sources)
    problems: List[str] = []
    for rel, text in sources.items():
        problems.extend(check_text(rel, text, index))
    return problems
