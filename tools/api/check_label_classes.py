#!/usr/bin/env python3
"""Check that every `<Class>.<method>` label in the bindings names the public class that owns the method.

An argument error leads with the call (`WorkbookOoxml.addFont record has no field bogus`). The class of a label
is the one the method is published on, which tools/api/names.yaml fixes:

- a `scope: workbook` op on `Workbook`, a `scope: sheet` op on `Sheet`; with `namespace: ooxml`, on
  `WorkbookOoxml` / `SheetOoxml` instead;
- an op with `handle:` on its handle classes, or the base class they share;
- a `scope: process` op on `Formulon`, or on `Workbook` as a static.

Over the binding sources this refuses a string literal that starts with `<Class>.<method>`, where `<method>` is
a name some op publishes, and `<Class>` is not one of that method's owners. A literal naming a method no op
publishes is not a label and is ignored.

A literal may name a base class (`Drawing.update`) only while the JS facade relabels the method to the concrete
class: `KEY_FALLBACKS` lists the base of each concrete class in packages/npm/common.mjs, and `installErrorLabels`
runs on the base and each of them. Without that pairing the base name would reach a caller.

A label built from a runtime variable (a class name held in a variable or a computed method) is out of scope.

The facade rows that pair an owner string with a class (`facadeClasses`, `argumentForms`, `guarded`, the error
labels) must carry that class's own name, and a C++ label built by concatenating a class word with a `.` and a
method name is held to the same owners as a literal.

The native layer must not retry a label under another class: its argument-name lookup reads the generated table
by the one label. Exit 0 when nothing is refused; otherwise print `path:line: literal (expected owners)` per
finding and exit 1.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Dict, FrozenSet, Iterable, Iterator, List, Optional, Tuple

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT))
sys.path.insert(0, str(REPO_ROOT / "tools" / "codegen"))

import facade_scope  # noqa: E402

from tools.dev.binding_drift.api_conventions import (  # noqa: E402
    common_base,
    entry_handle,
    handle_classes,
    handle_name,
)

#: The binding sources whose string literals are scanned, as globs from the repository root.
SOURCES = (
    "src/wasm/parts/*.cpp",
    "src/node_addon/**/*.cc",
    "src/node_addon/generated/*.inc",
    "src/c_api/generated/*.inc",
    "packages/npm/common.mjs",
    "packages/npm-native/*.mjs",
    "packages/python/formulon/*.py",
)
COMMON_MJS = "packages/npm/common.mjs"
NATIVE_LABELS = "src/node_addon/parts/workbook_class.cc"

#: A string literal that opens with `Class.method`: the quote is not itself preceded by a word or quote character.
_LABEL = re.compile(r"""(?<![\w"'`\\])["'`]([A-Z][A-Za-z0-9]*)\.([A-Za-z_][A-Za-z0-9_]*)""")
_COMMENT_LINE = re.compile(r"^\s*(?://|\*|/\*|#)")
_TRAILING_COMMENT = re.compile(r"\s//\s.*$")

Owners = Dict[str, FrozenSet[str]]


def _with_subclasses(members: List[str], bases: Dict[str, str]) -> set:
    """`members` and every handle class that extends one of them: a base class's method is also its subclasses'."""
    return {cls for cls in (*members, *bases) if cls in members or bases.get(cls) in members}


def owners_by_method(ledger: facade_scope.Ledger) -> Owners:
    """`{method name: {class, ...}}` over every JS and Python name an op or list publishes or registers raw, and
    the module functions of the `Formulon` object."""
    bases = ledger.handle_bases()
    out: Dict[str, set] = {name: {"Formulon"} for name in facade_scope.module_members()}
    for _key, entry in facade_scope._ops(ledger):
        classes: set
        if entry_handle(entry) is not None:
            members = handle_classes(entry)
            classes = {*_with_subclasses(members, bases), common_base(members, bases)}
        elif entry.get("scope") == "process":
            classes = {"Formulon", "Workbook"}
        else:
            owner = facade_scope.owner_class(entry)
            classes = {owner} if owner else set()
        for language in facade_scope.LANGUAGES if classes else ():
            names = {entry.get(language), handle_name(entry, language, ledger.collections)}
            drop = entry.get("drop")
            names.add(drop.get(language) if isinstance(drop, dict) else None)
            for name in names:
                if isinstance(name, str):
                    out.setdefault(name, set()).update(classes)
    return {name: frozenset(classes) for name, classes in out.items()}


def _code_lines(path: str, text: str) -> Iterator[Tuple[int, str]]:
    """`(line number, line)` of the lines of `text` that can hold a string literal: no comment-only line, no
    trailing `//` comment and, in Python, nothing inside a triple-quoted docstring."""
    in_docstring = False
    for number, line in enumerate(text.splitlines(), 1):
        if path.endswith(".py"):
            toggles = line.count('"""') % 2 == 1
            if in_docstring or toggles:
                in_docstring ^= toggles
                continue
        if _COMMENT_LINE.match(line):
            continue
        yield number, _TRAILING_COMMENT.sub("", line)


def known_classes(owners: Owners) -> FrozenSet[str]:
    """Every class that owns a method: a literal led by any other word is not a label."""
    return frozenset().union(*owners.values())


#: A label a C++ source builds from a class word and a method name: `field_path("C", "m")`, `"C" + ".m"`,
#: `std::string("C") + ".m"` and `"C." + "m"`.
_BUILT_LABELS = (
    re.compile(r"""field_path\(\s*"([A-Z]\w*)"\s*,\s*"(\w+)"\s*\)"""),
    re.compile(r"""\bstring\(\s*"([A-Z]\w*)"\s*\)\s*\+\s*"\.(\w+)"""),
    re.compile(r"""(?<![\w(])"([A-Z]\w*)"\s*\+\s*"\.(\w+)"""),
    re.compile(r"""(?<![\w(])"([A-Z]\w*)\."\s*\+\s*"(\w+)\""""),
)


def _built_labels(path: str, text: str) -> Iterator[Tuple[int, str, str]]:
    """`(line, class, method)` of every label a C++ source in `text` builds by joining a class word and a method."""
    if not path.endswith((".cpp", ".cc", ".h", ".inc")):
        return
    kept = dict(_code_lines(path, text))
    code = "\n".join(kept.get(number, "") for number in range(1, text.count("\n") + 2))
    for pattern in _BUILT_LABELS:
        for match in pattern.finditer(code):
            yield code.count("\n", 0, match.start()) + 1, match.group(1), match.group(2)


def check_source(path: str, text: str, owners: Owners) -> List[Tuple[int, str, FrozenSet[str]]]:
    """`(line, literal, owners)` per label in `text` whose class is not among the owners of its method."""
    found = []
    classes = known_classes(owners)
    for number, cls, method in _built_labels(path, text):
        expected = owners.get(method)
        if expected is not None and cls in classes and cls not in expected:
            found.append((number, f"{cls}.{method}", expected))
    for number, line in _code_lines(path, text):
        for match in _LABEL.finditer(line):
            cls, method = match.group(1), match.group(2)
            expected = owners.get(method)
            if expected is not None and cls in classes and cls not in expected:
                found.append((number, f"{cls}.{method}", expected))
    return found


def base_literals(path: str, text: str, owners: Owners, bases: Iterable[str]) -> List[Tuple[int, str]]:
    """`(line, literal)` of every label in `text` that names one of the base classes `bases` and a known method."""
    base_set = frozenset(bases)
    out = []
    for number, line in _code_lines(path, text):
        for match in _LABEL.finditer(line):
            if match.group(1) in base_set and match.group(2) in owners:
                out.append((number, f"{match.group(1)}.{match.group(2)}"))
    return out


def check_base_pairing(common: str, bases: Dict[str, str]) -> List[str]:
    """What the facade lacks to relabel each base class to its concrete class: the problems, one per gap.

    `common` is the text of packages/npm/common.mjs; `bases` is `{concrete class: base class}`."""
    problems = []
    fallbacks = re.search(r"\bKEY_FALLBACKS\s*=\s*Object\.freeze\(\{(.*?)\}\)", common, re.S)
    table = fallbacks.group(1) if fallbacks else ""
    labelled = [
        re.findall(r"\b[A-Z]\w*", group)
        for group in re.findall(r"for \(const cls of \[([^\]]*)\]\) installErrorLabels\(", common)
    ]
    for concrete, base in sorted(bases.items()):
        if not re.search(rf"\b{concrete}:\s*\[[^\]]*'{base}'", table):
            problems.append(f"KEY_FALLBACKS does not map {concrete} to {base}")
        if not any(base in names and concrete in names for names in labelled):
            problems.append(f"installErrorLabels does not relabel {base} and {concrete} to the concrete class")
    return problems


_OWNER_ROW = re.compile(r"\[\s*'(\w+)',\s*(\w+)\s*[,\]]")


def check_owner_rows(common: str, classes: Iterable[str]) -> List[str]:
    """The problems in the facade rows of `common` that pair an owner string with a class (`['WorkbookOoxml',
    WorkbookOoxml, ...]` in `facadeClasses`, `argumentForms`, `guarded` and the error labels): the string must be
    the class's own name, each `ooxml` class must appear in every kind of row, and `installForwarders` must treat
    the `ooxml` classes as facade classes."""
    wanted = frozenset(classes)
    problems = []
    seen: Dict[str, int] = {}
    for match in _OWNER_ROW.finditer(common):
        owner, cls = match.group(1), match.group(2)
        if cls in wanted:
            seen[cls] = seen.get(cls, 0) + 1
            if owner != cls:
                line = common.count("\n", 0, match.start()) + 1
                problems.append(f"line {line}: the row of class {cls} names its owner {owner!r}")
    for cls in sorted(c for c in wanted if c.endswith("Ooxml")):
        if seen.get(cls, 0) < 4:
            problems.append(f"fewer than 4 owner rows pair {cls} with its name: {seen.get(cls, 0)}")
        facade = re.search(r"const facade = \[([^\]]*)\]\.includes\(owner\)", common)
        if facade is None or f"'{cls}'" not in facade.group(1):
            problems.append(f"installForwarders does not treat {cls} as a facade class")
    return problems


def check_native_labels(text: str) -> List[Tuple[int, str]]:
    """`(line, text)` of every place the native argument-name lookup retries a label under an `Ooxml` class."""
    return [(number, line.strip()) for number, line in _code_lines(NATIVE_LABELS, text) if re.search(r"Ooxml\.", line)]


def _sources(root: Path) -> Iterator[Path]:
    seen = set()
    for pattern in SOURCES:
        for path in sorted(root.glob(pattern)):
            if path.is_file() and path not in seen:
                seen.add(path)
                yield path


def check_texts(
    texts: Dict[str, str],
    common: str,
    native: str,
    owners: Owners,
    bases: Dict[str, str],
    class_names: Iterable[str] = (),
) -> List[str]:
    """Every finding over `texts` (`{path: source}`), `common` (packages/npm/common.mjs) and `native` (the native
    label code), as `path:line: message`."""
    findings: List[str] = []
    base_used = False
    for path, text in texts.items():
        for number, literal, expected in check_source(path, text, owners):
            findings.append(f"{path}:{number}: {literal} (expected {' or '.join(sorted(expected))})")
        base_used = base_used or bool(base_literals(path, text, owners, set(bases.values())))
    findings += [f"{COMMON_MJS}: {problem}" for problem in check_owner_rows(common, class_names)]
    if base_used:
        findings += [f"{COMMON_MJS}: {problem}" for problem in check_base_pairing(common, bases)]
    for number, line in check_native_labels(native):
        findings.append(f"{NATIVE_LABELS}:{number}: a label is retried under an Ooxml class: {line}")
    return findings


def check_tree(root: Path = REPO_ROOT, ledger: Optional[facade_scope.Ledger] = None) -> List[str]:
    """Every finding over the binding sources under `root`."""
    ledger = ledger or facade_scope.load()
    texts = {path.relative_to(root).as_posix(): path.read_text(encoding="utf-8") for path in _sources(root)}
    common = (root / COMMON_MJS).read_text(encoding="utf-8")
    native = (root / NATIVE_LABELS).read_text(encoding="utf-8")
    class_names = [*facade_scope.SCOPE_CLASS.values(), *facade_scope.OOXML_CLASSES.values()]
    return check_texts(texts, common, native, owners_by_method(ledger), ledger.handle_bases(), class_names)


def main() -> int:
    findings = check_tree()
    for finding in findings:
        print(finding)
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
