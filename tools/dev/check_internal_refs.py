#!/usr/bin/env python3
"""Reject references to local-only material in tracked files.

The design corpus and the measurement notes live in gitignored directories, so
a tracked file that cites them points readers at something they cannot open.
This check scans every tracked text file for the citation shapes that cannot be
anything else:

  backup/<...>          a path into the gitignored corpus
  README §A, README M-3 a section or run label of a notes README
  round 5, rounds 1-3   a measurement batch number ("rounds 10^15" is a verb
                        and is not matched)
  result9.json,         a probe's output or script; a tracked fixture
  probe10.py            `results.json` is not matched
  api-conventions §5 rule 30
                        a section or rule of the local API rulebook

Bare run labels such as R20, X6 or D3 are not checked: they are also valid A1
references, and the test suites use those everywhere.

Stdlib only; run from the repository root.
"""

from __future__ import annotations

import re
import subprocess
import sys

# Each pattern with the literals one of which any match contains: a file holding none of them is not searched,
# since a pattern opening with \b gets no literal-prefix scan from `re`.
PATTERNS: list[tuple[str, tuple[str, ...], re.Pattern[str]]] = [
    ("gitignored corpus path", ("backup/",), re.compile(r"\bbackup/")),
    ("notes README section or label", ("README",), re.compile(r"\bREADME *(?:§|[A-Z]{1,2}-?[0-9])")),
    ("measurement batch number", ("round",), re.compile(r"\bround [0-9]+\b|\brounds [0-9]+ *- *[0-9]+\b")),
    (
        "probe output or script",
        ("result", "probe"),
        re.compile(r"\bresult(?:[0-9]+[a-z]?)?\.json\b|\bprobe[0-9]+\.py\b"),
    ),
    (
        "local API rulebook citation",
        ("api-conventions",),
        re.compile(r"\bapi-conventions(?:\.md)?(?: *(?:§|rule [0-9])|$)", re.M),
    ),
]


def tracked_files() -> list[str]:
    out = subprocess.run(["git", "ls-files", "-z"], check=True, capture_output=True).stdout
    skip = {".gitignore", "tools/dev/check_internal_refs.py"}
    return [p for p in out.decode("utf-8").split("\0") if p and p not in skip]


def file_hits(path: str, text: str) -> list[str]:
    """Each (line, label) hit of `text`, ordered by line and then by pattern.

    No pattern can match across a newline, so one search over the whole text finds what a per-line scan finds;
    only the lines that hold a match are split out.
    """
    found: dict[int, set[int]] = {}
    for index, (_, literals, pattern) in enumerate(PATTERNS):
        if not any(literal in text for literal in literals):
            continue
        for match in pattern.finditer(text):
            line_start = text.rfind("\n", 0, match.start()) + 1
            found.setdefault(line_start, set()).add(index)
    hits: list[str] = []
    for line_start in sorted(found):
        number = text.count("\n", 0, line_start) + 1
        line_end = text.find("\n", line_start)
        line = text[line_start:] if line_end < 0 else text[line_start : line_end + 1]
        for index in sorted(found[line_start]):
            hits.append(f"{path}:{number}: {PATTERNS[index][0]}: {line.strip()}")
    return hits


def main() -> int:
    hits: list[str] = []
    for path in tracked_files():
        try:
            with open(path, "rb") as fh:
                data = fh.read()
        except (FileNotFoundError, IsADirectoryError):
            continue
        # Invalid UTF-8 marks a binary fixture, which is not scanned.
        try:
            text = data.decode("utf-8")
        except UnicodeDecodeError:
            continue
        hits.extend(file_hits(path, text.replace("\r\n", "\n").replace("\r", "\n")))
    if hits:
        print("check_internal_refs: tracked files cite local-only material:")
        for hit in hits:
            print(f"  {hit}")
        print("State the rule or measurement itself instead of citing where it was recorded.")
        return 1
    print("check_internal_refs: ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
