#!/usr/bin/env python3
"""Check that the upgrade guide names every C ABI break a published consumer can meet.

Every name in ``tools/dev/c_abi_breaks.txt`` that the last published release
shipped (``tools/api/released/<version>.txt``, the newest version) is owed to
the guide of the version being built, ``docs/releases/upgrading-<major>.<minor>.md``,
where the version is the one in the top-level ``CMakeLists.txt``. A ledger name
absent from that release's list is one no published consumer compiled against,
so the guide owes it nothing.

Between releases the build version is still the published one, whose guide is
already out and is not the place for later breaks: the owed names are printed
and the check passes. The ledger itself is the binding record then, kept
complete against the released header by ``check_binding_drift.py abi-baseline``.
Once the version is raised, the new guide must exist and name every owed name
as a whole word; otherwise one line per problem is printed and the exit is 1.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Iterable, List, Optional, Set, Tuple

REPO_ROOT = Path(__file__).resolve().parents[2]
BREAKS = REPO_ROOT / "tools" / "dev" / "c_abi_breaks.txt"
RELEASED_DIR = REPO_ROOT / "tools" / "api" / "released"
RELEASES_DIR = REPO_ROOT / "docs" / "releases"
CMAKE_LISTS = REPO_ROOT / "CMakeLists.txt"


def ledger_names(text: str) -> List[str]:
    """Field 2 of each `<kind> <name> :: <reason>` line, in file order."""
    names = []
    for line in text.splitlines():
        fields = line.split()
        if len(fields) >= 2 and not line.startswith("#"):
            names.append(fields[1])
    return names


def project_version(cmake_text: str) -> Tuple[int, int, int]:
    """The version `project(... VERSION x.y.z ...)` declares."""
    match = re.search(r"project\(\s*\w+\s+VERSION\s+(\d+)\.(\d+)\.(\d+)", cmake_text)
    if match is None:
        raise ValueError("CMakeLists.txt declares no project version")
    return (int(match.group(1)), int(match.group(2)), int(match.group(3)))


def project_guide(cmake_text: str) -> Path:
    """The upgrade guide of the version `project(... VERSION x.y.z ...)` declares."""
    major, minor, _ = project_version(cmake_text)
    return RELEASES_DIR / f"upgrading-{major}.{minor}.md"


def snapshot_version(path: Path) -> Tuple[int, int, int]:
    major, minor, patch = (int(part) for part in path.stem.split("."))
    return (major, minor, patch)


def latest_released() -> Path:
    """The snapshot of the newest published release."""
    snapshots = sorted(RELEASED_DIR.glob("*.txt"), key=lambda p: tuple(int(part) for part in p.stem.split(".")))
    if not snapshots:
        raise ValueError(f"no release snapshot under {RELEASED_DIR}")
    return snapshots[-1]


def snapshot_names(text: str) -> Set[str]:
    return {line for line in text.splitlines() if line and not line.startswith("#")}


def missing_names(ledger: Iterable[str], released: Set[str], guide: str) -> List[str]:
    """Ledger names the release shipped and the guide never mentions as a whole word."""
    words = set(re.findall(r"[A-Za-z_][A-Za-z0-9_]*", guide))
    return [name for name in ledger if name in released and name not in words]


def evaluate(
    building: Tuple[int, int, int],
    released: Tuple[int, int, int],
    owed: List[str],
    guide_name: str,
    guide: Optional[str],
) -> Tuple[int, List[str]]:
    """Exit code and report lines; `owed` is the published ledger names, `guide` None when the file is absent."""
    if building == released:
        return 0, [f"owed to the next upgrade guide: {name}" for name in owed]
    if not owed:
        return 0, []
    if guide is None:
        return 1, [f"{guide_name}: missing; it owes {name}" for name in owed]
    missing = missing_names(owed, set(owed), guide)
    return (1 if missing else 0), [f"{guide_name}: no mention of {name}" for name in missing]


def main(argv: Optional[List[str]] = None) -> int:
    del argv
    cmake_text = CMAKE_LISTS.read_text(encoding="utf-8")
    snapshot = latest_released()
    released_names = snapshot_names(snapshot.read_text(encoding="utf-8"))
    owed = [name for name in ledger_names(BREAKS.read_text(encoding="utf-8")) if name in released_names]
    guide_path = project_guide(cmake_text)
    guide = guide_path.read_text(encoding="utf-8") if guide_path.is_file() else None
    code, lines = evaluate(
        project_version(cmake_text), snapshot_version(snapshot), owed, str(guide_path.relative_to(REPO_ROOT)), guide
    )
    for line in lines:
        print(line)
    return code


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
