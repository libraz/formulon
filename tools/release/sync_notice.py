#!/usr/bin/env python3
"""Generate the per-package NOTICE files from the root NOTICE.

Root NOTICE carries `<!-- notice:begin ID -->` / `<!-- notice:end ID -->`
marker lines. Each package drops the sections that do not apply to it and the
marker lines themselves. `--check` exits 1 when a generated file has drifted.
"""

import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
MARKER = re.compile(r"^<!-- notice:(begin|end) ([\w-]+) -->$")

# Package NOTICE -> section ids omitted from it.
TARGETS = {
    "packages/npm/NOTICE": {"ironcalc", "node-addon-api"},
    "packages/python/NOTICE": {"ironcalc", "node-addon-api"},
    "packages/npm-native/NOTICE": {"ironcalc", "emscripten"},
}


def render(text: str, omit: set[str]) -> str:
    out = []
    skipping = None
    for line in text.splitlines(keepends=True):
        m = MARKER.match(line.strip())
        if m:
            kind, sid = m.groups()
            if kind == "begin" and sid in omit:
                skipping = sid
            elif kind == "end" and sid == skipping:
                skipping = None
            continue
        if skipping is None:
            out.append(line)
    return re.sub(r"\n{3,}", "\n\n", "".join(out))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--check", action="store_true", help="exit 1 if a package NOTICE is stale")
    args = ap.parse_args()
    source = (ROOT / "NOTICE").read_text(encoding="utf-8")
    stale = []
    for rel, omit in TARGETS.items():
        path = ROOT / rel
        want = render(source, omit)
        have = path.read_text(encoding="utf-8") if path.exists() else None
        if have == want:
            continue
        if args.check:
            stale.append(rel)
        else:
            path.write_text(want, encoding="utf-8")
            print(f"wrote {rel}")
    if stale:
        print("stale (run `make notice`): " + ", ".join(stale), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
