#!/usr/bin/env python3
"""Assemble the TypeScript declarations of both npm packages from their fragments.

Inputs:

* ``src/wasm/dts/NNN-<area>.d.ts``: the hand-written declarations, one area per
  fragment. The numeric prefix is the concatenation order, in steps of ten so
  an area can be inserted without renaming the rest; fragments are
  joined with one blank line, so a fragment's own leading and trailing blank
  lines do not reach the output.
* ``packages/npm-native/dts-delta.d.ts``: the members only the native package
  declares (see ``gen_native_dts.py``).

Outputs, neither tracked in git:

* ``src/wasm/formulon.d.ts``: the declarations of ``@libraz/formulon``.
* ``packages/npm-native/index.d.ts``: those of ``@libraz/formulon-native``.

Modes:
  (default)  rewrite an output that differs from what would be generated
  --check    exit 1 when an output is missing or differs
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence

sys.path.insert(0, str(Path(__file__).resolve().parent))

import gen_native_dts  # noqa: E402

REPO_ROOT = Path(__file__).resolve().parents[2]
FRAGMENT_DIR = "src/wasm/dts"
FRAGMENT_GLOB = "[0-9][0-9][0-9]-*.d.ts"
DELTA_DTS = "packages/npm-native/dts-delta.d.ts"
WASM_DTS = "src/wasm/formulon.d.ts"
NODE_DTS = "packages/npm-native/index.d.ts"


def join_fragments(texts: Sequence[str]) -> str:
    """The WASM declaration file made of fragment ``texts``, in order."""
    return "\n\n".join(text.strip("\n") for text in texts) + "\n"


def render(read: Callable[[str], str], fragments: Sequence[str]) -> Dict[str, str]:
    """``{output: text}`` from the fragment paths ``fragments``, each read through ``read``."""
    if not fragments:
        raise gen_native_dts.GenError(f"no {FRAGMENT_GLOB} fragment under {FRAGMENT_DIR}")
    wasm = join_fragments([read(rel) for rel in fragments])
    return {WASM_DTS: wasm, NODE_DTS: gen_native_dts.generate(wasm, read(DELTA_DTS))}


def tree_fragments(root: Path = REPO_ROOT) -> List[str]:
    """Fragment paths of the working tree, in concatenation order."""
    return sorted(p.relative_to(root).as_posix() for p in (root / FRAGMENT_DIR).glob(FRAGMENT_GLOB))


def render_tree(root: Path = REPO_ROOT) -> Dict[str, str]:
    """Both outputs as the working tree's fragments assemble them."""
    return render(lambda rel: (root / rel).read_text(encoding="utf-8"), tree_fragments(root))


def render_revision(root: Path, rev: str) -> Optional[Dict[str, str]]:
    """Both outputs as commit ``rev``'s fragments assemble them, or None when it has none."""
    listing = subprocess.run(
        ["git", "-C", str(root), "ls-tree", "--full-tree", "--name-only", f"{rev}:{FRAGMENT_DIR}"],
        capture_output=True,
        text=True,
    )
    if listing.returncode != 0:
        return None
    names = sorted(n for n in listing.stdout.splitlines() if Path(n).match(FRAGMENT_GLOB))

    def read(rel: str) -> str:
        return subprocess.run(
            ["git", "-C", str(root), "show", f"{rev}:{rel}"], check=True, capture_output=True
        ).stdout.decode("utf-8")

    return render(read, [f"{FRAGMENT_DIR}/{n}" for n in names])


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--check", action="store_true", help="exit 1 when an output is missing or out of date")
    args = parser.parse_args(argv)
    try:
        outputs = render_tree()
    except (OSError, gen_native_dts.GenError) as exc:
        print(f"assemble_dts: {exc}", file=sys.stderr)
        return 1
    stale = []
    for rel, text in outputs.items():
        path = REPO_ROOT / rel
        if not path.is_file() or path.read_text(encoding="utf-8") != text:
            stale.append(rel)
    if args.check:
        for rel in stale:
            print(f"assemble_dts: {rel} is missing or out of date; run tools/codegen/assemble_dts.py", file=sys.stderr)
        return 1 if stale else 0
    for rel in stale:
        # Replace in one step: a test running in parallel never reads a half-written file.
        path = REPO_ROOT / rel
        tmp = path.with_name(f".{path.name}.{os.getpid()}.tmp")
        tmp.write_text(outputs[rel], encoding="utf-8")
        os.replace(tmp, path)
        print(f"assemble_dts: wrote {rel}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
