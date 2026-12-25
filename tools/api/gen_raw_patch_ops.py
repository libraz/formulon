#!/usr/bin/env python3
"""Generate the raw patch-op table from the C header, ``tools/api/names.yaml`` and the raw registrations.

Every raw method whose C function takes a ``const fm_*_patch_t*`` yields one row of
``tools/api/raw_patch_ops.json``:

    {"raw": ..., "call": ..., "param": ..., "position": ..., "before": [...]}

A missing patch at ``position`` reads ``<call> <param> is required``; ``before`` is the kind of placeholder each
earlier position needs. The raw binding tests read the table. The mapping and its problems are
``patch_ops`` of ``tools/dev/binding_drift/positional_kinds.py``; a mapping with problems writes nothing.

Modes:
  (default)  print the table
  --write    write tools/api/raw_patch_ops.json
  --check    exit 1 when the file differs from the table, or is missing
"""

from __future__ import annotations

import argparse
import importlib
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "tools" / "dev"))

from binding_drift.api_conventions import parse_header  # noqa: E402
from binding_drift.positional_kinds import PATCH_OPS_TABLE, _codegen, patch_ops  # noqa: E402
from binding_drift.surface_files import CAPI_HEADER, _read  # noqa: E402

OUTPUT = PATCH_OPS_TABLE
DESCRIPTION = (
    "Every raw method that takes a `_patch_t`, from tools/dev/binding_drift/positional_kinds.py "
    "(`python3 tools/api/gen_raw_patch_ops.py --write` rewrites it). A missing patch at `position` reads "
    "`<call> <param> is required`; `before` is the kind of placeholder each earlier position needs."
)


def rows() -> List[Dict[str, Any]]:
    """The op rows of the tree; exits with the problems printed when the mapping has any."""
    gen = _codegen()
    ledger = importlib.import_module("facade_scope").load()
    found, problems = patch_ops(
        parse_header(_read(CAPI_HEADER))[0],
        ledger,
        gen.raw_layout_entries(ledger),
        importlib.import_module("gen_wasm_positional_guards")._param_names(),
    )
    if problems:
        raise SystemExit("\n".join(problems))
    return found


def render(ops: Sequence[Dict[str, Any]]) -> str:
    lines = ",\n".join("    " + json.dumps(row) for row in ops)
    return f'{{\n  "description": {json.dumps(DESCRIPTION)},\n  "ops": [\n{lines}\n  ]\n}}\n'


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--output", type=Path, default=OUTPUT)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--write", action="store_true", help="write the raw patch-op table")
    mode.add_argument("--check", action="store_true", help="fail when the raw patch-op table is stale")
    args = parser.parse_args(argv)
    text = render(rows())
    if args.write:
        args.output.write_text(text, encoding="utf-8")
        return 0
    if args.check:
        current = args.output.read_text(encoding="utf-8") if args.output.is_file() else None
        if current != text:
            print(f"gen_raw_patch_ops: {args.output.name} differs from the mapping; run with --write")
            return 1
        print(f"gen_raw_patch_ops: {args.output.name} matches the mapping")
        return 0
    sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
