"""Repo locations of the hand-synced surface files, and the shared reader and skip ledger."""

from __future__ import annotations

import ast
import re
import sys
from functools import lru_cache
from pathlib import Path
from typing import List, Optional, Set, Tuple

REPO_ROOT = Path(__file__).resolve().parents[3]

CAPI_HEADER = REPO_ROOT / "src" / "c_api" / "formulon_c.h"
CAPI_EXPORTS = REPO_ROOT / "tools" / "wasm" / "capi_exports.txt"
PYTHON_PKG_DIR = REPO_ROOT / "packages" / "python" / "formulon"

PYTHON_C_BINDING = PYTHON_PKG_DIR / "_c.py"

WASM_BINDINGS_CPP = REPO_ROOT / "src" / "wasm" / "parts" / "bindings_register.cpp"
WASM_DTS = REPO_ROOT / "src" / "wasm" / "formulon.d.ts"

NODE_WORKBOOK_CLASS_CC = REPO_ROOT / "src" / "node_addon" / "parts" / "workbook_class.cc"
NODE_ADDON_CC = REPO_ROOT / "src" / "node_addon" / "addon.cc"
NODE_DTS = REPO_ROOT / "packages" / "npm-native" / "index.d.ts"
NODE_README = REPO_ROOT / "packages" / "npm-native" / "README.md"
NODE_INDEX_MJS = REPO_ROOT / "packages" / "npm-native" / "index.mjs"
NODE_DIST_DIR = REPO_ROOT / "packages" / "npm-native" / "dist"
NODE_STAGE_MJS = REPO_ROOT / "packages" / "npm-native" / "scripts" / "stage.mjs"

C_ABI_BASELINE = Path(__file__).resolve().parents[1] / "c_abi_baseline.txt"
C_ABI_BREAKS = Path(__file__).resolve().parents[1] / "c_abi_breaks.txt"
# The npm package's constants and helpers live in common.mjs; each published
# entry point (single-threaded and pthread) re-exports it wholesale.
NPM_COMMON_MJS = REPO_ROOT / "packages" / "npm" / "common.mjs"
NPM_ENTRY_MJS = (
    REPO_ROOT / "packages" / "npm" / "index.mjs",
    REPO_ROOT / "packages" / "npm" / "threads.mjs",
)

ERROR_H = REPO_ROOT / "src" / "utils" / "error.h"
VALUE_H = REPO_ROOT / "src" / "value.h"
PYTHON_STRUCTS = PYTHON_PKG_DIR / "_structs.py"

# A sub-check appends here when an input it needs is legitimately absent, as
# opposed to wrong. `main` prints these alongside the verdict so "not checked"
# is visible in the output and can never be read as "checked and clean" -- a
# guard that quietly passes when its input is missing is not a guard.
_SKIPPED: List[str] = []

# A sub-check appends here what it absorbed by a rule a reader should still see,
# printed beside the verdict and never counted as drift.
_NOTES: List[str] = []

# C-style block and line comments.
COMMENT_RE = re.compile(r"/\*.*?\*/|//[^\n]*", re.S)


def _read(path: Path) -> str:
    if not path.is_file():
        print(f"check_binding_drift: missing file: {path}", file=sys.stderr)
        sys.exit(2)
    return path.read_text(encoding="utf-8")


def _read_bytes(path: Path) -> bytes:
    """`_read` for a comparison that must not normalise line endings."""
    if not path.is_file():
        print(f"check_binding_drift: missing file: {path}", file=sys.stderr)
        sys.exit(2)
    return path.read_bytes()


def _format_diff(label_a: str, only_a: Set[str], label_b: str, only_b: Set[str]) -> List[str]:
    problems = []
    if only_a:
        problems.append(f"  in {label_a} but not {label_b}: {sorted(only_a)}")
    if only_b:
        problems.append(f"  in {label_b} but not {label_a}: {sorted(only_b)}")
    return problems


@lru_cache(maxsize=None)
def _parse_module(text: str, filename: str) -> ast.Module:
    return ast.parse(text, filename=filename)


def _package_class(
    package: Path, repo_root: Path, class_name: str
) -> Tuple[Optional[Tuple[str, ast.ClassDef]], Optional[str]]:
    """The one top-level ``class_name`` in the package as (module source, node), or why there is not exactly one.

    A record or helper may live in any module, but a copy left behind by a move must not be the one checked.
    """
    found = []
    for path in sorted(package.glob("*.py")):
        text = _read(path)
        for node in _parse_module(text, str(path)).body:
            if isinstance(node, ast.ClassDef) and node.name == class_name:
                found.append((path, text, node))
    if not found:
        return None, f"not found in {package.relative_to(repo_root)}"
    if len(found) > 1:
        modules = ", ".join(str(path.relative_to(repo_root)) for path, _, _ in found)
        return None, f"defined in more than one module: {modules}"
    _, text, node = found[0]
    return (text, node), None


# ---------------------------------------------------------------------------
# Check 6: public style-record field sets <-> their C ABI struct.
#
# `Font` and friends are declared independently in three public
# surfaces and each one claims to mirror the C struct. Method-level drift
# checking cannot see a field that one surface forgot, which is how a font's
# `vertAlign` reached the WASM `.d.ts` alone: reading a superscript font and
# writing it back through the other bindings silently demoted it.
# ---------------------------------------------------------------------------

# The `Sheet` class of the Python binding; absent until the sheet-scope methods move out of _workbook.py.
PYTHON_SHEET = PYTHON_PKG_DIR / "_sheet.py"
