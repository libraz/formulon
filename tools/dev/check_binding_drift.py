#!/usr/bin/env python3
"""Binding drift guard.

Several files that describe the C-ABI / embind / N-API surface are
hand-synchronized rather than generated, and have gone out of sync more
than once: a newly added `fm_*` entry point lands in one binding but is
forgotten in another, or a `.d.ts` stops matching what is actually
registered. This script cross-checks those pairs and exits non-zero on
any mismatch, so the drift fails fast in CTest instead of shipping as a
binding-specific runtime regression.

Checks:
  python-exports  Every `LIB.fm_*` symbol called from
                  packages/python/formulon/*.py is present in
                  tools/wasm/capi_exports.txt (the staged WASM export
                  list the Python binding loads), and every symbol in
                  that list is declared in src/c_api/formulon_c.h. The
                  literal `_STATUS_RETURNING_EXPORT_NAMES` tuple in `_c.py`
                  must also equal exactly the intersection of the manifest
                  and header declarations returning `fm_status_t`.
  python-call-signatures
                  Every `LIB.fm_*(...)` call in packages/python/formulon
                  passes as many arguments as src/c_api/formulon_c.h declares
                  parameters, and every scratch block passed to a pointer
                  parameter is at least (for a struct, exactly) the wasm32
                  size of that parameter's pointee. Argument types at
                  non-pointer positions are not covered; see the function's
                  docstring for the exact boundary.
  python-inline-structs
                  The C structs the Python binding decodes with a bare
                  `struct.unpack` instead of a `_structs.Struct` entry --
                  `fm_value_t`, `fm_cell_rect_t` -- have their size
                  literals and their decoders' offsets and field widths
                  measured against the header.
  dts-wasm        src/wasm/formulon.d.ts (Workbook and Sheet /
                  WorkbookCtor / Formulon method surface, and the Workbook
                  accessors) matches what is registered in
                  src/wasm/parts/bindings_register.cpp. A Sheet method
                  matches the registration that takes the sheet first. The
                  pure-JS facade members and `Formulon` helpers may lack a
                  registration, and a registration the ledger keeps raw-only
                  (the count and element getter of a `list` / `handles` /
                  `property` collection, a `drop:` name) may lack a
                  declaration.
  dts-node        packages/npm-native/index.d.ts (Workbook and Sheet /
                  WorkbookCtor / Formulon surface, and the Workbook
                  accessors, with the same allowances as dts-wasm) matches
                  what is registered in
                  src/node_addon/parts/workbook_class.cc and
                  src/node_addon/addon.cc, apart from the addon's
                  internal `__setErrorClass`. It also enforces the exact
                  intentional WASM-only / Node-only method allowlists.
  dts-shared-shapes
                  The two published declaration files agree on the *shape*
                  of everything they both declare, not merely on the names:
                  a method present in both `Workbook` (or `WorkbookCtor`)
                  interfaces declares the same return type, and a record
                  type present in both declares the same field set, with
                  optionality counted as part of the field. A type declared
                  on one surface only needs an entry in
                  `_DTS_SURFACE_ONLY_TYPES`; a deliberately divergent return
                  type needs one in `_DTS_RETURN_TYPE_EXEMPT_METHODS`. The
                  `Sheet` interface is compared like `Workbook` once both
                  files declare it.
  pure-js-helpers Helpers with no native entry point behind them
                  (`NODE_PURE_JS_FREE_FUNCTIONS`) are implemented in
                  packages/npm/common.mjs, imported by
                  packages/npm-native/index.mjs and declared as `Formulon`
                  members in both declaration files. Once common.mjs defines
                  `makeFacade`, `buildFormulon` builds the classes with it,
                  `RUNTIME_MEMBERS` no longer copies the raw `Workbook`,
                  `installWorkbookExtensions` is gone and the native entry
                  point hands its runtime to `buildFormulon`; before that,
                  the `Workbook` methods `installWorkbookExtensions` adds are
                  present in that function and the native entry point imports
                  it.
  readme-counts   The instance-method count quoted in
                  packages/npm-native/README.md matches the actual count
                  registered in workbook_class.cc and its shared/WASM-only
                  projection is current.
  readme-facts    Every hand-written fact the five READMEs state -- function
                  counts, size ceilings, profile count / ids / default,
                  Node and Python minimums, CLI platforms -- matches its
                  source (status.py, wasm_size_report.sh, excel_profile.h,
                  package manifests, release.yml). A reworded sentence the
                  pattern no longer finds fails too, so a fact cannot drop
                  out of the check silently.
  readme-identifiers
                  Every `fm_*` name, `import` name and bound `Workbook` /
                  `Sheet` / module member in a README code block, every
                  `{@link}` in the two `.d.ts` files and every `:meth:` /
                  `:func:` / `:class:` role in the Python docstrings exists on its
                  surface; so does every backticked `ident()`, `Type.member`
                  and camelCase token in a `.d.ts` comment and every
                  ``ident()`` in a docstring; neither carries an `fm_` or
                  `kOk`-style C token. No relative link in CONTRIBUTING.md, the
                  READMEs or `packages/*/README.md` leads to a git-ignored
                  path.
  dts-enums       Every ordinal table in src/wasm/formulon.d.ts whose
                  ledger enum names a header `typedef enum` (embind passes
                  these through as plain numbers rather than registering a
                  real `enum_<T>`, so the `.d.ts` copy is the only place the
                  ordinal values live on the JS side) carries each C member
                  by name with its value, and nothing else. A member matches
                  by its name without the shared C prefix, ignoring case and
                  underscores, or by the binding name its ledger constant
                  states; a `-1` "absent" member is left out of the table.
                  Each table's same-named `export type` ordinal union lists
                  exactly the table's values. The frozen ordinal
                  tables the two published ESM entry points export
                  (packages/npm/common.mjs via index.mjs / threads.mjs, and
                  packages/npm-native/index.mjs) must then carry the same
                  names and the same values as each other, as that
                  canonical `.d.ts`, and as the declaration file their own
                  package ships -- swapping one JS package for the other
                  is only safe if a named constant means the same thing in
                  both. A string table declared `Readonly<Record<Enum,
                  string>>` is keyed by every member of `Enum` in order and
                  carries its source's texts (`ErrorCode`: `kErrorTable`).
  py-enums        Every Python `IntEnum` / `IntFlag` of a ledger enum
                  carries the same members with the same values as its C
                  enum, under the dts-enums matching and exclusions.
  facade-patch-keys
                  Every key the hand-written `PATCH_FIELDS` table of
                  packages/npm/common.mjs, or its generated `PATCH_NULLABLE`
                  table, names for a method is a key of that method's
                  `PATCH_KEYS` entry; a stale name is never type-checked, so
                  `null` would reach the raw layer on it.
  patch-nullability
                  For each patch record of tools/api/names.yaml with a
                  `clearable:` list, the keys the WASM `.d.ts` patch type
                  admits `null` on, and the Python `update_*` keywords whose
                  annotation admits `None`, are exactly that list; a
                  drawing-family update adds the `clearable:` of `DrawingPatch`.
  facade-null-gates
                  Each hand-written null gate of packages/npm/common.mjs and
                  of the drawing updates in packages/python/formulon/_drawing.py
                  reads the ledger's `clearable:` keys: `refuseNullKeys` and the
                  `nullable` bindings take `PATCH_NULLABLE`; `withoutNulls`
                  takes `LEGEND_FIELDS` (the legend record's keys) or
                  `setSheetProtection`'s `fields`; `DRAWING_PATCH_KEYS` and
                  `rawDrawingPatch` match `DrawingPatch`; its literal field and
                  `strings(...)` sets equal `SheetProtectionPatch`; the Python
                  `_CLEARABLE_*` tuples equal their record's `clearable:`.
  engine-messages
                  Every engine error literal under src/ that a call can report
                  leads with a C parameter or struct field formulon_c.h declares
                  (`<field> <constraint>`), or is a capitalised sentence; no
                  `<op>:` prefix and no lowercase prose lead. File-content
                  diagnostics (kIo*, kSecurity*, out of memory) are exempt.
  sheet-kind-guard
                  Each `scope: sheet` C function of tools/api/names.yaml states
                  its `sheet_kinds` in its body: `all` calls no sheet-kind
                  guard; `worksheet`, `worksheet_or_chartsheet` and
                  `chartsheet` call `check_sheet` (or `check_sheet_use`) with
                  the matching `SheetUse` enumerator.
  refusal-paths   A C refusal field written as a literal is rooted at a
                  parameter of the entry point, or at a patch member inside a
                  patch validator; other functions build it from a `path`
                  parameter, bar a shrink-only exception list, and every member
                  segment is a name formulon_c.h declares.
  wb-first        Every C entry point under src/c_api that takes `wb` refuses
                  a NULL `wb` first among its NULL-pointer refusals, and as
                  "wb must not be NULL"; helpers are followed by reading their
                  bodies, and no pointer given to `check_wb_pointers` or `check_wb_args` reaches
                  through a pointer.
  positional-kinds
                  A positional argument whose d.ts type is an array carries the
                  `array` mask of its N-API registration, one whose type is a
                  byte input (`BytesInput`) the `bytes` mask, not `object`, and
                  each mask sits on a parameter whose type holds that kind. A
                  registration whose raw layout does not follow its d.ts
                  signature is judged by the `RAW_LAYOUT_KINDS` table of
                  binding_drift/positional_kinds.py instead. A raw op that
                  takes a `_patch_t` (every C function with a
                  `const fm_*_patch_t*` parameter, mapped to its raw method
                  through the ledger) carries the `object` mask at the patch
                  position, and tools/api/raw_patch_ops.json lists exactly
                  those ops for the raw binding tests.
  patch-reads
                  A patch reader (`ClassifyPatchKey`, `Probe`, `Read*Op`,
                  `Patch*`, `js_patch_*`, a `WR*` field-table row) resolves to
                  a C record named `_patch_t`, by its `_op` argument, `&var.x`
                  destination or `var.x_op =` target. A function that reads a
                  JS object and sets `_op` members uses a reader, and never
                  tests null or undefined by hand beside it. No header struct
                  outside `_patch_t` has `fm_patch_op_t` members, except the
                  one listed row, reported once it stops matching.
  required-fields
                  A required field of a record an op takes whole refuses
                  null in every binding: each field of the C struct is
                  placed on a d.ts key by a derivation rule or a names.yaml
                  field row; the d.ts and Python agree on requiredness;
                  tools/api/required_field_cases.json is current and its
                  pending rows name real cases; a required key is read
                  through a required reader and a Python op reaches
                  `_require_record` once none of its cases is pending;
                  input interfaces carry no `readonly`.
  field-paths     A WASM reader that takes its parent path names every
                  field it reads under that path, never as a bare key, so
                  an error label carries the full path the caller wrote.
  reader-lifetime
                  A native-addon `CheckedSpecReader` declared in a nested
                  block does not fill a record declared outside it that an
                  `fm_*` call takes after the block closes: the reader owns
                  the strings and transform lists the record points at.
  tristate-reads
                  Every read of an `fm_tristate_t` field in the WASM / Node
                  glue and the Python package decodes it explicitly (compared
                  with a TRISTATE constant or handed to a tristate helper);
                  FM_TRISTATE_FALSE is 1, so a truthiness test reads it as true.
  style-record-fields
                  Every public type that projects a style record
                  (`Color` / `Font` / `Fill` /
                  `BorderSide`) carries the same field set as its C ABI
                  struct, across the WASM `.d.ts`, the Node `.d.ts` and
                  the Python dataclasses. Deliberate omissions live in
                  `_STYLE_RECORD_EXEMPT_TYPES`.
  abi-baseline    Every entry point in the released C ABI surface
                  (tools/dev/c_abi_baseline.txt) is still declared in
                  src/c_api/formulon_c.h with the same signature, unless
                  the divergence is recorded in tools/dev/c_abi_breaks.txt.
                  Five of the eight base/`_ex` families are reached only
                  through their `_ex` variant, so deleting or renaming the
                  base leaves all four surfaces green and the break ships
                  silently -- this is the only artifact that notices. A
                  stale ledger entry fails too, so the ledger cannot
                  outlive the break it excuses.
  staged-dist     packages/npm-native/dist/{index.d.ts,index.mjs} are
                  the expected staged copies of the package-root sources:
                  `index.d.ts` and `common.mjs` are byte-identical, while
                  `index.mjs` has exactly its source-relative common import
                  rewritten to the staged sibling. This prevents a published
                  declaration, constant table or shim from going stale.
                  Reports "SKIPPED" when the package has not been staged,
                  because `dist/` is gitignored and absent in a fresh clone.
                  Not part of `all`: a dist/ staged once goes stale as the
                  sources move, so it runs right after staging instead
                  (`make node-package`, the npm bundling job).
  header-error-codes
                  Every numeric status code a doc comment in
                  src/c_api/formulon_c.h prints beside an enumerator name
                  equals that enumerator's value in src/utils/error.h.
                  `fm_status_t` is a bare `int32_t`, so those numbers are
                  the whole contract a binding author reading only the
                  header can compare against.
  api-conventions The public API naming and shape conventions (rule-ids
                  listed by `--list-rules`), against the per-surface
                  baseline in tools/dev/api_convention_baseline/. A
                  violation missing from the baseline fails, and so does a
                  baseline line that is no longer violated. A rule with a
                  `pending/<rule-id>.txt` file is gated by that file
                  instead: a violation it lists passes, a listed line no
                  longer violated does not fail. `--counts` prints per-rule
                  tallies, `--show-violations` every current violation
                  with its state and the file to change, `--write-baseline`
                  rewrites the baseline from the current violations,
                  `--write-pending [RULE ...]` rewrites the pending files
                  (removing one left empty), `--baseline-dir` points at
                  another baseline directory. Reading the name ledger
                  tools/api/names.yaml, when present, needs PyYAML.
  parse-error-codes
                  The C `fm_parse_error_code_t` values and the binding
                  tables of `ParseErrorCode` agree with the C++ enum and
                  its status mapping in src/parser/parse_status.h. Reports
                  "SKIPPED" until tools/dev/binding_drift/parse_error_codes.py
                  exists.
  error-codes     The C `fm_error_code_t` carries every `formulon::ErrorCode`
                  member of src/value.h as `FM_ERROR_CODE_<NAME>` with its
                  value, and nothing else.
  test-imports    Every relative named import in packages/npm/test,
                  packages/npm-native/test and tests/wasm names an export
                  of its target module, so a test shared verbatim between
                  the packages cannot die at import in one of them.
  all             Run every check above (default).

Stdlib only; no build artifacts or network access required.
"""

from __future__ import annotations

import argparse
import importlib
import importlib.util
import sys
from pathlib import Path
from typing import List

from binding_drift import api_conventions
from binding_drift.abi_checks import check_abi_baseline, check_header_error_codes
from binding_drift.c_header import c_abi_declarations  # noqa: F401  (re-exported for gen_c_abi_baseline.py)
from binding_drift.declaration_checks import (
    check_dts_enums,
    check_dts_node,
    check_dts_wasm,
    check_facade_patch_keys,
    check_pure_js_helpers,
    check_py_enums,
    check_readme_counts,
    check_staged_dist,
)
from binding_drift.engine_messages import check_engine_messages
from binding_drift.facade_null_gates import check_facade_null_gates
from binding_drift.field_paths import check_field_paths
from binding_drift.patch_nullability import check_patch_nullability
from binding_drift.patch_reads import check_patch_reads
from binding_drift.positional_kinds import check_positional
from binding_drift.python_checks import (
    check_python_call_signatures,
    check_python_exports,
    check_python_inline_structs,
    check_python_struct_layouts,
)
from binding_drift.reader_lifetime import check_reader_lifetime
from binding_drift.readme_checks import check_readme_facts
from binding_drift.readme_identifiers import check_readme_identifiers
from binding_drift.refusal_paths import check_refusal_paths
from binding_drift.required_fields import check_required_fields
from binding_drift.shape_checks import check_dts_shared_shapes, check_style_record_fields
from binding_drift.sheet_kind_guard import check_sheet_kind_guard
from binding_drift.surface_files import _NOTES, _SKIPPED
from binding_drift.test_imports import check_test_imports
from binding_drift.tristate_reads import check_tristate_reads
from binding_drift.wb_first import check_wb_first


def check_parse_error_codes() -> List[str]:
    """Runs `binding_drift.parse_error_codes.check_parse_error_codes` when that module exists."""
    if importlib.util.find_spec("binding_drift.parse_error_codes") is None:
        _SKIPPED.append("parse-error-codes: binding_drift/parse_error_codes.py is absent; nothing was checked")
        return []
    return importlib.import_module("binding_drift.parse_error_codes").check_parse_error_codes()


def check_error_codes() -> List[str]:
    """Runs `binding_drift.parse_error_codes.check_error_codes` when that module exists."""
    if importlib.util.find_spec("binding_drift.parse_error_codes") is None:
        _SKIPPED.append("error-codes: binding_drift/parse_error_codes.py is absent; nothing was checked")
        return []
    return importlib.import_module("binding_drift.parse_error_codes").check_error_codes()


CHECKS = {
    "python-exports": check_python_exports,
    "python-struct-layouts": check_python_struct_layouts,
    "python-call-signatures": check_python_call_signatures,
    "python-inline-structs": check_python_inline_structs,
    "dts-wasm": check_dts_wasm,
    "dts-node": check_dts_node,
    "dts-shared-shapes": check_dts_shared_shapes,
    "pure-js-helpers": check_pure_js_helpers,
    "readme-counts": check_readme_counts,
    "readme-facts": check_readme_facts,
    "readme-identifiers": check_readme_identifiers,
    "dts-enums": check_dts_enums,
    "py-enums": check_py_enums,
    "facade-patch-keys": check_facade_patch_keys,
    "patch-nullability": check_patch_nullability,
    "facade-null-gates": check_facade_null_gates,
    "engine-messages": check_engine_messages,
    "sheet-kind-guard": check_sheet_kind_guard,
    "refusal-paths": check_refusal_paths,
    "wb-first": check_wb_first,
    "positional-kinds": check_positional,
    "patch-reads": check_patch_reads,
    "required-fields": check_required_fields,
    "reader-lifetime": check_reader_lifetime,
    "field-paths": check_field_paths,
    "tristate-reads": check_tristate_reads,
    "style-record-fields": check_style_record_fields,
    "staged-dist": check_staged_dist,
    "abi-baseline": check_abi_baseline,
    "header-error-codes": check_header_error_codes,
    "api-conventions": api_conventions.check_api_conventions,
    "parse-error-codes": check_parse_error_codes,
    "error-codes": check_error_codes,
    "test-imports": check_test_imports,
}


# Checks of build outputs, run by the step that produces them rather than by `all`.
_NOT_IN_ALL = frozenset({"staged-dist"})


def main(argv: List[str]) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument(
        "check",
        nargs="?",
        default="all",
        choices=[*CHECKS.keys(), "all"],
        help="which drift check to run (default: all, which leaves out staged-dist)",
    )
    parser.add_argument("--baseline-dir", type=Path, help="api-conventions: baseline directory to compare against")
    actions = parser.add_mutually_exclusive_group()
    actions.add_argument("--write-baseline", action="store_true", help="api-conventions: rewrite the baseline")
    actions.add_argument("--counts", action="store_true", help="api-conventions: print per-rule tallies")
    actions.add_argument("--list-rules", action="store_true", help="api-conventions: print the rule-ids")
    actions.add_argument(
        "--show-violations",
        action="store_true",
        help="api-conventions: print every current violation with its state and site",
    )
    actions.add_argument(
        "--write-pending",
        nargs="*",
        metavar="RULE",
        help="api-conventions: rewrite the pending files of RULE (default: every existing one)",
    )
    args = parser.parse_args(argv)

    flags = ("write_baseline", "counts", "list_rules", "show_violations")
    action = next((a for a in flags if getattr(args, a)), None)
    if args.write_pending is not None:
        action = "write_pending"
    if (action or args.baseline_dir) and args.check != "api-conventions":
        parser.error(
            "--baseline-dir, --write-baseline, --write-pending, --counts, --show-violations and --list-rules "
            "apply to api-conventions only"
        )
    if action:
        return api_conventions.run_action(action.replace("_", "-"), args.baseline_dir, rule_ids=args.write_pending)

    names = [n for n in CHECKS if n not in _NOT_IN_ALL] if args.check == "all" else [args.check]
    _SKIPPED.clear()
    _NOTES.clear()
    problems: List[str] = []
    for name in names:
        if name == "api-conventions":
            problems.extend(api_conventions.check_api_conventions(args.baseline_dir))
        else:
            problems.extend(CHECKS[name]())

    # Printed either way: a skip is not a pass, and the reader has to be able
    # to tell which parts of the run actually looked at anything.
    for note in _SKIPPED:
        print(f"check_binding_drift ({args.check}): SKIPPED {note}")
    for note in _NOTES:
        print(f"check_binding_drift ({args.check}): NOTE {note}")

    if problems:
        print(f"check_binding_drift ({args.check}): DRIFT DETECTED")
        for problem in problems:
            print(problem)
        return 1

    print(f"check_binding_drift ({args.check}): no drift detected")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
