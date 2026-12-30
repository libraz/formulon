#!/usr/bin/env python3
"""Source-level seam guards.

Some invariants in this codebase are enforced by "there is exactly one place
that does this", and none is expressible in the type system. A second
implementation is not a compile error -- it is a silent loss of whatever the
single implementation was there to guarantee. This script fails when one
appears. It also guards the include layering of `src/`.

Checks:
  array-alloc      Every `ArrayValue` header is allocated by
                   `eval::allocate_array_value`.

                   An `ArrayValue` is a `(rows, cols)` header over a flat
                   `Value[]` of length `rows * cols`. On wasm32 `size_t` is
                   32 bits, so a bare product of two `uint32_t` axes wraps:
                   the buffer comes back short while the caller's fill loop
                   still walks the full logical extent, writing past the
                   arena block. The seam is the one place that does the
                   bounds-checked multiplication, the grid-extent check, the
                   cell ceiling and the arena-exhaustion check together.

                   The check targets the header rather than the `Value[]`
                   buffer: a header cannot exist without one of these calls,
                   whereas plain `Value[]` scratch buffers (argument vectors,
                   for instance) are unrelated to array shape and legitimately
                   allocate on their own.

  xml-passthrough  Raw-XML retention goes through `io::append_raw_xml` /
                   `io::raw_xml` / `io::capture_unknown_children`.

                   A part the reader consumes drops out of the unknown-part
                   passthrough sweep, so anything in it the model does not
                   represent is lost on the next save unless it is retained
                   verbatim. Every reader that consumes a part needs the same
                   retention format; before it was shared, seven of them had
                   grown their own copy, and each new copy is a chance to get
                   the format -- or the "which children are unmodelled"
                   question -- subtly different.

  target-mode      A relationship's `TargetMode` is read only by
                   `io::ooxml::is_external_relationship`, so every reader
                   agrees on which targets name no package part.

  layers           `src/` includes only downward through the layer graph.

                   Bottom to top: utils < value < parser < model < pivot
                   engine < eval < {cf engine, print}. `io/` sits beside
                   `eval/` and never includes it, `workbook.cpp` (with its
                   `workbook_ref_rewrite` helper) is the facade over all of
                   them, and the app surfaces (c_api, cli, wasm, node_addon)
                   sit on top. Each layer's allowed
                   includes are listed in `LAYER_ALLOWED`. A second rule bans
                   the `io::` namespace token (outside comments) below `io/`,
                   so a model or engine type never depends on a reader or
                   writer. Known exceptions are listed in `LAYER_BASELINE`
                   with their reason.

  limit-origin     Every `kMax*` ceiling carries an origin tag and is refused accordingly.

                   `// @limit: engine|excel|format|internal` sits on the line
                   above the definition or trails it (`# @limit:` in the
                   Python facade). An `engine` ceiling is refused with
                   SecurityResourceLimit and never clamps silently; an
                   `excel` or `format` ceiling is never SecurityResourceLimit.
                   Not checked: ceilings reached through a variable, codes
                   chosen in a callee, and whether a tag is semantically true.

  elementary-math  Elementary functions implemented in
                   `utils/elementary_math` are called through it.

                   Those implementations use integer and double arithmetic
                   only, so a result is the same bits on every host; a
                   direct `std::` call takes the host math library's last
                   bits instead. `ELEMENTARY_FUNCTIONS` lists the functions
                   implemented there; comments and string literals are not
                   scanned.

  number-parse     Text becomes a double only through `utils/double_parse`
                   (and `io::attr_f64` / `io::parse_xsd_double` over it).

                   `strtod` / `atof` / `std::stod` and pugixml's `as_double`
                   / `as_float` (strtod underneath) read hex, `INF`, `NaN`
                   and a numeric prefix of junk, and consult the process
                   locale; the shared lexer accepts only the decimal grammar
                   Excel writes, so one spelling cannot mean two numbers in
                   two places. `__wrap_strtod` is the WASM link's redirect.

  integer-parse    Text becomes an integer only through the named lexers in
                   `io/xml_utils.h` (SpreadsheetML unsigned / xsd:int,
                   DrawingML, chart part), each measured on Excel's reader.

                   pugixml's `as_int` / `as_uint` / `as_llong` / `as_ullong`
                   and `strtol` / `atoi` / `std::stoi` skip whitespace, take
                   hex or a numeric prefix of junk and saturate, which no
                   Excel part does. A listed site carries its reason in
                   `INTEGER_PARSE_ALLOWED`.

  sort-owner       Sorting goes through `utils/index_sort.h`.

                   libc++ materialises a full introsort (partition, the
                   sort3/4/5 networks, the insertion-sort tail) per
                   comparator and element type, several KB of WASM each;
                   `utils/index_sort.cpp` holds the shared bodies: the
                   type-erased index sort and one plain `uint64_t` sort for
                   callers that pack their order into an integer key.
                   `std::sort` / `std::stable_sort` /
                   `std::nth_element` / `std::partial_sort` elsewhere fail;
                   a site that must keep its own carries its reason in
                   `SORT_ALLOWED`.

  boolean-parse    Boolean text is read only through `utils/xsd_bool.h`.

                   Excel reads exactly `1` / `true` / `0` / `false`; pugixml's
                   `as_bool` takes any word starting 1/t/T/y/Y, and a local
                   `== "true"` comparison drops `1` or reads `TRUE`, so one
                   attribute would mean two things in two readers.

  sheet-lock       A sheet's `spill_mutex_` is taken only through
                   `Sheet::ReadLock` / `Sheet::WriteLock` and the pooled
                   layer's `hold_for_layer` / `release_from_layer`.

                   During a parallel recalc layer the caller holds every
                   sheet and the layer's workers read without the lock; a
                   raw lock elsewhere would deadlock a worker against its own
                   caller. The helper definitions are listed in
                   `SHEET_LOCK_ALLOWED`.

  reference-epoch  Every public `Workbook` mutator is classified as moving
                   references or not.

                   A verbatim part kept from the load names cells by their
                   load-time address and is dropped at save once the
                   workbook's reference epoch moves. A member listed in
                   `REFERENCE_EPOCH_MOVES` must reach the shared reference
                   rewrite or bump the epoch itself, one listed in
                   `REFERENCE_EPOCH_KEEPS` must reach neither, and an
                   unlisted member fails. Reachability follows calls by name
                   through the functions defined in `src/*.cpp`.

  all              Run every check above (default).

Stdlib only; no build artifacts or network access required.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
SRC_ROOT = REPO_ROOT / "src"

SOURCE_SUFFIXES = (".cpp", ".h", ".cc")


def _scan(pattern: re.Pattern[str], allowed: set[Path]) -> list[str]:
    """Returns `path:line: text` for every match outside `allowed`."""
    hits: list[str] = []
    for path in sorted(SRC_ROOT.rglob("*")):
        if path.suffix not in SOURCE_SUFFIXES or path in allowed:
            continue
        for lineno, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
            if pattern.search(line):
                hits.append(f"{path.relative_to(REPO_ROOT)}:{lineno}: {line.strip()}")
    return hits


def _report(name: str, hits: list[str], remedy: str) -> bool:
    if not hits:
        print(f"{name}: ok")
        return True
    print(f"{name}: FAILED", file=sys.stderr)
    for hit in hits:
        print(f"  {hit}", file=sys.stderr)
    print(f"\n{remedy}", file=sys.stderr)
    return False


# Layer graph. Each group maps to the groups whose headers it may include
# (itself is always allowed).
LAYER_ALLOWED: dict[str, frozenset[str]] = {
    "utils": frozenset({"utils"}),
    "value": frozenset({"utils", "value"}),
    "parser": frozenset({"utils", "value", "parser"}),
    "model": frozenset({"utils", "value", "model"}),
    "pivot": frozenset({"utils", "value", "model", "pivot"}),
    "eval": frozenset({"utils", "value", "parser", "model", "pivot", "eval"}),
    "cf": frozenset({"utils", "value", "parser", "model", "eval", "cf"}),
    "print": frozenset({"utils", "value", "model", "eval", "print"}),
    "io": frozenset({"utils", "value", "parser", "model", "pivot", "io"}),
    "drawing": frozenset({"utils", "value", "model", "print", "io", "drawing"}),
    "facade": frozenset(
        {"utils", "value", "parser", "model", "pivot", "eval", "cf", "print", "io", "drawing", "facade"}
    ),
    "app": frozenset(
        {"utils", "value", "parser", "model", "pivot", "eval", "cf", "print", "io", "drawing", "facade", "app"}
    ),
}

# Groups in which the `io::` namespace token is banned outside comments.
LAYER_NO_IO = frozenset({"value", "parser", "model", "pivot", "eval", "cf", "print"})

# Top-level files that belong to the value layer; every other top-level file
# except the facade files is model. The Excel profile and locale tables are
# leaf data the parser reads, so they sit beside Value.
_VALUE_FILES = ("value.", "sheet_name", "phonetic.h", "value_sort_order.h", "excel_profile.", "excel_locale.")

# Top-level files that implement the `Workbook` facade.
_FACADE_FILES = frozenset(
    {
        "workbook.cpp",
        "workbook_calc.cpp",
        "workbook_internal.h",
        "workbook_defined_names.cpp",
        "workbook_error_detail.cpp",
        "workbook_external_links.cpp",
        "workbook_location.cpp",
        "workbook_cell_styles.cpp",
        "workbook_hyperlinks.cpp",
        "workbook_host_functions.cpp",
        "workbook_merges_arrays.cpp",
        "workbook_formula_index.h",
        "workbook_formula_index.cpp",
        "workbook_ref_rewrite.h",
        "workbook_ref_rewrite.cpp",
        "workbook_copy_sheet.cpp",
        "workbook_data_table.cpp",
        "workbook_pivot_blocked.cpp",
        "workbook_pivot_details.cpp",
        "workbook_pivot_projection.cpp",
        "workbook_pivot_refresh.cpp",
        "workbook_cf_priority.h",
        "workbook_cf_priority.cpp",
        "workbook_row_col_cf_dv.h",
        "workbook_row_col_cf_dv.cpp",
        "workbook_row_col_edit.cpp",
        "workbook_row_col_plan.cpp",
        "workbook_range_move.cpp",
        "workbook_row_rotate.cpp",
        "workbook_tables.cpp",
        "workbook_table_totals.cpp",
        "workbook_table_styles.cpp",
        "workbook_theme_package.h",
        "workbook_theme_package.cpp",
        "workbook_table_insert.cpp",
        "workbook_table_header.cpp",
        "workbook_table_column_names.cpp",
        "workbook_table_loss.h",
        "workbook_table_loss.cpp",
        "table_calc_column.h",
        "table_calc_column.cpp",
        "table_totals_sync.h",
        "table_totals_sync.cpp",
        "workbook_sheet_mutation.h",
        "workbook_sheets.cpp",
        "workbook_auto_filter.cpp",
        "workbook_cell_edit.cpp",
        "workbook_cell_picture.cpp",
    }
)

# Headers under `pivot/` and `cf/` that are model types rather than engine.
_MODEL_HEADERS = frozenset(
    {
        "pivot/pivot_types.h",
        "pivot/pivot_table.h",
        "pivot/pivot_cache.h",
        "pivot/pivot_result.h",
        "cf/cf_rule_traits.h",
        "cf/cf_types.h",
        "cf/cf_x14_id.h",
    }
)

_APP_DIRS = frozenset({"c_api", "cli", "wasm", "node_addon"})

# (includer, included), both relative to `src/`, mapped to the reason the
# upward include stays.
LAYER_BASELINE: dict[tuple[str, str], str] = {
    ("value.cpp", "eval/lambda_value.h"): "Value owns the LAMBDA payload.",
    ("pivot/value_order.h", "eval/collation.h"): "Pivot item ordering shares the eval text collation.",
    ("pivot/value_order.h", "eval/eval_profile_scope.h"): "Pivot collation reads the evaluating profile.",
    ("pivot/filter_engine.cpp", "eval/collation.h"): "Label filters collate like the items they filter.",
    ("pivot/pivot_locale.cpp", "eval/collation.h"): "Default data-field names collide under the profile collation.",
    (
        "pivot/field_patch.cpp",
        "eval/collation.h",
    ): "A renamed field or item collides with a sibling under the profile collation.",
    ("pivot/filter_engine.cpp", "eval/collated_wildcard.h"): "Caption begins/ends/contains match like SEARCH.",
    ("pivot/filter_engine.h", "eval/collated_wildcard.h"): "The record filter keeps one caption matcher per filter.",
    ("pivot/filter_engine.cpp", "eval/eval_profile_scope.h"): "Pivot collation reads the evaluating profile.",
    ("pivot/pivot_evaluator.cpp", "eval/eval_profile_scope.h"): "Pivot evaluation scopes the collation profile.",
    ("pivot/hierarchy_builder.cpp", "eval/text_format/display_text.h"): (
        "Numeric axis items are labelled in their field's number format, like the cells Excel draws."
    ),
    ("pivot/pivot_evaluator.cpp", "eval/text_format/number_format.h"): (
        "A numeric item takes its cache field's format only when that format shows a date or time, as Excel draws it."
    ),
    ("pivot/field_grouping.cpp", "eval/text_format/display_text.h"): (
        "Date group items show their bounds as the locale's short date, as Excel writes them."
    ),
    ("pivot/pivot_refresh.cpp", "eval/text_format/display_text.h"): (
        "A refreshed field is named by its header cell's displayed text, as Excel names it."
    ),
    ("pivot/pivot_source.cpp", "eval/a1_parse.h"): (
        "A worksheet source ref is A1 text read with the grammar INDIRECT and names use."
    ),
    ("io/ooxml_writer.cpp", "eval/eval_profile_scope.h"): "Pivot write plans collate shared items like evaluation.",
    ("io/future_functions.cpp", "eval/builtin_names.h"): (
        "A call is stored as a built-in exactly when evaluation binds it to one."
    ),
    ("io/xlsb/ptg_encoder_calls.cpp", "eval/builtin_names.h"): (
        "A call token takes reference class exactly where evaluation lets the built-in return a reference,"
        " as future_functions.cpp reads the same table for stored built-ins."
    ),
    (
        "io/xlsb/pivot_part_plan.cpp",
        "eval/eval_profile_scope.h",
    ): "Pivot write plans collate shared items like evaluation.",
    ("io/xlsb/ptg_operand_class.cpp", "eval/function_registry.h"): (
        "A formula is marked dynamic-array exactly where evaluation takes an argument element by element."
    ),
    ("io/xlsb/ptg_operand_class.cpp", "eval/tree_walker_lazy_table.h"): (
        "A formula is marked dynamic-array exactly where evaluation takes an argument element by element."
    ),
    ("io/num_fmt_save_plan.cpp", "eval/text_format/number_format.h"): (
        "A saved code escapes a comma exactly where the renderer reads it as literal text."
    ),
    ("sheet_name.cpp", "eval/collation.h"): "Name identity and name order are the measured Mac text collation.",
    ("cell_style_save_plan.cpp", "eval/collation.h"): "Saved cell styles merge and sort under the profile collation.",
}

_INCLUDE_RE = re.compile(r'^\s*#\s*include\s+"([^"]+)"')
_IO_TOKEN_RE = re.compile(r"\bio::")


def _layer_of(rel: Path) -> str | None:
    """Returns the layer group of a path relative to `src/`, or None."""
    top = rel.parts[0]
    if len(rel.parts) == 1:
        if rel.name in _FACADE_FILES:
            return "facade"
        return "value" if rel.name.startswith(_VALUE_FILES) else "model"
    if top in ("pivot", "cf"):
        if rel.as_posix() in _MODEL_HEADERS:
            return "model"
        return "pivot" if top == "pivot" else "cf"
    if top in _APP_DIRS:
        return "app"
    return top if top in LAYER_ALLOWED else None


def _blank_comments_and_strings(text: str) -> str:
    """Replaces comments and string/char literal bodies with spaces, keeping newlines."""
    out: list[str] = []
    i, n = 0, len(text)
    while i < n:
        two = text[i : i + 2]
        if two == "//":
            while i < n and text[i] != "\n":
                out.append(" ")
                i += 1
        elif two == "/*":
            end = text.find("*/", i + 2)
            end = n if end < 0 else end + 2
            out.extend(c if c == "\n" else " " for c in text[i:end])
            i = end
        elif text[i] in "\"'":
            quote = text[i]
            out.append(quote)
            i += 1
            while i < n and text[i] != quote and text[i] != "\n":
                if text[i] == "\\":
                    out.append(" ")
                    i += 1
                out.append(" ")
                i += 1
            if i < n and text[i] == quote:
                out.append(quote)
                i += 1
        else:
            out.append(text[i])
            i += 1
    return "".join(out)


def _resolve_include(includer: Path, spelled: str) -> Path | None:
    """Resolves a quoted include as the compiler does: beside the includer first, then from src/."""
    for base in (includer.parent, SRC_ROOT):
        candidate = Path(os.path.normpath(base / spelled))
        if candidate.is_file() and SRC_ROOT in candidate.parents:
            return candidate.relative_to(SRC_ROOT)
    return None


def check_layers() -> bool:
    hits: list[str] = []
    for path in sorted(SRC_ROOT.rglob("*")):
        if path.suffix not in SOURCE_SUFFIXES:
            continue
        rel = path.relative_to(SRC_ROOT)
        group = _layer_of(rel)
        if group is None:
            continue
        text = path.read_text(encoding="utf-8")
        for lineno, line in enumerate(text.splitlines(), start=1):
            match = _INCLUDE_RE.match(line)
            if not match:
                continue
            target = _resolve_include(path, match.group(1))
            if target is None:
                continue
            target_group = _layer_of(target)
            if target_group is None or target_group in LAYER_ALLOWED[group]:
                continue
            if (rel.as_posix(), target.as_posix()) in LAYER_BASELINE:
                continue
            hits.append(f"src/{rel}:{lineno}: {group} includes {target.as_posix()} ({target_group})")
        if group in LAYER_NO_IO:
            code = _blank_comments_and_strings(text)
            for lineno, line in enumerate(code.splitlines(), start=1):
                if _IO_TOKEN_RE.search(line):
                    hits.append(f"src/{rel}:{lineno}: {group} names the io:: namespace")
    return _report(
        "layers",
        hits,
        "Include only downward (utils < value < parser < model < pivot < eval < cf/print; io beside eval).\n"
        "Move the shared type into the lower layer instead of including upward; a\n"
        "deliberate exception goes in LAYER_BASELINE with its reason.",
    )


def check_array_alloc() -> bool:
    seam = SRC_ROOT / "eval" / "array_alloc.cpp"
    hits = _scan(re.compile(r"create\s*<\s*ArrayValue\s*>"), {seam})
    return _report(
        "array-alloc",
        hits,
        "Call `eval::allocate_array_value(rows, cols, arena, out_buffer, max_cells)`\n"
        f"instead; only {seam.relative_to(REPO_ROOT)} may allocate the header directly.",
    )


def check_xml_passthrough() -> bool:
    seam = SRC_ROOT / "io" / "xml_passthrough.cpp"
    hits = _scan(re.compile(r"\bformat_raw\b"), {seam})
    return _report(
        "xml-passthrough",
        hits,
        "Call `io::append_raw_xml` / `io::raw_xml` for one element, or\n"
        "`io::capture_unknown_children` for the unmodelled children of a parent;\n"
        f"only {seam.relative_to(REPO_ROOT)} may drive a pugixml writer directly.",
    )


# Functions implemented in utils/elementary_math.
ELEMENTARY_FUNCTIONS = ("sin", "cos", "tan", "atan", "exp", "log", "log10", "pow")


def check_target_mode() -> bool:
    seam = SRC_ROOT / "io" / "ooxml" / "relationship_xml.h"
    # Any `"TargetMode"` argument is a read, except the writer's `append_attribute`.
    hits = _scan(re.compile(r'^(?!.*\bappend_attribute\b).*"TargetMode"'), {seam})
    return _report(
        "target-mode",
        hits,
        "Call `io::ooxml::is_external_relationship(rel)`; only\n"
        f"{seam.relative_to(REPO_ROOT)} may read the `TargetMode` attribute.",
    )


def check_elementary_math() -> bool:
    seams = {SRC_ROOT / "utils" / "elementary_math.cpp", SRC_ROOT / "utils" / "elementary_math_exp_log.cpp"}
    names = "|".join(ELEMENTARY_FUNCTIONS)
    pattern = re.compile(rf"(?<!\w)(?:std)?::(?:{names})\b")
    hits: list[str] = []
    for path in sorted(SRC_ROOT.rglob("*")):
        if path.suffix not in SOURCE_SUFFIXES or path in seams:
            continue
        code = _blank_comments_and_strings(path.read_text(encoding="utf-8")).splitlines()
        for lineno, line in enumerate(code, start=1):
            if pattern.search(line):
                hits.append(f"{path.relative_to(REPO_ROOT)}:{lineno}: {line.strip()}")
    return _report(
        "elementary-math",
        hits,
        "Call `elementary::<name>` from utils/elementary_math.h; only the\n"
        "utils/elementary_math sources may compute these functions themselves.",
    )


def check_number_parse() -> bool:
    pattern = re.compile(r"\.as_(?:double|float)\s*\(|(?<![\w.])(?:std::)?(?:strto(?:d|f|ld)|atof|sto(?:d|f|ld))\s*\(")
    hits: list[str] = []
    for path in sorted(SRC_ROOT.rglob("*")):
        if path.suffix not in SOURCE_SUFFIXES:
            continue
        code = _blank_comments_and_strings(path.read_text(encoding="utf-8")).splitlines()
        for lineno, line in enumerate(code, start=1):
            if pattern.search(line):
                hits.append(f"{path.relative_to(REPO_ROOT)}:{lineno}: {line.strip()}")
    return _report(
        "number-parse",
        hits,
        "Parse with utils/double_parse.h, or in a reader with `io::attr_f64` /\n"
        "`io::parse_xsd_double`; strtod and pugixml's as_double / as_float do not.",
    )


# (path, code fragment on the line): why that site keeps its own integer parse.
INTEGER_PARSE_ALLOWED: dict[tuple[str, str], str] = {
    ("utils/double_format.cpp", "std::atoi("): "Exponent of text this engine formatted.",
    ("eval/locale_text.cpp", "std::atoi("): "Exponent of text this engine formatted.",
    ("eval/builtins/numeric_helpers.h", "std::atoi("): "Exponent the caller's scan already validated.",
    ("eval/builtins/complex_num_text.cpp", "std::atoi("): "Exponent the caller's scan already validated.",
}


_INTEGER_PARSE_RE = re.compile(
    r"\.as_(?:int|uint|llong|ullong)\s*\("
    r"|(?<![\w.])(?:std::)?(?:strto(?:l|ll|ul|ull)|ato(?:i|l|ll)|sto(?:i|l|ll|ul|ull))\s*\("
)


def _allowlisted_violations(
    pattern: re.Pattern[str], sources: dict[str, str], allowed: dict[tuple[str, str], str], table: str
) -> list[str]:
    """Lines of `{path relative to src/: text}` matching `pattern` outside comments and strings, less the sites
    `allowed` lists by (path, fragment on the line); an `allowed` entry matching no line is stale."""
    hits: list[str] = []
    used: set[tuple[str, str]] = set()
    for rel, text in sources.items():
        raw = text.splitlines()
        for lineno, line in enumerate(_blank_comments_and_strings(text).splitlines(), start=1):
            if not pattern.search(line):
                continue
            keys = [key for key in allowed if key[0] == rel and key[1] in raw[lineno - 1]]
            if keys:
                used.update(keys)
                continue
            hits.append(f"src/{rel}:{lineno}: {line.strip()}")
    hits += [f"src/{p}: stale {table} entry {frag!r}" for (p, frag) in allowed if (p, frag) not in used]
    return hits


def integer_parse_violations(
    sources: dict[str, str], allowed: dict[tuple[str, str], str] = INTEGER_PARSE_ALLOWED
) -> list[str]:
    return _allowlisted_violations(_INTEGER_PARSE_RE, sources, allowed, "INTEGER_PARSE_ALLOWED")


def check_integer_parse() -> bool:
    seam = SRC_ROOT / "io" / "xml_utils.cpp"
    sources = {
        path.relative_to(SRC_ROOT).as_posix(): path.read_text(encoding="utf-8")
        for path in sorted(SRC_ROOT.rglob("*"))
        if path.suffix in SOURCE_SUFFIXES and path != seam
    }
    return _report(
        "integer-parse",
        integer_parse_violations(sources),
        "Parse with the lexer of the part's grammar in io/xml_utils.h (`parse_xml_u32_attr`,\n"
        "`attr_i32` / `attr_i64`, `parse_dml_u32`, `parse_chart_*`); pugixml's as_int family and\n"
        "strtol / atoi do not read integers as Excel does. A site that must keep its own parse\n"
        "goes in INTEGER_PARSE_ALLOWED with its reason.",
    )


_DOUBLE_SORT = "Ascending doubles with the default comparator: every such site shares one instantiation."
_DOUBLE_SELECT = "Selection over doubles with the default comparator: every such site shares one instantiation."

# (path, code fragment on the line): why that site keeps its own sort.
SORT_ALLOWED: dict[tuple[str, str], str] = {
    ("numeric_aggregate_kernels.cpp", "std::sort(xs.begin(), xs.end());"): _DOUBLE_SORT,
    ("numeric_aggregate_kernels.cpp", "std::nth_element(xs.begin()"): _DOUBLE_SELECT,
    ("cf/auto_filter_eval.cpp", "std::nth_element(numbers.begin()"): _DOUBLE_SELECT,
    ("eval/aggregate_lazy.cpp", "std::sort(xs.begin(), xs.end());"): _DOUBLE_SORT,
    ("eval/workdays_lazy.cpp", "std::sort(out_holidays->begin(), out_holidays->end());"): _DOUBLE_SORT,
    ("eval/rank_lazy.cpp", "std::sort(sorted.begin(), sorted.end());"): _DOUBLE_SORT,
    ("eval/builtins/stats/stats_order.cpp", "std::sort(xs.value().begin(), xs.value().end());"): _DOUBLE_SORT,
    ("eval/builtins/stats/stats_order.cpp", "std::sort(sorted.begin(), sorted.end());"): _DOUBLE_SORT,
}

_SORT_RE = re.compile(r"(?<![\w.])std::(?:ranges::)?(?:sort|stable_sort|nth_element|partial_sort(?:_copy)?)\s*\(")


def sort_owner_violations(sources: dict[str, str], allowed: dict[tuple[str, str], str] = SORT_ALLOWED) -> list[str]:
    return _allowlisted_violations(_SORT_RE, sources, allowed, "SORT_ALLOWED")


_SHEET_LOCK_HELPER = "Lock-state helper: the one place the sheet mutex is taken or released."

# (path, code fragment on the line): the member itself and the helper bodies that touch it.
SHEET_LOCK_ALLOWED: dict[tuple[str, str], str] = {
    ("sheet.h", "mutable sheet_copy::FreshMutex spill_mutex_;"): "The member declaration.",
    ("sheet.cpp", "mutex_(&sheet.spill_mutex_->mutex)"): _SHEET_LOCK_HELPER,
    ("sheet.cpp", "sheet.spill_mutex_->layer.load("): _SHEET_LOCK_HELPER,
    ("sheet.cpp", "mutex_(sheet.spill_mutex_->mutex)"): _SHEET_LOCK_HELPER,
    ("sheet.cpp", "spill_mutex_->mutex.lock();"): _SHEET_LOCK_HELPER,
    ("sheet.cpp", "spill_mutex_->layer.store(layer,"): _SHEET_LOCK_HELPER,
    ("sheet.cpp", "spill_mutex_->layer.store(nullptr,"): _SHEET_LOCK_HELPER,
    ("sheet.cpp", "spill_mutex_->mutex.unlock();"): _SHEET_LOCK_HELPER,
}

_SHEET_LOCK_RE = re.compile(r"\bspill_mutex_\b")


def sheet_lock_violations(
    sources: dict[str, str], allowed: dict[tuple[str, str], str] = SHEET_LOCK_ALLOWED
) -> list[str]:
    return _allowlisted_violations(_SHEET_LOCK_RE, sources, allowed, "SHEET_LOCK_ALLOWED")


def check_sheet_lock() -> bool:
    sources = {
        path.relative_to(SRC_ROOT).as_posix(): path.read_text(encoding="utf-8")
        for path in sorted(SRC_ROOT.rglob("*"))
        if path.suffix in SOURCE_SUFFIXES
    }
    return _report(
        "sheet-lock",
        sheet_lock_violations(sources),
        "Take the sheet lock with `const ReadLock guard(*this);` in a const member or\n"
        "`const WriteLock guard(*this);` in a mutator; a pooled layer's workers read under the\n"
        "caller's hold and must not lock the mutex themselves.",
    )


def check_sort_owner() -> bool:
    seam = SRC_ROOT / "utils" / "index_sort.cpp"
    sources = {
        path.relative_to(SRC_ROOT).as_posix(): path.read_text(encoding="utf-8")
        for path in sorted(SRC_ROOT.rglob("*"))
        if path.suffix in SOURCE_SUFFIXES and path != seam
    }
    return _report(
        "sort-owner",
        sort_owner_violations(sources),
        "Sort with `sort_by_index` / `sorted_index_order` / `sort_index_order` from utils/index_sort.h;\n"
        "each private std::sort adds its own introsort to the binary. A site that must keep its own\n"
        "goes in SORT_ALLOWED with its reason.",
    )


LIMIT_TAGS = frozenset({"engine", "excel", "format", "internal"})

# Facade sources that define limit constants outside src/.
_LIMIT_JS_FILES = ("packages/npm/common.mjs",)
_LIMIT_PY_DIR = "packages/python/formulon"

_LIMIT_CPP_DEF_RE = re.compile(r"^(?:(?:inline )?constexpr\b|  static constexpr\b).*?\b(kMax\w+)\s*=")
_LIMIT_JS_DEF_RE = re.compile(r"^(?:export )?const\s+(MAX_\w+)\s*=")
_LIMIT_PY_DEF_RE = re.compile(r"^(_\w*_CAP)\s*=")
_LIMIT_TAG_RE = re.compile(r"(?://|#)\s*@limit:\s*(\S*)")
_LIMIT_CPP_NAME_RE = re.compile(r"\bkMax\w+\b")
_LIMIT_JS_NAME_RE = re.compile(r"\bMAX_\w+\b")
_LIMIT_PY_NAME_RE = re.compile(r"\b_\w*_CAP\b")
_LIMIT_ERROR_HELPER_RE = re.compile(r"\b(?:make_error|invalid_argument|invalid|set_binding_error|group_error)\s*\(")
_LIMIT_RESOURCE_CODE_RE = re.compile(r"\bkSecurityResourceLimit\b|\bFM_STATUS_SECURITY_RESOURCE_LIMIT\b")
_LIMIT_FACADE_CODE_RE = re.compile(r"StatusCode\.(?:SecurityResourceLimit|SECURITY_RESOURCE_LIMIT)\b")
_LIMIT_BUDGET_RE = re.compile(r"\bResourceBudget(?:\s+\w+)?\s*[({]")
_LIMIT_CPP_WINDOW = 6
_LIMIT_FACADE_WINDOW = 8


def _limit_tag_for(lines: list[str], idx: int) -> tuple[str | None, bool]:
    """Returns (tag value, present) from the definition line or the one above."""
    above = lines[idx - 1].lstrip() if idx > 0 else ""
    for text in (lines[idx], above if above.startswith(("//", "#")) else ""):
        match = _LIMIT_TAG_RE.search(text)
        if match:
            return match.group(1), True
    return None, False


def _limit_call_args(code: list[str], idx: int, start: int) -> tuple[str, int]:
    """Returns the text between the bracket at (idx, start) and its match, and the arg count."""
    text = "\n".join(code[idx : idx + 4])[start:]
    depth, commas, body = 0, 0, []
    for ch in text:
        if ch in "({[":
            depth += 1
            if depth == 1:
                continue
        elif ch in ")}]":
            depth -= 1
            if depth == 0:
                break
        elif ch == "," and depth == 1:
            commas += 1
        body.append(ch)
    return "".join(body), commas + 1


def limit_origin_violations(sources: dict[str, str]) -> list[str]:
    """Checks the origin-tag rules over `{relative path: text}`; the language follows the suffix."""
    kinds: dict[str, str] = {}
    for rel in sources:
        suffix = Path(rel).suffix
        kinds[rel] = "cpp" if suffix in SOURCE_SUFFIXES else "js" if suffix == ".mjs" else "py"
    def_res = {"cpp": _LIMIT_CPP_DEF_RE, "js": _LIMIT_JS_DEF_RE, "py": _LIMIT_PY_DEF_RE}
    name_res = {"cpp": _LIMIT_CPP_NAME_RE, "js": _LIMIT_JS_NAME_RE, "py": _LIMIT_PY_NAME_RE}

    hits: list[str] = []
    raw: dict[str, list[str]] = {}
    local: dict[str, dict[str, str]] = {}
    shared: dict[str, str] = {}
    definitions: set[tuple[str, int]] = set()
    for rel, text in sources.items():
        raw[rel] = text.splitlines()
        local[rel] = {}
        for idx, line in enumerate(raw[rel]):
            match = def_res[kinds[rel]].match(line)
            if not match:
                continue
            definitions.add((rel, idx))
            name = match.group(1)
            tag, present = _limit_tag_for(raw[rel], idx)
            if not present:
                hits.append(f"{rel}:{idx + 1}: {name} has no `@limit:` tag")
            elif tag not in LIMIT_TAGS:
                hits.append(f"{rel}:{idx + 1}: {name} has unknown `@limit: {tag}` (use engine|excel|format|internal)")
            else:
                local[rel][name] = tag
                shared.setdefault(name, tag)

    for rel, lines in raw.items():
        kind = kinds[rel]
        code = _blank_comments_and_strings("\n".join(lines)).splitlines() if kind == "cpp" else lines
        for idx, line in enumerate(code):
            if (rel, idx) in definitions or (kind != "cpp" and line.lstrip().startswith(("//", "#"))):
                continue
            for name in dict.fromkeys(name_res[kind].findall(line)):
                tag = local[rel].get(name) or shared.get(name)
                if tag not in ("engine", "excel", "format"):
                    continue
                where = f"{rel}:{idx + 1}: {name}"
                esc = re.escape(name)
                comparison = re.search(rf"(?<![<>\-])[<>]=?\s*{esc}\b|\b{esc}\s*(?:[<>]=?)(?![<>])", line)
                if kind != "cpp":
                    window = "\n".join(lines[idx : idx + _LIMIT_FACADE_WINDOW + 1])
                    if tag == "engine" and comparison and not _LIMIT_FACADE_CODE_RE.search(window):
                        hits.append(
                            f"{where} (engine) is compared without StatusCode.SecurityResourceLimit "
                            f"within {_LIMIT_FACADE_WINDOW} lines"
                        )
                    continue
                clamp = re.search(
                    rf"\b(?:std::)?(?:min|clamp)\s*(?:<[^>()]*>)?\s*\([^;]*\b{esc}\b|\.resize\(\s*{esc}\b", line
                )
                budget = _LIMIT_BUDGET_RE.search(line)
                if budget and name not in line[budget.end() - 1 :]:
                    budget = None
                window = "\n".join(code[idx : idx + _LIMIT_CPP_WINDOW + 1])
                if tag == "engine":
                    if clamp:
                        hits.append(f"{where} (engine) clamps instead of refusing with kSecurityResourceLimit")
                    if budget:
                        _, argc = _limit_call_args(code, idx, budget.end() - 1)
                        if argc > 2:
                            hits.append(f"{where} (engine) is a ResourceBudget ceiling with a third argument")
                    elif comparison and not clamp:
                        helper = None
                        for j in range(idx, min(idx + _LIMIT_CPP_WINDOW + 1, len(code))):
                            helper = _LIMIT_ERROR_HELPER_RE.search(code[j])
                            if helper:
                                call = "\n".join(code[j : j + 4])[helper.start() :].split(";", 1)[0]
                                if not _LIMIT_RESOURCE_CODE_RE.search(call):
                                    hits.append(
                                        f"{where} (engine) is followed by a refusal other than "
                                        f"kSecurityResourceLimit (line {j + 1})"
                                    )
                                break
                elif (comparison or budget or clamp) and _LIMIT_RESOURCE_CODE_RE.search(window):
                    hits.append(f"{where} ({tag}) is followed by kSecurityResourceLimit")
    return hits


def check_limit_origin() -> bool:
    sources: dict[str, str] = {}
    for path in sorted(SRC_ROOT.rglob("*")):
        if path.suffix in SOURCE_SUFFIXES:
            sources[path.relative_to(REPO_ROOT).as_posix()] = path.read_text(encoding="utf-8")
    for rel in _LIMIT_JS_FILES:
        sources[rel] = (REPO_ROOT / rel).read_text(encoding="utf-8")
    for path in sorted((REPO_ROOT / _LIMIT_PY_DIR).glob("*.py")):
        sources[path.relative_to(REPO_ROOT).as_posix()] = path.read_text(encoding="utf-8")
    return _report(
        "limit-origin",
        limit_origin_violations(sources),
        "Tag every ceiling `// @limit: engine|excel|format|internal` (`# @limit:` in Python).\n"
        "engine: refused with kSecurityResourceLimit, never clamped; excel/format: never\n"
        "kSecurityResourceLimit. Fix the code or the tag; there is no allow-list.",
    )


def check_boolean_parse() -> bool:
    seam = SRC_ROOT / "utils" / "xsd_bool.h"
    pattern = re.compile(r'\.as_bool\s*\(|[=!]=\s*"(?:true|false)"|"(?:true|false)"\s*[=!]=')
    return _report(
        "boolean-parse",
        _scan(pattern, {seam}),
        "Read with `parse_xsd_bool` / `read_xsd_bool` / `read_ct_boolean` from\n"
        f"{seam.relative_to(REPO_ROOT)}, naming the schema default.",
    )


# Public `Workbook` members that move references. A verbatim part kept from the
# load names cells by their load-time address, so each of these must reach the
# reference epoch: through the shared rewrite, or by bumping it directly.
REFERENCE_EPOCH_MOVES = {
    "rename_sheet": "rewrites every reference to the sheet",
    "remove_sheet": "rewrites references to the sheet to #REF!",
    "move_sheet": "rewrites 3D references across the moved sheet",
    "copy_sheet": "rewrites the copy's sheet-local names and references",
    "insert_rows": "shifts references below the band",
    "insert_cols": "shifts references right of the band",
    "delete_rows": "shifts or invalidates references in and below the band",
    "delete_cols": "shifts or invalidates references in and right of the band",
    "insert_cells": "shifts references beside the inserted cells",
    "delete_cells": "shifts or invalidates references beside the deleted cells",
    "add_table": "shifts cells down when the new table needs a header row",
    "insert_table_rows": "inserts a band inside the table",
    "insert_table_columns": "inserts a band inside the table",
    "set_table_header_row": "inserts or deletes the header band",
    "set_table_totals_row": "inserts or deletes the totals band",
    "rename_table": "rewrites structured references to the table",
    "rename_table_column": "rewrites structured references to the column",
    "set_defined_name": "respells or retargets every use of the name",
    "set_defined_name_scoped": "respells or retargets every use of the name",
    "resize_table": "changes the cells the table's references name; no text is rewritten",
    "grow_table": "grows the table under an entry; no text is rewritten",
    "move_cells": "moves cells without rewriting references to them, as Excel does",
    "add_pivot": "places a report over cells other parts may name; no text is rewritten",
    "move_pivot": "moves a report's cells; no text is rewritten",
    "remove_pivot": "clears a report's cells; no text is rewritten",
    "show_pivot_details": "adds a detail sheet holding a table",
}

# Every other public non-const member, grouped by why it moves no reference.
# A member in neither table fails the check, so a new one is classified when it
# is added.
REFERENCE_EPOCH_KEEPS = {
    "load and save state, set by a reader or writer before any edit": (
        "add_passthrough_part add_pivot_cache add_pivot_cache_field add_workbook_relationship "
        "adopt_saved_blocked_pivots apply_legacy_implicit_intersections apply_loaded_dynamic_array_marks "
        "apply_loaded_recalc_marks apply_open_active_sheet_rule assign_loaded_profile bind_external_books "
        "erase_passthrough_parts infer_table_calculated_columns ingest_stored_formula ingest_stored_table_formula "
        "normalize_table_totals_cells replace_passthrough_part request_pivot_refresh_on_load "
        "respell_loaded_formulas restore_blocked_pivot restore_blocked_spill restore_compatibility_stamp "
        "restore_error_detail restore_range_style set_book_views_xml set_calc_features set_compatibility_version "
        "set_default_content_types set_defined_names set_external_links set_file_sharing_xml set_file_version_xml "
        "set_kind set_loaded_abs_path set_loaded_cell_formula set_passthrough_parts set_sheet_auto_filter_xml "
        "set_styles set_tables set_unknown_package_rels set_unknown_workbook_rels set_unmodelled_pivot_caches "
        "set_workbook_ext_lst_xml set_workbook_pr_xml set_workbook_protection_xml set_workbook_root_extra_attrs "
        "set_xlsb_book_frt set_xlsb_pivot_cache_ids set_xlsb_placeholder_marks set_xlsb_user_book_views set_xti_order "
        "settle_blocked_pivots settle_pivot_refresh_on_load"
    ),
    "raw access; the caller edits the model directly and owns its consistency": (
        "intern_picture intern_text mutable_calc_options mutable_persons mutable_pivot_caches mutable_raw_children "
        "mutable_styles mutable_tables mutable_text_storage picture_table pivots_of_cache range_style_bases "
        "recalc_engine sheet"
    ),
    "calculation and host state": (
        "add_host_function begin_cell_edit begin_counted_edit begin_edit_batch clear_host_functions clear_pinned_now "
        "clear_pivot_projection counts_edits end_edit_batch ensure_calculated finish_cell_edit finish_counted_edit "
        "finish_formula_entry inject_calc_failures_for_testing invalidate_pivot_results "
        "mark_all_formulas_dirty mark_cell_dependents_dirty mark_pivot_data_readers_dirty mark_row_visibility_dependents_dirty "
        "partial_recalc "
        "post_host_failure post_host_result_array post_host_result_value project_pending_pivots project_pivot recalc "
        "recalc_data_tables recalc_full recalc_full_parallel recalc_parallel refresh_pivot_cache "
        "reindex_formulas_for_table_change remove_host_function set_calc_mode set_date1904 set_excel_profile "
        "set_host_result_listener set_iterative_options set_iterative_progress set_pinned_now"
    ),
    "cell content and formatting at fixed addresses": (
        "add_data_table add_merge add_validation clear_cell_picture clear_cell_xf_index clear_hyperlinks clear_merges "
        "clear_table_calculated_column copy_cells drop_calculated_column_if_empty follow_entered_table_formula "
        "decide_block_calculated_columns ingest_entered_formula "
        "place_picture_value remap_range_style remove_data_table remove_hyperlinks_intersecting remove_merge_at "
        "remove_merges_intersecting remove_validation set_array_formula set_cell_formula set_cell_picture "
        "set_cell_text set_cell_value set_cell_xf_index set_hyperlink set_range_xf_index set_table_calculated_column "
        "sync_table_totals_cell write_table_totals_cell"
    ),
    "properties no reference names; a new sheet is named by nothing yet": (
        "add_person add_sheet add_sheet_entered add_sheet_validated add_threaded_comment apply_theme "
        "edit_threaded_comment remove_person remove_sheet_auto_filter remove_table_auto_filter remove_table_style "
        "remove_threaded_comment rename_pivot reset_theme set_active_sheet set_defined_name_comment "
        "set_defined_name_hidden set_location set_sheet_auto_filter set_table_auto_filter set_theme_colors "
        "set_theme_fonts set_theme_script_font set_thread_resolved"
    ),
}

REFERENCE_EPOCH_ROOTS = frozenset({"bump_reference_epoch", "rewrite_sheet_metadata_formulas"})
_ACCESS = re.compile(r"^(public|private|protected)\s*:\s*")
_NOT_A_FUNCTION = re.compile(
    r"^(using|friend|static_assert|typedef|enum|struct|class|template\s*<.*>\s*(struct|class))\b"
)


def public_mutators(header: str, class_name: str) -> list[str]:
    """Returns the public non-const, non-static member functions declared in `class_name`."""
    text = _blank_comments_and_strings(header)
    found = re.search(rf"\bclass\s+{class_name}\s*(?:final\s*)?\{{", text)
    if found is None:
        return []
    names: list[str] = []
    access, stmt, depth, i = "private", "", 1, found.end()
    while depth > 0 and i < len(text):
        c = text[i]
        i += 1
        if depth == 1 and c in ";{}":
            decl = " ".join(stmt.split())
            while (spec := _ACCESS.match(decl)) is not None:
                access, decl = spec.group(1), decl[spec.end() :]
            if access == "public" and "(" in decl and not _NOT_A_FUNCTION.match(decl):
                head, rest = decl[: decl.index("(")], decl[decl.index("(") :]
                close, level = 0, 0
                for close, ch in enumerate(rest):
                    level += (ch == "(") - (ch == ")")
                    if level == 0:
                        break
                tail = rest[close + 1 :]
                name = head.split()[-1].lstrip("&*~") if head.split() else ""
                if (
                    name
                    and "=" not in head
                    and name != class_name
                    and not name.startswith("operator")
                    and not re.match(r"\s*const\b", tail)
                    and not re.match(r"(static|constexpr\s+static)\b", decl)
                ):
                    names.append(name)
            stmt = ""
        elif depth == 1:
            stmt += c
        depth += (c == "{") - (c == "}")
    return sorted(set(names))


def function_bodies(source: str) -> dict[str, list[str]]:
    """Returns the bodies of the functions defined at namespace scope, keyed by unqualified name."""
    text = _blank_comments_and_strings(source)
    bodies: dict[str, list[str]] = {}
    signature = re.compile(
        r"([A-Za-z_]\w*)\s*\((?:[^()]|\([^()]*\))*\)\s*(?:const\s*)?(?:noexcept\s*)?(?:->[^{]*)?(?::[^{]*)?$"
    )

    def walk(start: int, end: int) -> None:
        head_start, i = start, start
        while i < end:
            c = text[i]
            if c in ";}":
                head_start, i = i + 1, i + 1
                continue
            if c != "{":
                i += 1
                continue
            close, depth = i + 1, 1
            while depth and close < end:
                depth += (text[close] == "{") - (text[close] == "}")
                close += 1
            head = " ".join(text[head_start:i].split())
            if re.search(r"\bnamespace\b|\bextern\s*\"", head):
                walk(i + 1, close - 1)
            elif (sig := signature.search(head)) is not None and "=" not in head.split("(")[0]:
                bodies.setdefault(sig.group(1), []).append(text[i:close])
            head_start = i = close

    walk(0, len(text))
    return bodies


def reference_epoch_violations(
    header: str,
    sources: dict[str, str],
    moves: dict[str, str],
    keeps: dict[str, str],
) -> list[str]:
    """Checks every public `Workbook` mutator against the two tables over `{relative path: text}`."""
    calls: dict[str, set[str]] = {}
    for text in sources.values():
        for name, bodies in function_bodies(text).items():
            calls.setdefault(name, set()).update(re.findall(r"\b([A-Za-z_]\w*)\s*\(", "".join(bodies)))
    reaching = set(REFERENCE_EPOCH_ROOTS)
    grew = True
    while grew:
        grew = False
        for name, callees in calls.items():
            if name not in reaching and callees & reaching:
                reaching.add(name)
                grew = True
    kept = {name for names in keeps.values() for name in names.split()}
    problems: list[str] = []
    members = public_mutators(header, "Workbook")
    for name in members:
        if name in REFERENCE_EPOCH_ROOTS:
            continue
        if name in moves and name in kept:
            problems.append(f"{name}: listed as both moving and keeping references")
        elif name in moves and name not in reaching:
            problems.append(f"{name}: moves references but reaches neither the shared rewrite nor the epoch")
        elif name in kept and name in reaching:
            problems.append(f"{name}: listed as keeping references but reaches the reference epoch")
        elif name not in moves and name not in kept:
            problems.append(f"{name}: unclassified public mutator")
    problems += [f"{name}: listed but not a public mutator" for name in sorted((set(moves) | kept) - set(members))]
    return problems


def check_reference_epoch() -> bool:
    sources = {
        str(path.relative_to(SRC_ROOT)): path.read_text(encoding="utf-8") for path in sorted(SRC_ROOT.glob("*.cpp"))
    }
    header = (SRC_ROOT / "workbook.h").read_text(encoding="utf-8")
    return _report(
        "reference-epoch",
        reference_epoch_violations(header, sources, REFERENCE_EPOCH_MOVES, REFERENCE_EPOCH_KEEPS),
        "Classify the member in REFERENCE_EPOCH_MOVES or REFERENCE_EPOCH_KEEPS in\n"
        f"{Path(__file__).resolve().relative_to(REPO_ROOT)}; a member that moves references reaches\n"
        "`rewrite_sheet_metadata_formulas` or calls `bump_reference_epoch`.",
    )


CHECKS = {
    "array-alloc": check_array_alloc,
    "xml-passthrough": check_xml_passthrough,
    "target-mode": check_target_mode,
    "layers": check_layers,
    "limit-origin": check_limit_origin,
    "elementary-math": check_elementary_math,
    "number-parse": check_number_parse,
    "integer-parse": check_integer_parse,
    "boolean-parse": check_boolean_parse,
    "sort-owner": check_sort_owner,
    "sheet-lock": check_sheet_lock,
    "reference-epoch": check_reference_epoch,
}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("check", nargs="?", default="all", choices=[*CHECKS, "all"])
    args = parser.parse_args()

    selected = CHECKS.values() if args.check == "all" else [CHECKS[args.check]]
    return 0 if all([fn() for fn in selected]) else 1


if __name__ == "__main__":
    sys.exit(main())
