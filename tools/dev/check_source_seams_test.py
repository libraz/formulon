#!/usr/bin/env python3
"""Fixture tests for the `limit-origin`, `integer-parse`, `sort-owner`, `sheet-lock` and `reference-epoch` checks of
check_source_seams."""

from __future__ import annotations

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from tools.dev.check_source_seams import (
    REPO_ROOT,
    integer_parse_violations,
    limit_origin_violations,
    reference_epoch_violations,
    sheet_lock_violations,
    sort_owner_violations,
)


def run(text: str, name: str = "src/x.cpp") -> list[str]:
    return limit_origin_violations({name: text})


class LimitOriginTest(unittest.TestCase):
    def test_engine_with_resource_limit_passes(self) -> None:
        src = (
            "// @limit: engine\n"
            "constexpr unsigned kMaxThings = 10;\n"
            "int f(unsigned n) {\n"
            "  if (n > kMaxThings) {\n"
            '    return make_error(FormulonErrorCode::kSecurityResourceLimit, "x");\n'
            "  }\n"
            "}\n"
        )
        self.assertEqual(run(src), [])

    def test_trailing_tag_and_static_member_pass(self) -> None:
        src = (
            "constexpr int kMaxA = 1;  // @limit: internal\n"
            "struct S {\n  static constexpr int kMaxB = 2;  // @limit: format\n};\n"
        )
        self.assertEqual(run(src), [])

    def test_function_local_and_enum_not_definitions(self) -> None:
        src = "void f() {\n  constexpr int kMaxLocal = 3;\n}\nenum E { kMaxEnum = 4 };\n"
        self.assertEqual(run(src), [])

    def test_missing_tag(self) -> None:
        hits = run("constexpr int kMaxThings = 10;\n")
        self.assertEqual(len(hits), 1)
        self.assertIn("kMaxThings has no `@limit:` tag", hits[0])

    def test_bad_tag_value(self) -> None:
        hits = run("// @limit: soft\nconstexpr int kMaxThings = 10;\n")
        self.assertEqual(len(hits), 1)
        self.assertIn("unknown `@limit: soft`", hits[0])

    def test_engine_followed_by_invalid_argument(self) -> None:
        src = (
            "// @limit: engine\nconstexpr unsigned kMaxThings = 10;\n"
            "int f(unsigned n) {\n  if (n >= kMaxThings) {\n"
            '    return make_error(FormulonErrorCode::kInvalidArgument, "x");\n  }\n}\n'
        )
        hits = run(src)
        self.assertEqual(len(hits), 1)
        self.assertIn("refusal other than kSecurityResourceLimit", hits[0])

    def test_engine_followed_by_c_api_helper(self) -> None:
        src = (
            "// @limit: engine\nconstexpr unsigned kMaxThings = 10;\n"
            'int f(unsigned n) {\n  if (kMaxThings < n) {\n    return invalid_argument("x");\n  }\n}\n'
        )
        self.assertEqual(len(run(src)), 1)

    def test_engine_helper_naming_resource_limit_passes(self) -> None:
        src = (
            "// @limit: engine\nconstexpr unsigned kMaxThings = 10;\n"
            "int f(unsigned n) {\n  if (n > kMaxThings) {\n"
            '    return set_binding_error(FM_STATUS_SECURITY_RESOURCE_LIMIT, "x");\n  }\n}\n'
        )
        self.assertEqual(run(src), [])

    def test_engine_clamp(self) -> None:
        src = (
            "// @limit: engine\nconstexpr unsigned kMaxThings = 10;\n"
            "unsigned g(unsigned n) { return std::min(n, kMaxThings); }\n"
        )
        hits = run(src)
        self.assertEqual(len(hits), 1)
        self.assertIn("clamps", hits[0])

    def test_engine_resize_clamp(self) -> None:
        src = "// @limit: engine\nconstexpr unsigned kMaxThings = 10;\nvoid g(V& v) { v.resize(kMaxThings); }\n"
        self.assertEqual(len(run(src)), 1)

    def test_engine_budget_third_argument(self) -> None:
        head = "// @limit: engine\nconstexpr unsigned kMaxThings = 10;\n"
        bad = head + 'void g() { ResourceBudget b(kMaxThings, "things", code); }\n'
        good = head + 'void g() { ResourceBudget b(kMaxThings, "things"); }\n'
        hits = run(bad)
        self.assertEqual(len(hits), 1)
        self.assertIn("third argument", hits[0])
        self.assertEqual(run(good), [])

    def test_excel_followed_by_resource_limit(self) -> None:
        src = (
            "// @limit: excel\nconstexpr unsigned kMaxCols = 10;\n"
            "int f(unsigned n) {\n  if (n > kMaxCols) {\n"
            '    return make_error(FormulonErrorCode::kSecurityResourceLimit, "x");\n  }\n}\n'
        )
        hits = run(src)
        self.assertEqual(len(hits), 1)
        self.assertIn("(excel) is followed by kSecurityResourceLimit", hits[0])

    def test_excel_with_invalid_argument_passes(self) -> None:
        src = (
            "// @limit: excel\nconstexpr unsigned kMaxCols = 10;\n"
            "int f(unsigned n) {\n  if (n > kMaxCols) {\n"
            '    return make_error(FormulonErrorCode::kInvalidArgument, "x");\n  }\n}\n'
        )
        self.assertEqual(run(src), [])

    def test_use_in_comment_ignored(self) -> None:
        src = '// @limit: engine\nconstexpr unsigned kMaxThings = 10;\n// if (n > kMaxThings) invalid("x");\n'
        self.assertEqual(run(src), [])

    def test_tag_scoped_to_defining_file(self) -> None:
        sources = {
            "src/a.cpp": "// @limit: engine\nconstexpr int kMaxN = 1;\n",
            "src/b.cpp": "// @limit: excel\nconstexpr int kMaxN = 2;\nbool f(int n) { return n > kMaxN; }\n",
        }
        self.assertEqual(limit_origin_violations(sources), [])

    def test_js_facade(self) -> None:
        head = "// @limit: engine\nconst MAX_VALUES_CELLS = 4194304;\n"
        bad = head + "if (n > MAX_VALUES_CELLS) {\n  throw new FormulonError(StatusCode.InvalidArgument, 'x');\n}\n"
        good = (
            head + "if (n > MAX_VALUES_CELLS) {\n  throw new FormulonError(StatusCode.SecurityResourceLimit, 'x');\n}\n"
        )
        self.assertEqual(len(run(bad, "packages/npm/common.mjs")), 1)
        self.assertEqual(run(good, "packages/npm/common.mjs"), [])
        self.assertEqual(len(run("const MAX_VALUES_CELLS = 1;\n", "packages/npm/common.mjs")), 1)

    def test_python_facade(self) -> None:
        head = "# @limit: engine\n_GET_VALUES_CELL_CAP = 1 << 22\n"
        bad = head + "if n > _GET_VALUES_CELL_CAP:\n    raise FormulonError(StatusCode.INVALID_ARGUMENT, 'x')\n"
        good = head + "if n > _GET_VALUES_CELL_CAP:\n    raise FormulonError(StatusCode.SECURITY_RESOURCE_LIMIT, 'x')\n"
        self.assertEqual(len(run(bad, "packages/python/formulon/_sheet.py")), 1)
        self.assertEqual(run(good, "packages/python/formulon/_sheet.py"), [])
        self.assertEqual(len(run("_X_CAP = 1\n", "packages/python/formulon/_sheet.py")), 1)


class IntegerParseTest(unittest.TestCase):
    def test_pugixml_and_libc_parsers_flagged(self) -> None:
        src = 'int a = n.attribute("x").as_uint();\nlong b = std::strtol(s, nullptr, 10);\nint c = atoi(s);\n'
        self.assertEqual(len(integer_parse_violations({"io/x.cpp": src}, {})), 3)

    def test_lexers_comments_and_strings_pass(self) -> None:
        src = (
            'auto a = parse_xml_u32_attr(n.attribute("x"), 0);\n'
            "// as_uint() would skip whitespace\n"
            'const char* m = "strtol(";\n'
            "auto b = parse_chart_i64(raw);\n"
        )
        self.assertEqual(integer_parse_violations({"io/x.cpp": src}, {}), [])

    def test_allowed_site_passes_and_stale_entry_fails(self) -> None:
        src = 'int a = n.attribute("v").as_int(0);\n'
        allowed = {("io/x.cpp", 'attribute("v").as_int('): "why"}
        self.assertEqual(integer_parse_violations({"io/x.cpp": src}, allowed), [])
        self.assertEqual(len(integer_parse_violations({"io/x.cpp": "int a = 0;\n"}, allowed)), 1)
        self.assertEqual(len(integer_parse_violations({"io/y.cpp": src}, allowed)), 2)


class SortOwnerTest(unittest.TestCase):
    def test_private_sorts_flagged(self) -> None:
        src = (
            "std::sort(v.begin(), v.end(), less);\n"
            "std::stable_sort(v.begin(), v.end());\n"
            "std::nth_element(v.begin(), mid, v.end());\n"
            "std::ranges::sort(v);\n"
            "std::partial_sort(v.begin(), mid, v.end());\n"
        )
        self.assertEqual(len(sort_owner_violations({"x.cpp": src}, {})), 5)

    def test_shared_sort_comments_and_strings_pass(self) -> None:
        src = (
            "sort_by_index(keys, key_less);\n"
            "// std::sort would add an introsort\n"
            'const char* m = "std::sort(";\n'
            "std::is_sorted(v.begin(), v.end());\n"
        )
        self.assertEqual(sort_owner_violations({"x.cpp": src}, {}), [])

    def test_allowed_site_passes_and_stale_entry_fails(self) -> None:
        src = "std::sort(xs.begin(), xs.end());\n"
        allowed = {("x.cpp", "std::sort(xs.begin()"): "why"}
        self.assertEqual(sort_owner_violations({"x.cpp": src}, allowed), [])
        self.assertEqual(len(sort_owner_violations({"x.cpp": "int a = 0;\n"}, allowed)), 1)


class SheetLockTest(unittest.TestCase):
    def test_raw_lock_fails_and_helper_passes(self) -> None:
        src = (
            "std::lock_guard<std::mutex> guard(spill_mutex_->mutex);\n"
            "const ReadLock guard(*this);\n"
            "// spill_mutex_ is held by the caller\n"
        )
        self.assertEqual(len(sheet_lock_violations({"sheet.cpp": src}, {})), 1)

    def test_allowed_helper_passes_and_stale_entry_fails(self) -> None:
        allowed = {("sheet.cpp", "spill_mutex_->mutex.lock();"): "why"}
        self.assertEqual(sheet_lock_violations({"sheet.cpp": "  spill_mutex_->mutex.lock();\n"}, allowed), [])
        self.assertEqual(len(sheet_lock_violations({"sheet.cpp": "int a = 0;\n"}, allowed)), 1)


HEADER = """
class Workbook {
 public:
  Workbook();
  // void commented_out(int);
  void rename_sheet(int index, std::string name);
  void move_cells(int from);
  void set_title(std::string title);
  int sheet_count() const;
  static Workbook load(int bytes);
  void bump_reference_epoch() { ++epoch_; }

 private:
  void rename_helper(int index);
  int epoch_ = static_cast<int>(0);
};
"""

SOURCE = """
namespace formulon {
namespace {
void rewrite_names(int index) { rewrite_sheet_metadata_formulas(index); }
}  // namespace
void Workbook::rename_sheet(int index, std::string name) {
  if (index < 0) { return; }
  rename_helper(index);
}
void Workbook::rename_helper(int index) { rewrite_names(index); }
void Workbook::move_cells(int from) { bump_reference_epoch(); }
void Workbook::set_title(std::string title) { title_ = title; }
}  // namespace formulon
"""

MOVES = {"rename_sheet": "rewrites", "move_cells": "bumps"}
KEEPS = {"properties": "set_title"}


def epoch(moves: dict[str, str] = MOVES, keeps: dict[str, str] = KEEPS, source: str = SOURCE) -> list[str]:
    return reference_epoch_violations(HEADER, {"workbook.cpp": source}, moves, keeps)


class ReferenceEpochTest(unittest.TestCase):
    def test_classified_members_pass(self) -> None:
        self.assertEqual(epoch(), [])

    def test_unlisted_member_fails(self) -> None:
        self.assertEqual(epoch(keeps={}), ["set_title: unclassified public mutator"])

    def test_moving_member_that_reaches_nothing_fails(self) -> None:
        source = SOURCE.replace("bump_reference_epoch();", "")
        self.assertEqual(
            epoch(source=source),
            ["move_cells: moves references but reaches neither the shared rewrite nor the epoch"],
        )

    def test_keeping_member_that_reaches_the_epoch_fails(self) -> None:
        source = SOURCE.replace("title_ = title;", "bump_reference_epoch();")
        self.assertEqual(
            epoch(source=source), ["set_title: listed as keeping references but reaches the reference epoch"]
        )

    def test_stale_and_double_entries_fail(self) -> None:
        moves = {**MOVES, "set_title": "x", "removed_member": "x"}
        self.assertEqual(
            epoch(moves=moves),
            [
                "set_title: listed as both moving and keeping references",
                "removed_member: listed but not a public mutator",
            ],
        )

    def test_runs_from_a_symlinked_checkout(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            link = Path(tmp) / "repo"
            link.symlink_to(REPO_ROOT, target_is_directory=True)
            script = link / "tools" / "dev" / "check_source_seams.py"
            result = subprocess.run(
                [sys.executable, str(script), "reference-epoch"], capture_output=True, text=True, check=False
            )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


if __name__ == "__main__":
    unittest.main()
