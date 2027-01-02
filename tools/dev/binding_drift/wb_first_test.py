#!/usr/bin/env python3
"""Fixture tests for the wb-first check.

Run from the repo root: `python3 -m tools.dev.binding_drift.wb_first_test`.
"""

from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Dict

from tools.dev.binding_drift.wb_first import check_wb_first

HELPERS = """
fm_status_t null_argument();
fm_status_t null_argument(const char* what) { return 1; }

fm_status_t check_wb_pointers(const fm_workbook_t* wb, std::initializer_list<const void*> args) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  for (const void* arg : args) {
    if (arg == nullptr) {
      return null_argument();
    }
  }
  return 0;
}

fm_status_t check_wb_args(const fm_workbook_t* wb, std::initializer_list<NamedArgument> args) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  for (const NamedArgument& arg : args) {
    if (arg.pointer == nullptr) {
      return null_argument(arg.name);
    }
  }
  return 0;
}

fm_status_t check_sheet(const fm_workbook_t* wb, size_t sheet_index) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  return 0;
}

fm_status_t check_finite(double value, const char* field) { return 0; }

fm_status_t combined_reader(const fm_workbook_t* book, int32_t* out) {
  if (book == nullptr || out == nullptr) {
    return null_argument();
  }
  return 0;
}

fm_status_t entry_pointer(const void* required) {
  if (required == nullptr) {
    return null_argument();
  }
  return 0;
}
"""

ENTRY = 'extern "C" fm_status_t fm_sheet_probe(const fm_workbook_t* wb, size_t sheet_index, int32_t* out) {\n%s  return 0;\n}\n'

WB_GUARD = "  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {\n    return rc;\n  }\n"


def run(body: str, files: Dict[str, str] = None) -> list:
    with TemporaryDirectory() as tmp:
        parts = Path(tmp) / "parts"
        parts.mkdir()
        (Path(tmp) / "generated").mkdir()
        (parts / "common.cpp").write_text(HELPERS, encoding="utf-8")
        (parts / "a.cpp").write_text(ENTRY % body, encoding="utf-8")
        for name, text in (files or {}).items():
            (parts / name).write_text(text, encoding="utf-8")
        return check_wb_first(Path(tmp))


class WbFirstTest(unittest.TestCase):
    def test_shared_guard_passes(self) -> None:
        self.assertEqual(run(WB_GUARD), [])

    def test_named_solo_guard_passes(self) -> None:
        body = '  if (wb == nullptr) {\n    return null_argument("wb");\n  }\n'
        body += "  if (out == nullptr) {\n    return null_argument();\n  }\n"
        self.assertEqual(run(body), [])

    def test_helper_that_names_wb_passes(self) -> None:
        body = "  if (auto rc = check_sheet(wb, sheet_index); rc != 0) {\n    return rc;\n  }\n"
        self.assertEqual(run(body), [])

    def test_combined_guard_fails(self) -> None:
        problems = run("  if (wb == nullptr || out == nullptr) {\n    return null_argument();\n  }\n")
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_sheet_probe", problems[0])
        self.assertIn("wb==nullptr||out==nullptr", problems[0])

    def test_wb_refused_with_the_general_text_fails(self) -> None:
        problems = run("  if (wb == nullptr) {\n    return null_argument();\n  }\n")
        self.assertEqual(len(problems), 1)
        self.assertIn("not by name", problems[0])

    def test_pointer_before_wb_fails(self) -> None:
        body = '  if (out == nullptr) {\n    return null_argument("out");\n  }\n' + WB_GUARD
        problems = run(body)
        self.assertEqual(len(problems), 1)
        self.assertIn("out==nullptr", problems[0])

    def test_conditional_pointer_refusal_before_wb_fails(self) -> None:
        body = "  if (out == nullptr && sheet_index > 0U) {\n    return null_argument();\n  }\n" + WB_GUARD
        self.assertEqual(len(run(body)), 1)

    def test_helper_is_read_with_its_own_parameter_name(self) -> None:
        problems = run("  if (auto rc = combined_reader(wb, out); rc != 0) {\n    return rc;\n  }\n")
        self.assertEqual(len(problems), 1)
        self.assertIn("calls combined_reader", problems[0])
        self.assertIn("book==nullptr||out==nullptr", problems[0])

    def test_helper_without_wb_that_refuses_fails(self) -> None:
        body = "  if (auto rc = entry_pointer(out); rc != 0) {\n    return rc;\n  }\n" + WB_GUARD
        problems = run(body)
        self.assertEqual(len(problems), 1)
        self.assertIn("calls entry_pointer", problems[0])

    def test_value_check_and_guarded_reset_before_wb_pass(self) -> None:
        body = '  if (auto rc = check_finite(1.0, "value"); rc != 0) {\n    return rc;\n  }\n'
        body += "  if (out != nullptr) {\n    *out = 0;\n  }\n" + WB_GUARD
        self.assertEqual(run(body), [])

    def test_record_reset_and_refusal_stored_in_an_out_pass(self) -> None:
        body = "  if (out != nullptr) {\n    *out = fm_cell_rect_t{};\n  }\n" + WB_GUARD
        self.assertEqual(run(body), [])
        helper = (
            "const void* lookup(const fm_workbook_t* book, fm_status_t* out_status) {\n"
            '  if (book == nullptr) {\n    *out_status = null_argument("wb");\n    return nullptr;\n  }\n'
            "  return book;\n}\n"
        )
        body = "  fm_status_t status = 0;\n  if (lookup(wb, &status) == nullptr) {\n    return status;\n  }\n"
        self.assertEqual(run(body, {"b.cpp": helper}), [])

    def test_unguarded_reset_before_wb_fails(self) -> None:
        problems = run("  *out = 0;\n" + WB_GUARD)
        self.assertEqual(len(problems), 1)
        self.assertIn("writes through `out`", problems[0])

    def test_guarded_computed_write_before_wb_fails(self) -> None:
        problems = run("  if (out != nullptr) {\n    *out = sheet_index;\n  }\n" + WB_GUARD)
        self.assertEqual(len(problems), 1)
        self.assertIn("outside an `if (out != nullptr)` reset", problems[0])

    def test_entry_without_any_refusal_passes(self) -> None:
        destroy = (
            'extern "C" void fm_workbook_destroy(fm_workbook_t* wb) {\n  if (wb == nullptr) {\n    return;\n  }\n}\n'
        )
        self.assertEqual(run(WB_GUARD, {"b.cpp": destroy}), [])

    def test_comment_and_string_text_is_not_a_refusal(self) -> None:
        body = '  // if (out == nullptr) { return null_argument(); }\n  const char* s = "null_argument()";\n'
        self.assertEqual(run(body + WB_GUARD), [])

    def test_guard_argument_reaching_through_a_pointer_fails(self) -> None:
        body = "  if (auto rc = check_wb_pointers(wb, {out, out->x}); rc != 0) {\n    return rc;\n  }\n"
        problems = run(body)
        self.assertEqual(len(problems), 1)
        self.assertIn("out->x", problems[0])

    def test_named_guard_passes_and_its_pointers_are_checked(self) -> None:
        guard = '  if (auto rc = check_wb_args(wb, {{out, "out"}%s}); rc != 0) {\n    return rc;\n  }\n'
        self.assertEqual(run(guard % ""), [])
        problems = run(guard % ', {out->x, "out->x"}')
        self.assertEqual(len(problems), 1)
        self.assertIn("passes `out->x` to check_wb_args", problems[0])

    def test_unbraced_writes_before_wb_are_seen(self) -> None:
        self.assertEqual(run("  if (out != nullptr) *out = 0;\n" + WB_GUARD), [])
        for body in ("  if (sheet_index == 0) *out = 1;\n", "  if (sheet_index == 0) {\n  } else *out = 1;\n"):
            problems = run(body + WB_GUARD)
            self.assertEqual(len(problems), 1, body)
            self.assertIn("writes through `out`", problems[0])

    def test_compound_and_subscript_writes_before_wb_fail(self) -> None:
        for write in ("*out += 1;", "*out |= 1;", "out[0] = 0;"):
            problems = run(f"  if (out != nullptr) {{\n    {write}\n  }}\n" + WB_GUARD)
            self.assertEqual(len(problems), 1, write)
            self.assertIn("writes through `out`", problems[0])


if __name__ == "__main__":
    unittest.main()
