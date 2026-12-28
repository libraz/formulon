#!/usr/bin/env python3
"""Tests for tools/dev/binding_drift/refusal_paths.py.

Run from the repo root: `python3 -m tools.dev.binding_drift.refusal_paths_test`.
"""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[3]))
from tools.dev.binding_drift.refusal_paths import Bindings, check_refusal_paths  # noqa: E402

HEADER = """
typedef struct {
  double size_pt;
} fm_font_t;
typedef struct {
  fm_patch_op_t pattern_op;
  int pattern;
} fm_fill_patch_t;
typedef struct {
  fm_fill_patch_t fill;
} fm_cell_format_patch_t;
FM_API fm_status_t fm_add(fm_workbook_t* wb, const fm_font_t* record);
FM_API fm_status_t fm_update(fm_workbook_t* wb, const fm_cell_format_patch_t* patch);
"""

HELPERS = """
fm_status_t check_size(double size_pt, const std::string& path) {
  return invalid_argument((member_path(path, "size_pt") + " must be in 1..409").c_str());
}
"""


TINT = "fm_status_t check_color_tint(const fm_color_t& color, const std::string& path) {\n}\n"
READER = "class PatchReader {\n public:\n  void fail(const char* name, const char* why) {\n  }\n};\n"


def patch_entry(name: str) -> str:
    return (
        'extern "C" fm_status_t fm_update(fm_workbook_t* wb, const fm_cell_format_patch_t* patch) {\n'
        "  PatchReader r;\n"
        f'  r.fail("{name}", "must be finite");\n'
        "}\n"
    )


def run(body: str, exceptions: dict = None, bindings: Bindings = None) -> list:
    with tempfile.TemporaryDirectory() as tmp:
        parts = Path(tmp) / "parts"
        parts.mkdir()
        (parts / "sample.cpp").write_text(HELPERS + body, encoding="utf-8")
        return check_refusal_paths(Path(tmp), HEADER, exceptions or {}, bindings)


def entry(statement: str) -> str:
    return f'extern "C" fm_status_t fm_add(fm_workbook_t* wb, const fm_font_t* record) {{\n  return {statement};\n}}\n'


class RefusalPathsTest(unittest.TestCase):
    def test_bare_literal_in_a_helper_fails(self) -> None:
        problems = run(
            'fm_status_t prepare(const fm_font_t& font) {\n  return check_size(font.size_pt, "record");\n}\n'
        )
        self.assertEqual(len(problems), 1)
        self.assertIn("`record` must be built from", problems[0])

    def test_bare_sentence_in_a_helper_fails(self) -> None:
        problems = run(
            'fm_status_t prepare(const fm_font_t& font) {\n  return invalid_argument("size_pt must be finite");\n}\n'
        )
        self.assertEqual(len(problems), 1)

    def test_path_built_field_passes(self) -> None:
        self.assertEqual(
            run(
                "fm_status_t prepare(const fm_font_t& font, const std::string& path) {\n"
                '  return check_size(font.size_pt, member_path(path, "size_pt"));\n'
                "}\n"
            ),
            [],
        )

    def test_entry_literal_rooted_at_a_parameter_passes(self) -> None:
        self.assertEqual(run(entry('check_size(record->size_pt, "record")')), [])

    def test_entry_literal_rooted_at_a_non_parameter_fails(self) -> None:
        problems = run(entry('null_field("size_pt")') + "fm_status_t null_field(const std::string& field) {\n}\n")
        self.assertEqual(len(problems), 1)
        self.assertIn("a parameter of the entry", problems[0])

    def test_patch_validator_rooted_at_its_member_passes(self) -> None:
        body = (
            "fm_status_t validate_fill(const fm_fill_patch_t& p) {\n"
            '  return check_patch_ops({{p.pattern_op, "%s", false}});\n'
            "}\n"
        )
        self.assertEqual(run(body % "fill.pattern"), [])
        self.assertEqual(len(run(body % "pattern")), 1)

    def test_unknown_member_fails(self) -> None:
        problems = run(entry('check_size(record->size_pt, "record.sizept")'))
        self.assertEqual(len(problems), 1)
        self.assertIn("`sizept` is no C parameter or field", problems[0])

    def test_binding_root_sets_match_the_rooted_refusals(self) -> None:
        body = entry('check_size(record->size_pt, "record")')
        hidden = {"fm_add": [{"font"}]}
        self.assertEqual(run(body, bindings=Bindings({"record"}, {"record"}, hidden)), [])
        self.assertEqual(run(body, bindings=Bindings(set(), set(), {"fm_add": [{"record"}]})), [])
        problems = run(body, bindings=Bindings(set(), {"record", "spec"}, hidden))
        self.assertEqual(len(problems), 3)
        self.assertIn("C_RECORD_ROOTS differs from the refusals: missing ['record'], extra []", problems[0])
        self.assertIn("missing [], extra ['spec']", problems[1])
        self.assertIn("differs from C_RECORD_ROOTS: missing [], extra ['record', 'spec']", problems[2])

    def test_field_context_is_rooted_like_a_text(self) -> None:
        body = (
            'fm_status_t prepare(const fm_font_t& font) {\n  return check_utf8(font.name, "field=record.size_pt");\n}\n'
        )
        self.assertEqual(len(run(body)), 1)

    def test_bare_color_path_in_an_entry_fails(self) -> None:
        problems = run(TINT + entry('check_color_tint(record->color, "size_pt")'))
        self.assertEqual(len(problems), 1)

    def test_rooted_color_path_in_an_entry_passes(self) -> None:
        self.assertEqual(run(TINT + entry('check_color_tint(record->color, "record.size_pt")')), [])

    def test_misrooted_reader_name_fails(self) -> None:
        problems = run(READER + patch_entry("pattern"))
        self.assertEqual(len(problems), 1)
        self.assertIn("a member of the record the reader reads", problems[0])

    def test_patch_member_reader_name_passes(self) -> None:
        self.assertEqual(run(READER + patch_entry("fill.pattern_op")), [])

    def test_exception_excuses_and_goes_stale(self) -> None:
        body = 'fm_status_t prepare(const fm_font_t& font) {\n  return check_size(font.size_pt, "record");\n}\n'
        self.assertEqual(run(body, {"prepare": "names the argument"}), [])
        self.assertEqual(len(run("", {"prepare": "names the argument"})), 1)


if __name__ == "__main__":
    unittest.main()
