#!/usr/bin/env python3
"""Fixture tests for the field-paths check.

Run from the repo root: `python3 -m tools.dev.binding_drift.field_paths_test`.
"""

from __future__ import annotations

import unittest

from tools.dev.binding_drift.field_paths import check_field_paths, check_text

UNPARENTED = """fm_chart_title_t read_title(JsNarrowNumericReader& r, Arena& arena, const val& v, const char* field) {
  fm_chart_title_t t{};
  if (js_is_object_type(v)) {
    t.kind = r.required_i32(v, "kind", binding::field_path(field, "kind").c_str());
    arena.push_back(r.string(v, "text", "text"));
    t.text = arena.back().c_str();
    arena.push_back(r.string(v, "formula", "formula"));
    t.formula = arena.back().c_str();
  }
  return t;
}
"""

PARENTED = """fm_chart_title_t read_title(JsNarrowNumericReader& r, Arena& arena, const val& v, const char* field) {
  fm_chart_title_t t{};
  if (js_is_object_type(v)) {
    t.kind = r.required_i32(v, "kind", binding::field_path(field, "kind").c_str());
    arena.push_back(r.string(v, "text", binding::field_path(field, "text").c_str()));
    t.text = arena.back().c_str();
  }
  return t;
}
"""

DEFAULT_THEN_LITERAL = """fm_chart_data_source_spec_t read_source(JsNarrowNumericReader& r, const val& v, const char* field) {
  fm_chart_data_source_spec_t spec{};
  spec.kind = r.i32(v, "kind", FM_CHART_SOURCE_KIND_NONE, "kind");
  return spec;
}
"""

TOP_LEVEL = """uint32_t JsWorkbook::insertChart(uint32_t sheet, val options) {
  JsNarrowNumericReader reader("Sheet.addChart");
  fm_chart_spec_t opts = FM_STRUCT_INIT(fm_chart_spec_t);
  opts.type = reader.required_i32(options, "type", "input.type");
  return 0U;
}
"""


class FieldPathsTest(unittest.TestCase):
    def test_a_bare_literal_path_under_a_record_path_is_flagged(self):
        problems = check_text("fixture.cpp", UNPARENTED)
        self.assertEqual(len(problems), 2)
        self.assertIn('read_title reads "text" with the message path "text"', problems[0])
        self.assertIn('read_title reads "formula" with the message path "formula"', problems[1])

    def test_a_literal_after_a_default_argument_is_flagged(self):
        problems = check_text("fixture.cpp", DEFAULT_THEN_LITERAL)
        self.assertEqual(len(problems), 1)
        self.assertIn('reads "kind" with the message path "kind"', problems[0])

    def test_a_path_derived_from_the_parameter_passes(self):
        self.assertEqual(check_text("fixture.cpp", PARENTED), [])

    def test_a_function_without_a_path_parameter_may_name_its_paths(self):
        self.assertEqual(check_text("fixture.cpp", TOP_LEVEL), [])

    def test_tree_passes(self):
        self.assertEqual(check_field_paths(), [])


if __name__ == "__main__":
    unittest.main()
