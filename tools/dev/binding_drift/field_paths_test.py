#!/usr/bin/env python3
"""Fixture tests for the field-paths check.

Run from the repo root: `python3 -m tools.dev.binding_drift.field_paths_test`.
"""

from __future__ import annotations

import unittest

from tools.dev.binding_drift.field_paths import Index, check_field_paths, check_text

# The reader declarations the fixtures call, as `src/wasm/parts/embind_common.h` declares them, so each
# fixture is checked against these alone rather than against the live tree.
READERS = """class JsNarrowNumericReader {
 public:
  int32_t i32(const val& owner, const char* key, int32_t dflt, const char* field = nullptr);
  int32_t required_i32(const val& owner, const char* key, const char* field);
  double number(const val& owner, const char* key, double dflt, const char* field = nullptr);
  std::string string(const val& owner, const char* key, const char* field = nullptr);
  bool require_array(const val& value, const char* field);
  void fail_required(const char* field);
  uint32_t length(const val& array, const char* field = nullptr);
};
fm_color_t js_pull_color_spec(const val& v, const char* key, JsNarrowNumericReader* reader,
                              std::string_view parent, bool kind_required);
void js_patch_int(JsNarrowNumericReader& reader, const val& owner, const char* key, const char* field,
                  bool nullable, fm_patch_op_t* op, int32_t* value);
"""


def check(text: str):
    return check_text("fixture.cpp", text, Index({"readers.h": READERS, "fixture.cpp": text}))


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
  spec.formula = r.string(v, "formula", binding::field_path(field, "formula").c_str());
  return spec;
}
"""

OTHER_NAME = """void read_axis(JsNarrowNumericReader& r, const val& v, std::string_view prefix, fm_axis_t* out) {
  out->min = r.number(v, "min", 0.0, binding::field_path(prefix, "min").c_str());
  out->max = r.number(v, "max", 0.0, "max");
}
"""

FREE_FUNCTION = """fm_fill_t read_fill(JsNarrowNumericReader& reader, const val& record, const std::string& owner_path) {
  fm_fill_t out{};
  out.pattern = reader.i32(record, "pattern", 0, (owner_path + ".pattern").c_str());
  out.foreground = js_pull_color_spec(record, "foreground", &reader, "fill", true);
  js_patch_int(reader, record, "angle", "angle", true, &out.angle_op, &out.angle);
  return out;
}
"""

CALLEE_BY_BODY = """void refuse_point(JsNarrowNumericReader& r, const char* at) {
  r.fail_required(binding::field_path(at, "x").c_str());
}

void read_points(JsNarrowNumericReader& r, const val& v, const char* label) {
  r.require_array(v, label);
  refuse_point(r, "points");
}
"""

TEMPLATE_PARAMETER = """void refuse_span(JsNarrowNumericReader& r, const std::pair<int, int>& at, const char* field);

void read_spans(JsNarrowNumericReader& r, const val& v, const char* label) {
  r.require_array(v, label);
  refuse_span(r, {0, 1}, "spans");
}
"""

STRING_FORMS = """void refuse_at(JsNarrowNumericReader& r, int shift = 1 << 3, const char* const field = nullptr);

void read_range(JsNarrowNumericReader& r, const val& v, const std::string_view& parent) {
  r.number(v, "low", 0.0, binding::field_path(parent, "low").c_str());
  refuse_at(r, 8, "high");
}
"""

OPERATION_NAME = """void set_order(const val& indices, const char* label) {
  JsNarrowNumericReader reader(label);
  const uint32_t length = reader.length(indices, "indices");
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
        problems = check(UNPARENTED)
        self.assertEqual(len(problems), 2)
        self.assertIn('read_title reads "text" with the message path "text"', problems[0])
        self.assertIn('read_title reads "formula" with the message path "formula"', problems[1])

    def test_a_literal_after_a_default_argument_is_flagged(self):
        problems = check(DEFAULT_THEN_LITERAL)
        self.assertEqual(len(problems), 1)
        self.assertIn('reads "kind" with the message path "kind"', problems[0])

    def test_a_parent_path_of_another_name_is_read_from_the_body(self):
        problems = check(OTHER_NAME)
        self.assertEqual(len(problems), 1)
        self.assertIn('read_axis reads "max" with the message path "max"; derive it from `prefix`', problems[0])

    def test_a_free_function_reader_is_checked_at_its_declared_label(self):
        problems = check(FREE_FUNCTION)
        self.assertEqual(len(problems), 2)
        self.assertIn('read_fill reads "foreground" with the message path "fill"', problems[0])
        self.assertIn('read_fill reads "angle" with the message path "angle"', problems[1])

    def test_a_callee_label_parameter_is_read_from_its_body(self):
        problems = check(CALLEE_BY_BODY)
        self.assertEqual(len(problems), 1)
        self.assertIn('read_points passes refuse_point the message path "points"; derive it from `label`', problems[0])

    def test_a_template_parameter_keeps_its_commas(self):
        problems = check(TEMPLATE_PARAMETER)
        self.assertEqual(len(problems), 1)
        self.assertIn('read_spans passes refuse_span the message path "spans"; derive it from `label`', problems[0])

    def test_a_string_view_reference_parent_and_a_const_pointer_label_are_read(self):
        problems = check(STRING_FORMS)
        self.assertEqual(len(problems), 1)
        self.assertIn('read_range passes refuse_at the message path "high"; derive it from `parent`', problems[0])

    def test_a_string_parameter_naming_the_operation_is_no_parent(self):
        self.assertEqual(check(OPERATION_NAME), [])

    def test_a_path_derived_from_the_parameter_passes(self):
        self.assertEqual(check(PARENTED), [])

    def test_a_function_without_a_path_parameter_may_name_its_paths(self):
        self.assertEqual(check(TOP_LEVEL), [])

    def test_tree_passes(self):
        self.assertEqual(check_field_paths(), [])


if __name__ == "__main__":
    unittest.main()
