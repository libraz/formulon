#!/usr/bin/env python3
"""Fixture tests for the reader-lifetime check.

Run from the repo root: `python3 -m tools.dev.binding_drift.reader_lifetime_test`.
"""

from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from tools.dev.binding_drift.reader_lifetime import check_file, check_reader_lifetime

SCOPED = """Napi::Value Workbook::SetChartPoint(const Napi::CallbackInfo& info) {
  fm_chart_point_patch_t patch = FM_STRUCT_INIT(fm_chart_point_patch_t);
  if (!info[5].IsNull()) {
    CheckedSpecReader reader(env);
    ReadPointPatch(reader, spec, patch);
    if (!reader.ok()) {
      return env.Undefined();
    }
  }
  return ValueOrThrow(env,
                      fm_sheet_update_chart_point(handle_, ArgU32(info, 0),
                                                  &patch),
                      env.Undefined());
}
"""

HOISTED = """Napi::Value Workbook::SetChartPoint(const Napi::CallbackInfo& info) {
  fm_chart_point_patch_t patch = FM_STRUCT_INIT(fm_chart_point_patch_t);
  CheckedSpecReader reader(env);
  if (!info[5].IsNull()) {
    ReadPointPatch(reader, spec, patch);
  }
  return ValueOrThrow(env, fm_sheet_update_chart_point(handle_, &patch), env.Undefined());
}
"""

SCALARS = """Napi::Value Workbook::SetChartType(const Napi::CallbackInfo& info) {
  int32_t grouping = 0;
  if (!IsNullish(info[4])) {
    CheckedSpecReader reader(env);
    grouping = reader.I32(options, "grouping", 0);
  }
  return ValueOrThrow(env, fm_sheet_set_chart_type(handle_, grouping), env.Undefined());
}
"""

INNER_RECORD = """Napi::Value Workbook::SetSheetTabColor(const Napi::CallbackInfo& info) {
  return StatusCall(info, [&](fm_workbook_t* handle) {
    if (info[1].IsNull()) {
      return fm_sheet_set_tab_color(handle, sheet, nullptr);
    }
    CheckedSpecReader reader(info.Env());
    const fm_color_t color = ReadColorSpec(reader, info[1], "color");
    return fm_sheet_set_tab_color(handle, sheet, &color);
  });
}
"""


class ReaderLifetimeTest(unittest.TestCase):
    def run_on(self, text: str):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "fixture.cc"
            path.write_text(text, encoding="utf-8")
            return check_file(path)

    def test_reader_scoped_narrower_than_the_call_is_flagged(self):
        problems = self.run_on(SCOPED)
        self.assertEqual(len(problems), 1)
        self.assertIn(":4: `reader`", problems[0])
        self.assertIn("`patch`", problems[0])

    def test_reader_at_function_scope_passes(self):
        self.assertEqual(self.run_on(HOISTED), [])

    def test_values_copied_out_of_the_reader_pass(self):
        self.assertEqual(self.run_on(SCALARS), [])

    def test_record_declared_and_consumed_inside_the_block_passes(self):
        self.assertEqual(self.run_on(INNER_RECORD), [])

    def test_tree_passes(self):
        self.assertEqual(check_reader_lifetime(), [])


if __name__ == "__main__":
    unittest.main()
