#!/usr/bin/env python3
"""Fixture tests for the patch-reads check.

Run from the repo root: `python3 -m tools.dev.binding_drift.patch_reads_test`.
"""

from __future__ import annotations

import unittest
from typing import List

from tools.dev.binding_drift.patch_reads import EXCEPTION, check_patch_reads

HEADER = """
typedef struct { fm_patch_op_t x_op; int32_t x; } fm_foo_patch_t;
typedef struct { int32_t x; } fm_foo_spec_t;
"""
BAR = "typedef struct { fm_patch_op_t x_op; int32_t x; } fm_bar_spec_t;\n"
ROW_HEADER = "typedef struct { fm_patch_op_t a_op; int32_t a; } " + EXCEPTION[0] + ";\n"
NODE = "src/node_addon/parts/fixture.cc"
ROW_SOURCES = {
    EXCEPTION[1][0][0]: (
        "Napi::Value Workbook::" + EXCEPTION[1][0][1] + "(const Napi::CallbackInfo& info) {\n"
        "  " + EXCEPTION[0] + ' o{};\n  Probe(reader, spec, "a", true);\n  return env.Undefined();\n}\n'
    ),
    EXCEPTION[1][1][0]: (
        "val JsWorkbook::" + EXCEPTION[1][1][1] + "(val overrides) const {\n"
        "  " + EXCEPTION[0] + ' o{};\n  const val v = reader.value(spec, "a", "a");\n'
        "  if (js_value_present(v)) {\n    o.a_op = FM_PATCH_OP_SET;\n  }\n  return val::undefined();\n}\n"
    ),
}


def run(source: str, header: str = HEADER, path: str = NODE) -> List[str]:
    """Problems of one source, with the exception row kept satisfied so it never shows up."""
    sources = {**ROW_SOURCES, path: source}
    return check_patch_reads(sources, header + ROW_HEADER)


class PatchReadsTest(unittest.TestCase):
    def test_patch_call_on_a_patch_local_is_clean(self) -> None:
        source = (
            "Napi::Value Workbook::UpdateFoo(const Napi::CallbackInfo& info) {\n"
            "  fm_foo_patch_t patch{};\n"
            '  patch.x_op = PatchI32(reader, spec, "x", &patch.x);\n'
            "  return env.Undefined();\n}\n"
        )
        self.assertEqual(run(source), [])

    def test_probe_in_a_function_whose_only_record_is_a_spec_is_reported(self) -> None:
        source = (
            "Napi::Value Workbook::AddFoo(const Napi::CallbackInfo& info) {\n"
            "  fm_foo_spec_t opts{};\n"
            '  const Field f = Probe(reader, spec, "x", true);\n'
            "  return env.Undefined();\n}\n"
        )
        problems = run(source)
        self.assertEqual(len(problems), 1)
        self.assertIn(f"{NODE}:1: AddFoo reads fm_foo_spec_t", problems[0])

    def test_op_argument_names_the_record(self) -> None:
        source = (
            'void ReadFoo(fm_foo_patch_t& p, fm_foo_spec_t& s) {\n  js_patch_int(reader, v, "x", &s.x_op, &s.x);\n}\n'
        )
        problems = run(source)
        self.assertEqual(len(problems), 1)
        self.assertIn("reads fm_foo_spec_t", problems[0])
        clean = source.replace("&s.x_op, &s.x", "&p.x_op, &p.x")
        self.assertEqual(run(clean), [])

    def test_helper_calling_a_patch_reader_by_name_is_clean(self) -> None:
        source = (
            'void PullFooPatch(fm_foo_patch_t& p) {\n  js_patch_int(reader, v, "x", &p.x_op, &p.x);\n}\n'
            "fm_foo_patch_t PullWrapped() {\n  fm_foo_patch_t p{};\n  PullFooPatch(p);\n  p.x_op = FM_PATCH_OP_SET;\n"
            "  return p;\n}\n"
        )
        self.assertEqual(run(source), [])

    def test_property_read_with_op_assignment_and_no_reader_is_reported(self) -> None:
        source = (
            'void SetFoo(val spec) {\n  fm_foo_patch_t p{};\n  const val v = spec["x"];\n'
            "  if (js_value_present(v)) {\n    p.x_op = FM_PATCH_OP_SET;\n  }\n}\n"
        )
        problems = run(source)
        self.assertEqual(len(problems), 1)
        self.assertIn("SetFoo sets patch operations without a patch reader", problems[0])

    def test_positional_arguments_set_to_set_are_clean(self) -> None:
        source = (
            "void SetFoo(const Napi::CallbackInfo& info) {\n  fm_foo_patch_t p{};\n"
            "  p.x_op = FM_PATCH_OP_SET;\n  p.x = ArgFlag(info, 2);\n}\n"
        )
        self.assertEqual(run(source), [])

    def test_typed_reader_call_with_op_assignment_is_reported(self) -> None:
        wasm = (
            "void SetFoo(val patch) {\n  fm_foo_patch_t p{};\n  p.x_op = FM_PATCH_OP_SET;\n"
            '  p.x = reader.i32(patch, "x", 0, "x");\n}\n'
        )
        problems = run(wasm)
        self.assertEqual(len(problems), 1)
        self.assertIn("SetFoo sets patch operations without a patch reader", problems[0])
        native = wasm.replace("val patch", "const Napi::Object& patch").replace(
            'reader.i32(patch, "x", 0, "x")', 'reader.I32(patch, "x", 0)'
        )
        self.assertEqual(len(run(native)), 1)

    def test_hand_classified_null_next_to_a_reader_is_reported(self) -> None:
        source = (
            'void ReadFoo(val patch, fm_foo_patch_t& p) {\n  js_patch_int(reader, patch, "x", true, &p.x_op, &p.x);\n'
            "  if (patch.isNull()) {\n    p.x_op = FM_PATCH_OP_CLEAR;\n  }\n}\n"
        )
        problems = run(source)
        self.assertEqual(len(problems), 1)
        self.assertIn("ReadFoo classifies null or undefined by hand", problems[0])
        clean = (
            'void ReadFoo(val patch, fm_foo_patch_t& p) {\n  js_patch_int(reader, patch, "x", true, &p.x_op, &p.x);\n'
            '  p.x_op = static_cast<fm_patch_op_t>(js_patch_key(reader, patch, "x", true));\n}\n'
        )
        self.assertEqual(run(clean), [])

    def test_destination_names_the_record_of_a_patch_call(self) -> None:
        source = (
            "void ReadFoo(fm_foo_patch_t& p, fm_foo_spec_t& spec) {\n"
            '  p.x_op = PatchI32(reader, in, "x", &p.x);\n  PatchI32(reader, in, "y", &spec.x);\n}\n'
        )
        problems = run(source)
        self.assertEqual(len(problems), 1)
        self.assertIn("reads fm_foo_spec_t", problems[0])
        self.assertEqual(run(source.replace("&spec.x", "&p.x")), [])

    def test_the_reader_section_of_chart_patch_is_judged_by_its_marker(self) -> None:
        path = "src/node_addon/parts/chart_patch.cc"
        reader_def = 'void ReadFooKey(fm_foo_spec_t& s) {\n  ClassifyPatchKey(r, v, "x", true);\n}\n'
        before = reader_def + "// ---- Creation and edits ----\n"
        self.assertEqual(run(before, path=path), [])
        after = "// ---- Creation and edits ----\n" + reader_def
        self.assertEqual(len(run(after, path=path)), 1)

    def test_pure_forwarder_of_a_const_patch_is_clean(self) -> None:
        source = "fm_status_t Send(const fm_foo_patch_t& p) {\n  return fm_apply(&p);\n}\n"
        self.assertEqual(run(source), [])

    def test_field_table_row_needs_a_patch_record(self) -> None:
        bad = 'static const WrField kFoo[] = {\n  WRN("k", fm_foo_spec_t, kI32, x_op, x),\n};\n'
        problems = run(bad)
        self.assertEqual(len(problems), 1)
        self.assertIn(f"{NODE}:2: field table row reads fm_foo_spec_t", problems[0])
        self.assertEqual(run(bad.replace("fm_foo_spec_t", "fm_foo_patch_t")), [])

    def test_reader_definition_files_are_exempt(self) -> None:
        source = 'Field ReadFooKey(CheckedSpecReader& r) {\n  fm_foo_spec_t s{};\n  return ClassifyPatchKey(r, v, "x", true);\n}\n'
        self.assertEqual(run(source, path="src/node_addon/parts/argument_reader.cc"), [])
        self.assertEqual(len(run(source)), 1)

    def test_header_struct_with_patch_ops_must_be_named_patch(self) -> None:
        problems = check_patch_reads(ROW_SOURCES, HEADER + BAR + ROW_HEADER)
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_bar_spec_t carries fm_patch_op_t members but is not a _patch_t", problems[0])
        clean = (HEADER + BAR + ROW_HEADER).replace("fm_bar_spec_t", "fm_bar_patch_t")
        self.assertEqual(check_patch_reads(ROW_SOURCES, clean), [])

    def test_exception_row_is_reported_once_any_part_stops_matching(self) -> None:
        for sources, header in (
            ({}, HEADER),
            ({}, HEADER + ROW_HEADER),
            (dict(list(ROW_SOURCES.items())[:1]), HEADER + ROW_HEADER),
            (dict(list(ROW_SOURCES.items())[1:]), HEADER + ROW_HEADER),
            (ROW_SOURCES, HEADER + ROW_HEADER.replace("_spec_t", "_patch_t")),
        ):
            problems = check_patch_reads(sources, header)
            self.assertTrue(any(f"exception row for {EXCEPTION[0]}" in p for p in problems), problems)

    def test_real_tree_is_clean(self) -> None:
        self.assertEqual(check_patch_reads(), [])


if __name__ == "__main__":
    unittest.main()
