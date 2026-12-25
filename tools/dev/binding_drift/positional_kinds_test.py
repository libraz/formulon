#!/usr/bin/env python3
"""Fixture tests for the positional-kinds check.

Run from the repo root: `python3 -m tools.dev.binding_drift.positional_kinds_test`.
"""

from __future__ import annotations

import unittest

from tools.dev.binding_drift.positional_kinds import _codegen, array_substitutions, check_positional_kinds

DTS = (
    "export interface Pivot {}\nexport interface Rect {}\nexport type Fields = readonly number[];\n"
    "export type BytesInput = Uint8Array | ArrayBuffer | ArrayBufferView;\n"
)

# Pivot.setRowFieldOrder takes (sheet, pivot) from the facade, then the array; Sheet.setBlock takes a rect.
SIGNATURES = {
    "Pivot.setRowFieldOrder": [("fields", "readonly number[]")],
    "Pivot.setAliasOrder": [("fields", "Fields")],
    "Pivot.setNullableOrder": [("fields", "readonly number[] | null")],
    "Pivot.setOptionalOrder": [("fields", "readonly number[] | undefined")],
    "Pivot.setNote": [("note", "string")],
    "Pivot.setBlob": [("blob", "BytesInput")],
    "Pivot.setRawBlob": [("blob", "Uint8Array")],
    "Pivot.setNullableBlob": [("blob", "BytesInput | null")],
    "Pivot.setOptionalBlob": [("blob?", "BytesInput")],
}
U32 = 0x3


def run(entries, table=None, deferred=None, substitutions=None):
    surface = _codegen().JsSurface(DTS)
    return check_positional_kinds(entries, surface, SIGNATURES, table or {}, deferred or {}, substitutions or {})


class PositionalKindsTest(unittest.TestCase):
    def test_array_mask_on_an_array_parameter_passes(self) -> None:
        entries = [("setPivotRowFieldOrder", "Pivot.setRowFieldOrder", 2, {"u32": U32, "array": 0x4})]
        self.assertEqual(run(entries), [])

    def test_alias_of_an_array_type_counts_as_an_array(self) -> None:
        entries = [("setPivotAliasOrder", "Pivot.setAliasOrder", 2, {"u32": U32, "array": 0x4})]
        self.assertEqual(run(entries), [])

    def test_object_mask_on_an_array_parameter_is_reported(self) -> None:
        entries = [("setPivotRowFieldOrder", "Pivot.setRowFieldOrder", 2, {"u32": U32, "object": 0x4})]
        problems = run(entries)
        self.assertEqual(len(problems), 1)
        self.assertIn("setPivotRowFieldOrder position 2", problems[0])
        self.assertIn("carries the object mask", problems[0])

    def test_unmasked_array_parameter_is_reported(self) -> None:
        entries = [("setPivotRowFieldOrder", "Pivot.setRowFieldOrder", 2, {"u32": U32})]
        self.assertIn("no object, array or bytes mask", run(entries)[0])

    def test_array_mask_on_a_non_array_parameter_is_not_a_fitting_layout(self) -> None:
        entries = [("setPivotNote", "Pivot.setNote", 2, {"u32": U32, "array": 0x4})]
        problems = run(entries)
        self.assertEqual(len(problems), 1)
        self.assertIn("RAW_LAYOUT_KINDS", problems[0])

    def test_unfitting_layout_must_match_its_table_row(self) -> None:
        entries = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "object": 0x2, "array": 0x4})]
        self.assertEqual(run(entries, {"setBlock": {1: "object", 2: "array"}}), [])
        self.assertEqual(len(run(entries, {"setBlock": {1: "object", 2: "object"}})), 1)
        self.assertEqual(len(run(entries)), 1)

    def test_table_row_of_a_fitting_or_missing_registration_is_reported(self) -> None:
        entries = [("setPivotRowFieldOrder", "Pivot.setRowFieldOrder", 2, {"u32": U32, "array": 0x4})]
        fitting = run(entries, {"setPivotRowFieldOrder": {2: "array"}})
        self.assertEqual(len(fitting), 1)
        self.assertIn("remove it from RAW_LAYOUT_KINDS", fitting[0])
        missing = run(entries, {"gone": {0: "object"}})
        self.assertEqual(len(missing), 1)
        self.assertIn("gone", missing[0])

    def test_array_mask_on_a_nullable_or_optional_parameter_is_reported(self) -> None:
        for raw, label in (("setNullable", "Pivot.setNullableOrder"), ("setOptional", "Pivot.setOptionalOrder")):
            with self.subTest(label):
                array = [(raw, label, 2, {"u32": U32, "array": 0x4})]
                problems = run(array)
                self.assertEqual(len(problems), 1)
                self.assertIn("null or absence", problems[0])
                self.assertEqual(run([(raw, label, 2, {"u32": U32, "object": 0x4})]), [])

    def test_array_mask_on_a_nullable_parameter_the_facade_fills_is_required(self) -> None:
        entries = [("setNullable", "Pivot.setNullableOrder", 2, {"u32": U32, "array": 0x4})]
        self.assertEqual(run(entries, substitutions={"Pivot.setNullableOrder": 0}), [])
        unmasked = [("setNullable", "Pivot.setNullableOrder", 2, {"u32": U32, "object": 0x4})]
        self.assertEqual(len(run(unmasked, substitutions={"Pivot.setNullableOrder": 0})), 1)

    def test_substitutions_are_read_from_the_absent_argument_table(self) -> None:
        text = "const ABSENT_ARGS = Object.freeze({\n  'Sheet.a': [2, []],\n  'Sheet.b': [2, ''],\n});\n"
        self.assertEqual(array_substitutions(text), {"Sheet.a": 2})

    def test_deferred_position_must_carry_the_object_mask(self) -> None:
        entries = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "object": 0x6})]
        deferred = {"setBlock": {2: ("array", "cells has no generated parameter name")}}
        table = {"setBlock": {1: "object", 2: "object"}}
        self.assertEqual(run(entries, table, deferred), [])
        moved = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "object": 0x2, "array": 0x4})]
        problems = run(moved, {"setBlock": {1: "object", 2: "array"}}, deferred)
        self.assertEqual(len(problems), 2)
        self.assertIn("deferred but carries the array mask", " ".join(problems))
        self.assertIn("lists it as an array", " ".join(problems))

    def test_deferred_kind_must_be_a_kind_a_position_moves_to(self) -> None:
        entries = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "object": 0x6})]
        table = {"setBlock": {1: "object", 2: "object"}}
        for kind in ("object", "bogus"):
            with self.subTest(kind):
                problems = run(entries, table, {"setBlock": {2: (kind, "reason")}})
                self.assertEqual(len(problems), 1)
                self.assertIn(f"deferred to {kind!r}", problems[0])

    def test_deferred_raw_must_be_registered(self) -> None:
        problems = run([], deferred={"gone": {0: ("array", "reason")}})
        self.assertEqual(len(problems), 1)
        self.assertIn("gone", problems[0])

    def test_bytes_mask_on_a_byte_input_parameter_passes(self) -> None:
        for raw, label in (("setPivotBlob", "Pivot.setBlob"), ("setPivotRawBlob", "Pivot.setRawBlob")):
            with self.subTest(label):
                self.assertEqual(run([(raw, label, 2, {"u32": U32, "bytes": 0x4})]), [])

    def test_object_mask_on_a_byte_input_parameter_is_reported(self) -> None:
        problems = run([("setPivotBlob", "Pivot.setBlob", 2, {"u32": U32, "object": 0x4})])
        self.assertEqual(len(problems), 1)
        self.assertIn("setPivotBlob position 2", problems[0])
        self.assertIn("is a byte input in the d.ts but carries the object mask", problems[0])
        self.assertIn("no object, array or bytes mask", run([("setPivotBlob", "Pivot.setBlob", 2, {"u32": U32})])[0])

    def test_bytes_mask_on_a_non_bytes_parameter_is_not_a_fitting_layout(self) -> None:
        for label in ("Pivot.setNote", "Pivot.setRowFieldOrder"):
            with self.subTest(label):
                problems = run([("setPivotX", label, 2, {"u32": U32, "bytes": 0x4})])
                self.assertEqual(len(problems), 1)
                self.assertIn("RAW_LAYOUT_KINDS", problems[0])

    def test_array_mask_on_a_byte_input_parameter_is_not_a_fitting_layout(self) -> None:
        problems = run([("setPivotBlob", "Pivot.setBlob", 2, {"u32": U32, "array": 0x4})])
        self.assertEqual(len(problems), 1)
        self.assertIn("RAW_LAYOUT_KINDS", problems[0])

    def test_bytes_mask_on_a_nullable_or_optional_parameter_is_reported(self) -> None:
        for raw, label in (("setNullable", "Pivot.setNullableBlob"), ("setOptional", "Pivot.setOptionalBlob")):
            with self.subTest(label):
                problems = run([(raw, label, 2, {"u32": U32, "bytes": 0x4})])
                self.assertEqual(len(problems), 1)
                self.assertIn("the bytes mask would turn null or absence", problems[0])
                self.assertEqual(run([(raw, label, 2, {"u32": U32, "object": 0x4})]), [])

    def test_the_array_substitution_does_not_excuse_a_bytes_mask(self) -> None:
        entries = [("setNullable", "Pivot.setNullableBlob", 2, {"u32": U32, "bytes": 0x4})]
        self.assertEqual(len(run(entries, substitutions={"Pivot.setNullableBlob": 0})), 1)

    def test_unfitting_layout_lists_its_bytes_position(self) -> None:
        entries = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "bytes": 0x2})]
        self.assertEqual(run(entries, {"setBlock": {1: "bytes"}}), [])
        self.assertEqual(len(run(entries, {"setBlock": {1: "object"}})), 1)

    def test_deferred_bytes_position_must_carry_the_object_mask(self) -> None:
        deferred = {"setBlock": {1: ("bytes", "bytes has no generated parameter name")}}
        entries = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "object": 0x2})]
        self.assertEqual(run(entries, {"setBlock": {1: "object"}}, deferred), [])
        moved = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "bytes": 0x2})]
        problems = run(moved, {"setBlock": {1: "bytes"}}, deferred)
        self.assertEqual(len(problems), 2)
        self.assertIn("deferred but carries the bytes mask", " ".join(problems))
        self.assertIn("lists it as a byte input", " ".join(problems))


if __name__ == "__main__":
    unittest.main()
