#!/usr/bin/env python3
"""Fixture tests for the positional-kinds check.

Run from the repo root: `python3 -m tools.dev.binding_drift.positional_kinds_test`.
"""

from __future__ import annotations

import unittest

from tools.dev.binding_drift.positional_kinds import _codegen, array_substitutions, check_positional_kinds

DTS = "export interface Pivot {}\nexport interface Rect {}\nexport type Fields = readonly number[];\n"

# Pivot.setRowFieldOrder takes (sheet, pivot) from the facade, then the array; Sheet.setBlock takes a rect.
SIGNATURES = {
    "Pivot.setRowFieldOrder": [("fields", "readonly number[]")],
    "Pivot.setAliasOrder": [("fields", "Fields")],
    "Pivot.setNullableOrder": [("fields", "readonly number[] | null")],
    "Pivot.setOptionalOrder": [("fields", "readonly number[] | undefined")],
    "Pivot.setNote": [("note", "string")],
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
        self.assertIn("no object or array mask", run(entries)[0])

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
        deferred = {"setBlock": {2: "cells has no generated parameter name"}}
        table = {"setBlock": {1: "object", 2: "object"}}
        self.assertEqual(run(entries, table, deferred), [])
        moved = [("setBlock", "Sheet.setBlock", 1, {"u32": 0x1, "object": 0x2, "array": 0x4})]
        problems = run(moved, {"setBlock": {1: "object", 2: "array"}}, deferred)
        self.assertEqual(len(problems), 2)
        self.assertIn("deferred but carries the array mask", " ".join(problems))
        self.assertIn("lists it as an array", " ".join(problems))

    def test_deferred_raw_must_be_registered(self) -> None:
        problems = run([], deferred={"gone": {0: "reason"}})
        self.assertEqual(len(problems), 1)
        self.assertIn("gone", problems[0])


if __name__ == "__main__":
    unittest.main()
