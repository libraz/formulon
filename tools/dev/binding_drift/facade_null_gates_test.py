#!/usr/bin/env python3
"""Fixture tests for the facade-null-gates check.

Run from the repo root: `python3 -m tools.dev.binding_drift.facade_null_gates_test`.
"""

from __future__ import annotations

import unittest

from tools.dev.binding_drift.api_conventions import load_ledger
from tools.dev.binding_drift.facade_null_gates import check_facade_null_gates
from tools.dev.binding_drift.surface_files import NPM_COMMON_MJS, PYTHON_PKG_DIR, _read

COMMON = _read(NPM_COMMON_MJS)
DRAWING = _read(PYTHON_PKG_DIR / "_drawing.py")
SHEET = _read(PYTHON_PKG_DIR / "_sheet.py")
LEDGER = load_ledger()


def run(common: str = COMMON, drawing: str = DRAWING, sheet: str = SHEET) -> list:
    return check_facade_null_gates(common, drawing, LEDGER, sheet)


def swap(text: str, old: str, new: str) -> str:
    assert text.count(old) == 1, old
    return text.replace(old, new)


class FacadeNullGatesTest(unittest.TestCase):
    def test_the_tree_agrees_with_the_ledger(self) -> None:
        self.assertEqual(run(), [])

    def test_a_wrong_legend_field_is_drift(self) -> None:
        common = swap(COMMON, "hiddenEntries: 'array' });", "hiddenEntries: 'array', gap: 'number' });")
        self.assertTrue(any("LEGEND_FIELDS" in p for p in run(common)))

    def test_a_wrong_protection_string_is_drift(self) -> None:
        common = swap(COMMON, "strings('algorithmName', 'hashValue',", "strings('algorithmName', 'bogus', 'hashValue',")
        problems = run(common)
        self.assertTrue(any("setSheetProtection" in p for p in problems))

    def test_a_missing_protection_string_is_drift(self) -> None:
        common = swap(COMMON, "'saltValue', 'legacyPasswordHash');", "'legacyPasswordHash');")
        self.assertTrue(any("setSheetProtection" in p for p in run(common)))

    def test_a_literal_null_set_beside_the_table_is_drift(self) -> None:
        common = swap(
            COMMON,
            "refuseNullKeys(where, { [key]: value }, tableEntry(PATCH_NULLABLE, 'Drawing.update') ?? {}, 'Drawing.update');",
            "refuseNullKeys(where, { [key]: value }, { description: 'string', bogus: 'string' }, 'Drawing.update');",
        )
        self.assertTrue(any("refuseNullKeys" in p for p in run(common)))

    def test_a_literal_nullable_binding_is_drift(self) -> None:
        common = swap(
            COMMON,
            "      const where = 'Pivot.updateStyleOptions';\n      const fields = PATCH_FIELDS[where];\n      const nullable = PATCH_NULLABLE[where];",
            "      const where = 'Pivot.updateStyleOptions';\n      const fields = PATCH_FIELDS[where];\n      const nullable = strings('styleName', 'bogus');",
        )
        self.assertTrue(any("`nullable` is bound" in p for p in run(common)))

    def test_a_literal_legend_null_read_is_drift(self) -> None:
        common = swap(COMMON, "withoutNulls(legend, LEGEND_FIELDS)", "withoutNulls(legend, { position: 'number' })")
        self.assertTrue(any("withoutNulls" in p for p in run(common)))

    def test_a_wrong_python_tuple_is_drift(self) -> None:
        drawing = swap(
            DRAWING, '_CLEARABLE_COMMON_NAMES = ("description",)', '_CLEARABLE_COMMON_NAMES = ("description", "name")'
        )
        self.assertTrue(any("_CLEARABLE_COMMON_NAMES" in p for p in run(drawing=drawing)))

    def test_a_wrong_sheet_tuple_is_drift(self) -> None:
        sheet = swap(
            SHEET,
            '_CLEARABLE_CF_RULE_NAMES = ("dxf_index", "formula1", "formula2")',
            '_CLEARABLE_CF_RULE_NAMES = ("dxf_index", "formula1")',
        )
        self.assertTrue(any("_CLEARABLE_CF_RULE_NAMES" in p for p in run(sheet=sheet)))

    def test_a_missing_sheet_tuple_is_drift(self) -> None:
        sheet = swap(SHEET, "_CLEARABLE_PAGE_SETUP_NAMES = (", "_PAGE_SETUP_NAMES = (")
        self.assertTrue(any("_CLEARABLE_PAGE_SETUP_NAMES" in p for p in run(sheet=sheet)))

    def test_an_inline_clearable_literal_is_drift(self) -> None:
        sheet = swap(
            SHEET, "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)", '_refuse_none_keys(given, ("orientation",))'
        )
        self.assertTrue(any("inline clearable" in p for p in run(sheet=sheet)))

    def test_a_wrong_cf_payload_row_is_drift(self) -> None:
        sheet = swap(SHEET, '("thresholds", "colors"), ()),', '("thresholds", "colors"), ("colors",)),')
        self.assertTrue(any("_CF_PAYLOAD_PATCH['color_scale']" in p for p in run(sheet=sheet)))

    def test_a_wrong_python_slicer_literal_is_drift(self) -> None:
        drawing = swap(
            DRAWING, '_CLEARABLE_COMMON_NAMES + ("style_name",)', '_CLEARABLE_COMMON_NAMES + ("style_name", "caption")'
        )
        self.assertTrue(any("Slicer.update" in p for p in run(drawing=drawing)))

    def test_the_drawing_split_gating_another_row_is_drift(self) -> None:
        common = swap(
            COMMON,
            "tableEntry(PATCH_NULLABLE, 'Drawing.update') ?? {}, 'Drawing.update');",
            "tableEntry(PATCH_NULLABLE, 'Shape.update') ?? {}, 'Shape.update');",
        )
        self.assertTrue(any("must gate the PATCH_NULLABLE row Drawing.update" in p for p in run(common)))

    def test_a_row_and_an_error_source_that_differ_are_drift(self) -> None:
        common = swap(
            COMMON,
            "tableEntry(PATCH_NULLABLE, 'Drawing.update') ?? {}, 'Drawing.update');",
            "tableEntry(PATCH_NULLABLE, 'Drawing.update') ?? {}, 'Shape.update');",
        )
        self.assertTrue(any("words its errors" in p for p in run(common)))

    def test_a_nullable_that_is_not_bound_from_the_table_is_drift(self) -> None:
        common = swap(
            COMMON,
            "nullable ??= tableEntry(PATCH_NULLABLE, source) ?? {};",
            "nullable ??= { title: 'string' }; // PATCH_NULLABLE",
        )
        self.assertTrue(any("not bound from PATCH_NULLABLE" in p for p in run(common)))

    def test_a_raw_drawing_patch_mapping_another_key_is_drift(self) -> None:
        common = swap(
            COMMON,
            "common.description === null ? { ...common, description: '' } : common;",
            "common.description === null || common.name === null ? { ...common, description: '' } : common;",
        )
        self.assertTrue(any("rawDrawingPatch" in p for p in run(common)))

    def test_a_drawing_patch_key_the_record_lacks_is_drift(self) -> None:
        common = swap(
            COMMON,
            "  hidden: 'boolean',\n  anchor: 'object',\n});",
            "  hidden: 'boolean',\n  anchor: 'object',\n  bogus: 'string',\n});",
        )
        self.assertTrue(any("DRAWING_PATCH_KEYS" in p for p in run(common)))


if __name__ == "__main__":
    unittest.main()
