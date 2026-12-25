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
PATCH_CODEC = _read(PYTHON_PKG_DIR / "_patch_codec.py")
PIVOT_CODEC = _read(PYTHON_PKG_DIR / "_pivot_codec.py")
PIVOT = _read(PYTHON_PKG_DIR / "_pivot.py")
CHART_CODEC = _read(PYTHON_PKG_DIR / "_chart_codec.py")
DRAWING_CODEC = _read(PYTHON_PKG_DIR / "_drawing_codec.py")
TABLE = _read(PYTHON_PKG_DIR / "_table.py")


def run(common: str = COMMON, drawing: str = DRAWING, sheet: str = SHEET, **others: str) -> list:
    return check_facade_null_gates(common, drawing, LEDGER, sheet, {f"{k}.py": v for k, v in others.items()})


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

    def test_a_public_name_the_ledger_does_not_give_is_drift(self) -> None:
        sheet = swap(SHEET, '_PUBLIC_OPERATOR = {"op": "operator"}', '_PUBLIC_OPERATOR = {"op": "comparison"}')
        self.assertTrue(any("`public=` names 'op' as 'comparison'" in p for p in run(sheet=sheet)))

    def test_a_public_key_the_ledger_does_not_declare_is_drift(self) -> None:
        sheet = swap(SHEET, '_PUBLIC_OPERATOR = {"op": "operator"}', '_PUBLIC_OPERATOR = {"opr": "operator"}')
        self.assertTrue(any("`public=` names 'opr'" in p for p in run(sheet=sheet)))

    def test_an_inline_public_mapping_is_checked_too(self) -> None:
        sheet = swap(
            SHEET,
            "_refuse_none_keys(given, _CLEARABLE_VALIDATION_NAMES, public=_PUBLIC_OPERATOR)",
            '_refuse_none_keys(given, _CLEARABLE_VALIDATION_NAMES, public={"op": "oper"})',
        )
        self.assertTrue(any("`public=` names 'op' as 'oper'" in p for p in run(sheet=sheet)))

    def test_a_set_literal_clearable_is_drift(self) -> None:
        sheet = swap(
            SHEET, "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)", '_refuse_none_keys(given, {"orientation"})'
        )
        self.assertTrue(any("inline clearable" in p for p in run(sheet=sheet)))

    def test_a_frozenset_of_literals_is_drift(self) -> None:
        sheet = swap(
            SHEET,
            "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)",
            '_refuse_none_keys(given, frozenset(("orientation",)))',
        )
        self.assertTrue(any("inline clearable" in p for p in run(sheet=sheet)))

    def test_a_tuple_call_of_literals_is_drift(self) -> None:
        sheet = swap(
            SHEET,
            "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)",
            '_refuse_none_keys(given, tuple(["orientation"]))',
        )
        self.assertTrue(any("inline clearable" in p for p in run(sheet=sheet)))

    def test_a_starred_local_tuple_is_drift(self) -> None:
        sheet = swap(
            SHEET,
            "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)",
            '_names = (*_CLEARABLE_PAGE_SETUP_NAMES, "paper_size")\n        _refuse_none_keys(given, _names)',
        )
        self.assertTrue(any("starred clearable tuple" in p for p in run(sheet=sheet)))

    def test_a_local_name_bound_to_a_mapped_tuple_passes(self) -> None:
        sheet = swap(
            SHEET,
            "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)",
            "_names = _CLEARABLE_PAGE_SETUP_NAMES\n        _refuse_none_keys(given, _names)",
        )
        self.assertEqual(run(sheet=sheet), [])

    def test_a_starred_tuple_in_the_patch_codec_is_drift(self) -> None:
        text = swap(PATCH_CODEC, "(*clearable, *extra)", '(*clearable, *extra, "bogus")')
        self.assertTrue(any("starred clearable tuple" in p for p in run(_patch_codec=text)))

    def test_an_extra_the_record_does_not_state_is_drift(self) -> None:
        text = swap(DRAWING_CODEC, '_PAINT_PATCH_READ_ONLY = ("other",)', '_PAINT_PATCH_READ_ONLY = ("other", "bogus")')
        self.assertTrue(any("['bogus'] through as `extra`" in p for p in run(_drawing_codec=text)))

    def test_an_inline_extra_is_drift(self) -> None:
        text = swap(CHART_CODEC, "scope, _MARKER_PATCH_PAINT", 'scope, ("fill", "line")')
        self.assertTrue(any("inline `extra` literal" in p for p in run(_chart_codec=text)))

    def test_a_marker_extra_outside_the_record_is_drift(self) -> None:
        text = swap(CHART_CODEC, '_MARKER_PATCH_PAINT = ("fill", "line")', '_MARKER_PATCH_PAINT = ("fill", "gap")')
        self.assertTrue(any("['gap'] through as `extra`" in p for p in run(_chart_codec=text)))

    def test_a_wrong_pivot_tuple_is_drift(self) -> None:
        text = swap(
            PIVOT_CODEC, '_PIVOT_ITEM_PATCH_CLEARABLE = ("caption",)', '_PIVOT_ITEM_PATCH_CLEARABLE = ("visible",)'
        )
        self.assertTrue(any("_PIVOT_ITEM_PATCH_CLEARABLE" in p for p in run(_pivot_codec=text)))

    def test_a_wrong_labels_tuple_is_drift(self) -> None:
        text = swap(CHART_CODEC, '"font_color", "font_size_pt")\n_PLOT_PATCH_SPEC', '"font_color")\n_PLOT_PATCH_SPEC')
        self.assertTrue(any("_LABELS_PATCH_CLEARABLE" in p for p in run(_chart_codec=text)))

    def test_an_unmapped_clearable_tuple_is_drift(self) -> None:
        text = PIVOT_CODEC + '\n_PIVOT_NEW_PATCH_CLEARABLE = ("caption",)\n'
        self.assertTrue(any("_PIVOT_NEW_PATCH_CLEARABLE is a clearable tuple" in p for p in run(_pivot_codec=text)))

    def test_an_unmapped_prefixed_tuple_is_drift(self) -> None:
        text = PIVOT + '\n_CLEARABLE_NEW_NAMES = ("caption",)\n'
        self.assertTrue(any("_CLEARABLE_NEW_NAMES is a clearable tuple" in p for p in run(_pivot=text)))

    def test_an_unmapped_tuple_reaching_a_sink_is_drift(self) -> None:
        text = swap(
            PIVOT, "_refuse_none_keys(given, _PIVOT_OPTION_TEXTS)", "_refuse_none_keys(given, _PIVOT_OPTION_NAMES)"
        )
        self.assertTrue(any("`_PIVOT_OPTION_NAMES` is not a mapped clearable tuple" in p for p in run(_pivot=text)))

    def test_a_call_with_no_clearable_in_a_clearable_record_is_drift(self) -> None:
        text = swap(PIVOT, "_refuse_none_keys(patch, _PIVOT_FIELD_PATCH_CLEARABLE)", "_refuse_none_keys(dict(patch))")
        self.assertTrue(any("passes no clearable set and its keys are not literal" in p for p in run(_pivot=text)))
        text = swap(PIVOT, "_refuse_none_keys(patch, _PIVOT_FIELD_PATCH_CLEARABLE)", "_refuse_none_keys(patch)")
        self.assertTrue(any("which PivotFieldPatch clears" in p for p in run(_pivot=text)))

    def test_a_call_with_no_clearable_taking_a_clearable_key_is_drift(self) -> None:
        text = swap(
            TABLE,
            "_refuse_none_keys(toggles)",
            "_refuse_none_keys({**toggles})",
        )
        self.assertTrue(any("keys are not literal" in p for p in run(_table=text)))
        text = swap(TABLE, "_refuse_none_keys(toggles)", '_refuse_none_keys({"style_name": style_name})')
        self.assertTrue(any("takes ['style_name']" in p for p in run(_table=text)))

    def test_a_function_gating_another_records_tuple_is_drift(self) -> None:
        text = swap(
            PIVOT,
            "_refuse_none_keys(patch, _PIVOT_FIELD_PATCH_CLEARABLE)",
            "_refuse_none_keys(patch, _PIVOT_ITEM_PATCH_CLEARABLE)",
        )
        self.assertTrue(any("Pivot.update_field clears ['caption']" in p for p in run(_pivot=text)))

    def test_an_unmapped_refusing_function_is_drift(self) -> None:
        text = PIVOT + "\n\ndef _fresh(patch):\n    _refuse_none_keys(patch)\n"
        self.assertTrue(any("_fresh calls _refuse_none_keys but is not mapped" in p for p in run(_pivot=text)))

    def test_a_mapping_of_a_function_that_no_longer_refuses_is_drift(self) -> None:
        text = swap(TABLE, "_refuse_none_keys(toggles)", "pass")
        self.assertTrue(any("Table.update_style_options, which calls no" in p for p in run(_table=text)))

    def test_an_attribute_call_is_checked_too(self) -> None:
        sheet = swap(
            SHEET,
            "_refuse_none_keys(given, _CLEARABLE_PAGE_SETUP_NAMES)",
            '_c._refuse_none_keys(given, ("orientation",))',
        )
        self.assertTrue(any("inline clearable" in p for p in run(sheet=sheet)))

    def test_an_aliased_sink_import_is_drift(self) -> None:
        sheet = swap(SHEET, "    _refuse_none_keys,\n", "    _refuse_none_keys as _refuse,\n")
        self.assertTrue(any("imported as _refuse" in p for p in run(sheet=sheet)))


if __name__ == "__main__":
    unittest.main()
