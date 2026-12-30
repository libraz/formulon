#!/usr/bin/env python3
"""Fixture tests for the positional-kinds check.

Run from the repo root: `python3 -m tools.dev.binding_drift.positional_kinds_test`.
"""

from __future__ import annotations

import importlib
import json
import unittest
from types import SimpleNamespace
from typing import Any, Dict, List

from tools.dev.binding_drift.api_conventions import parse_header
from tools.dev.binding_drift.positional_kinds import (
    C_ONLY_PATCH_FUNCTIONS,
    PATCH_EXEMPTION,
    PATCH_OPS_TABLE,
    _codegen,
    array_substitutions,
    check_patch_guards,
    check_positional,
    check_positional_kinds,
    patch_ops,
)
from tools.dev.binding_drift.surface_files import CAPI_HEADER, _read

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


HEADER = """
FM_API fm_status_t fm_sheet_update_view(fm_workbook_t* wb, size_t sheet_index, const fm_sheet_view_patch_t* patch);
FM_API fm_status_t fm_sheet_update_page_setup(fm_workbook_t* wb, size_t sheet_index,
                                              const fm_page_setup_patch_t* patch);
FM_API fm_status_t fm_sheet_add_chart_series(fm_workbook_t* wb, size_t sheet_index, uint32_t id, size_t plot,
                                             const fm_chart_series_patch_t* patch, uint32_t* out_series_id);
FM_API fm_status_t fm_sheet_update_pivot_grand_totals(fm_workbook_t* wb, size_t sheet_index, uint32_t pivot,
                                                      const fm_pivot_grand_totals_patch_t* patch);
FM_API fm_status_t fm_sheet_update_cf_rule_at(fm_workbook_t* wb, size_t sheet_index, size_t index,
                                              const fm_cf_rule_patch_t* patch);
"""
LEDGER = SimpleNamespace(
    entries={
        "view.update": {"kind": "op", "c": "fm_sheet_update_view", "js": "updateView", "surfaces": ["c", "wasm"]},
        "page_setup.update": {"kind": "op", "c": "fm_sheet_update_page_setup", "js": "updatePageSetup"},
        "chart_series.add": {"kind": "op", "c": "fm_sheet_add_chart_series", "js": "addChartSeries"},
        "grand_totals.set": {"kind": "op", "c": "fm_sheet_update_pivot_grand_totals", "js": "updatePivotGrandTotals"},
        "cf_rule.update_at": {"kind": "op", "c": "fm_sheet_update_cf_rule_at", "surfaces": ["c"]},
    }
)
# The C-only patch functions the header above declares.
C_ONLY = {"fm_sheet_update_cf_rule_at": C_ONLY_PATCH_FUNCTIONS["fm_sheet_update_cf_rule_at"]}
# Generated parameter names of the raw calls above; the raw grand-totals call has no name at its patch position.
NAMES = {
    "Sheet.updateView": ["patch"],
    "Sheet.updatePageSetup": ["patch"],
    "Chart.addSeries": ["plot", "input"],
    "Pivot.updateGrandTotals": [],
}
SPEC = {"u32": 0x1, "object": 0x2}
ENTRIES = [
    ("updateView", "Sheet.updateView", 1, dict(SPEC)),
    ("updatePageSetup", "Sheet.updatePageSetup", 1, dict(SPEC)),
    ("addChartSeries", "Chart.addSeries", 2, {"u32": 0x7, "object": 0x8}),
    ("updatePivotGrandTotals", "Pivot.updateGrandTotals", 2, {"u32": 0x3, "required": 0xC}),
]
ROWS: List[Dict[str, Any]] = [
    {
        "raw": "addChartSeries",
        "call": "Chart.addSeries",
        "param": "input",
        "position": 3,
        "before": ["number", "number", "number"],
    },
    {"raw": "updatePageSetup", "call": "Sheet.updatePageSetup", "param": "patch", "position": 1, "before": ["number"]},
    {"raw": "updateView", "call": "Sheet.updateView", "param": "patch", "position": 1, "before": ["number"]},
]


def patch_run(entries=None, table=None, ledger=None, header=HEADER, exemption=PATCH_EXEMPTION, c_only=C_ONLY):
    return check_patch_guards(
        parse_header(header)[0],
        ledger or LEDGER,
        ENTRIES if entries is None else entries,
        NAMES,
        ROWS if table is None else table,
        exemption,
        c_only,
    )


class PatchGuardsTest(unittest.TestCase):
    def test_clean_fixture_passes(self) -> None:
        self.assertEqual(patch_run(), [])

    def test_missing_object_bit_is_reported(self) -> None:
        entries = [e if e[0] != "updateView" else ("updateView", "Sheet.updateView", 1, {"u32": 0x1}) for e in ENTRIES]
        problems = patch_run(entries)
        self.assertEqual(len(problems), 1)
        self.assertIn("updateView (fm_sheet_update_view) carries no object mask at its patch position 1", problems[0])
        self.assertIn("Sheet.updateView patch is required", problems[0])

    def test_another_kind_at_the_patch_position_is_reported(self) -> None:
        entries = [
            e if e[0] != "updateView" else ("updateView", "Sheet.updateView", 1, {"u32": 0x1, "array": 0x2})
            for e in ENTRIES
        ]
        self.assertIn("carries the array mask", patch_run(entries)[0])

    def test_c_patch_function_with_no_raw_method_is_reported(self) -> None:
        ledger = SimpleNamespace(entries={k: v for k, v in LEDGER.entries.items() if k != "page_setup.update"})
        problems = patch_run(ledger=ledger)
        self.assertTrue(any("fm_sheet_update_page_setup has no ledger entry" in p for p in problems), problems)
        named = dict(LEDGER.entries, **{"page_setup.update": {"kind": "op", "c": "fm_sheet_update_page_setup"}})
        problems = patch_run(ledger=SimpleNamespace(entries=named))
        self.assertTrue(any("names no raw method" in p for p in problems), problems)

    def test_raw_method_with_no_registration_is_reported(self) -> None:
        problems = patch_run([e for e in ENTRIES if e[0] != "updateView"])
        self.assertTrue(any("updateView, which has no registration" in p for p in problems), problems)

    def test_c_only_entry_is_not_a_raw_op(self) -> None:
        self.assertNotIn("update_cf_rule_at", " ".join(patch_run()))

    def test_patch_function_with_no_js_op_must_be_listed(self) -> None:
        self.assertEqual(patch_run(), [])
        problems = patch_run(c_only={})
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_sheet_update_cf_rule_at takes a `_patch_t` and has no js op", problems[0])
        self.assertIn("C_ONLY_PATCH_FUNCTIONS", problems[0])

    def test_c_only_entry_goes_stale(self) -> None:
        name = "fm_sheet_update_cf_rule_at"
        published = dict(LEDGER.entries, **{"cf_rule.update_at": {"kind": "op", "c": name, "js": "updateCfRule"}})
        stale = {
            "a function that now has a js op": (
                dict(ledger=SimpleNamespace(entries=published)),
                "now has a js op",
            ),
            "a function that takes no patch": (
                dict(header=HEADER.replace("const fm_cf_rule_patch_t* patch", "bool rows")),
                "takes no `_patch_t`",
            ),
            "a function that is gone": (
                dict(header=HEADER.split("FM_API fm_status_t fm_sheet_update_cf_rule_at")[0]),
                "no longer exists",
            ),
        }
        for label, (kwargs, text) in stale.items():
            with self.subTest(label):
                problems = [p for p in patch_run(**kwargs) if "C_ONLY_PATCH_FUNCTIONS is stale" in p]
                self.assertEqual(len(problems), 1, problems)
                self.assertIn(text, problems[0])

    def test_exemption_goes_stale_with_the_signature(self) -> None:
        taking_object = [
            e
            if e[0] != "updatePivotGrandTotals"
            else ("updatePivotGrandTotals", "Pivot.updateGrandTotals", 2, {"u32": 0x3, "object": 0x4})
            for e in ENTRIES
        ]
        stale = {
            "an object at the patch position": dict(entries=taking_object),
            "a registration that is gone": dict(entries=[e for e in ENTRIES if e[0] != "updatePivotGrandTotals"]),
            "a C function with no patch": dict(
                header=HEADER.replace("const fm_pivot_grand_totals_patch_t* patch", "bool rows")
            ),
            "a ledger that no longer names the raw method": dict(
                ledger=SimpleNamespace(entries={k: v for k, v in LEDGER.entries.items() if k != "grand_totals.set"})
            ),
        }
        for label, kwargs in stale.items():
            with self.subTest(label):
                problems = patch_run(**kwargs)
                self.assertTrue(any("PATCH_EXEMPTION is stale" in p for p in problems), problems)

    def test_table_must_list_exactly_the_mapped_ops(self) -> None:
        problems = patch_run(table=ROWS[:-1])
        self.assertEqual(len(problems), 1)
        self.assertIn("lists no row for updateView", problems[0])
        extra = ROWS + [
            {"raw": "updateGone", "call": "Sheet.updateGone", "param": "patch", "position": 1, "before": []}
        ]
        self.assertIn("updateGone, which takes no `_patch_t`", patch_run(table=extra)[0])
        changed = [dict(ROWS[0], param="patchX")] + ROWS[1:]
        self.assertIn("addChartSeries is", patch_run(table=changed)[0])

    def test_patch_must_be_the_last_input_parameter(self) -> None:
        header = HEADER.replace(
            "const fm_sheet_view_patch_t* patch);", "const fm_sheet_view_patch_t* patch, uint32_t extra);"
        )
        self.assertTrue(any("not take its patch as the last input" in p for p in patch_run(header=header)))

    def test_real_tree_is_clean(self) -> None:
        self.assertEqual(check_positional(), [])

    def test_real_table_lists_every_mapped_op_with_a_patch_position(self) -> None:
        ops = json.loads(PATCH_OPS_TABLE.read_text(encoding="utf-8"))["ops"]
        self.assertEqual([row["raw"] for row in ops], sorted(row["raw"] for row in ops))
        self.assertTrue(all(len(row["before"]) == row["position"] for row in ops))
        self.assertNotIn(PATCH_EXEMPTION[0], [row["raw"] for row in ops])

    def test_clearing_a_real_op_object_bit_is_reported(self) -> None:
        gen = _codegen()
        ledger = importlib.import_module("facade_scope").load()
        entries = [
            (raw, label, supplied, {**spec, "object": 0} if raw == "updateView" else spec)
            for raw, label, supplied, spec in gen.raw_layout_entries(ledger)
        ]
        names = importlib.import_module("gen_wasm_positional_guards")._param_names()
        _rows, problems = patch_ops(parse_header(_read(CAPI_HEADER))[0], ledger, entries, names)
        self.assertEqual(len(problems), 1)
        self.assertIn("updateView (fm_sheet_update_view) carries no object mask at its patch position 1", problems[0])


if __name__ == "__main__":
    unittest.main()
