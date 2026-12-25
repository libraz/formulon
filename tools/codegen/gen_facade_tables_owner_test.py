"""Tests that a `namespace: ooxml` op is keyed under its `WorkbookOoxml` / `SheetOoxml` class and nowhere under
`Workbook` / `Sheet`: `qualified()`, the generated tables and the native label code.

Run: `python3 -m unittest tools.codegen.gen_facade_tables_owner_test`
"""

from __future__ import annotations

import re
import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import facade_scope  # noqa: E402

REPO_ROOT = HERE.parents[1]
GENERATED = (
    "packages/npm/common.mjs",
    "packages/python/formulon/_sheet.py",
    "src/c_api/generated/binding_record_params.inc",
    "src/c_api/generated/binding_param_names.inc",
    "src/node_addon/generated/facade_scope.inc",
    "tools/api/address_args.json",
)


def _ooxml_entries() -> list:
    ledger = facade_scope.load()
    return [e for _k, e in facade_scope._ops(ledger, ("op", "list")) if e.get("namespace") == "ooxml"]


class QualifiedTest(unittest.TestCase):
    def test_an_ooxml_op_is_qualified_by_its_ooxml_class(self) -> None:
        ledger = facade_scope.load()
        entries = {e["js"]: e for e in _ooxml_entries()}
        for language, name, expected in (
            ("js", "addFont", "WorkbookOoxml.addFont"),
            ("py", "add_font", "WorkbookOoxml.add_font"),
            ("js", "snapshotRangeXfs", "SheetOoxml.snapshotRangeXfs"),
            ("py", "snapshot_range_xfs", "SheetOoxml.snapshot_range_xfs"),
        ):
            entry = next(e for e in entries.values() if e.get(language) == name)
            self.assertEqual(facade_scope.qualified(entry, language, ledger.collections), [expected])

    def test_a_plain_op_keeps_its_scope_class(self) -> None:
        ledger = facade_scope.load()
        entry = next(e for _k, e in facade_scope._ops(ledger) if e.get("js") == "setText")
        self.assertEqual(facade_scope.qualified(entry, "js", ledger.collections), ["Sheet.setText"])


class GeneratedKeysTest(unittest.TestCase):
    def test_no_generated_table_keys_an_ooxml_op_under_workbook_or_sheet(self) -> None:
        names = {"Workbook": set(), "Sheet": set()}
        for entry in _ooxml_entries():
            for language in facade_scope.LANGUAGES:
                if isinstance(entry.get(language), str):
                    names["Workbook" if entry["scope"] == "workbook" else "Sheet"].add(entry[language])
        self.assertGreater(len(names["Workbook"]), 10)
        self.assertGreater(len(names["Sheet"]), 10)
        for relative in GENERATED:
            text = (REPO_ROOT / relative).read_text(encoding="utf-8")
            for owner, methods in names.items():
                stale = sorted(set(re.findall(rf"""["']{owner}\.({"|".join(sorted(methods))})["']""", text)))
                with self.subTest(file=relative, owner=owner):
                    self.assertEqual(stale, [], f"{relative} keys {owner}.<ooxml op>")

    def test_the_ooxml_rows_are_keyed_under_the_ooxml_class(self) -> None:
        text = (REPO_ROOT / "src/c_api/generated/binding_record_params.inc").read_text(encoding="utf-8")
        self.assertIn('{"WorkbookOoxml.addFont", "record"}', text)
        self.assertNotIn('"Workbook.addFont"', text)
        common = (REPO_ROOT / "packages/npm/common.mjs").read_text(encoding="utf-8")
        self.assertIn("'SheetOoxml.getRangeXfBases'", common)
        self.assertIn("'WorkbookOoxml.addFont'", common)

    def test_the_facade_has_no_fallback_between_a_class_and_its_ooxml_layer(self) -> None:
        common = (REPO_ROOT / "packages/npm/common.mjs").read_text(encoding="utf-8")
        table = re.search(r"\bKEY_FALLBACKS\s*=\s*Object\.freeze\(\{(.*?)\}\)", common, re.S)
        self.assertIsNotNone(table)
        self.assertNotRegex(table.group(1), r"\b(?:Workbook|Sheet)(?:Ooxml)?\s*:")


class NativeLabelTest(unittest.TestCase):
    def test_the_native_argument_name_lookup_has_no_ooxml_retry(self) -> None:
        text = (REPO_ROOT / "src/node_addon/parts/workbook_class.cc").read_text(encoding="utf-8")
        code = "\n".join(line for line in text.splitlines() if not line.lstrip().startswith("//"))
        self.assertNotIn("Ooxml.", code)


if __name__ == "__main__":
    unittest.main()
