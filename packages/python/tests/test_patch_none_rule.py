"""The ``None`` rule of an ``update_*`` method: ``None`` clears only a key its patch record declares clearable, and
on any other key is a ``TypeError`` worded ``<Class.method> <key> must not be None``.

The clearable and non-clearable keys of each record are read from ``tools/api/patch_clear_cases.json``.
"""

from __future__ import annotations

import json
import unittest
from pathlib import Path
from typing import Any, Callable, Dict, Tuple

import formulon
from formulon import CellRect, PageOrientation, TableInput, Workbook

CASES = json.loads((Path(__file__).resolve().parents[3] / "tools" / "api" / "patch_clear_cases.json").read_text())

# A value for each clearable key, stored before `None` clears it.
SEEDS: Dict[str, Dict[str, Any]] = {
    "PageSetupPatch": {"orientation": PageOrientation.LANDSCAPE},
    "HeaderFooterPatch": {key: "&Ctext" for key in CASES["HeaderFooterPatch"]["clearable"]},
    "SheetFormatDefaultsPatch": {"default_column_width_chars": 12.0, "default_row_height_pt": 20.0},
    "SheetProtectionPatch": {
        "algorithm_name": "SHA-512",
        "hash_value": "aA==",
        "salt_value": "cw==",
        "legacy_password_hash": "CC1A",
        "spin_count": 100,
    },
}

# record -> (public call, apply, read)
Apply = Callable[[Workbook, Dict[str, Any]], None]
RECORDS: Dict[str, Tuple[str, Apply, Callable[[Workbook], Any]]] = {
    "IterativeSettingsPatch": (
        "Workbook.update_iterative",
        lambda wb, patch: wb.update_iterative(**patch),
        lambda wb: wb.get_iterative(),
    ),
    "PageSetupPatch": (
        "Sheet.update_page_setup",
        lambda wb, patch: wb.sheet(0).update_page_setup(**patch),
        lambda wb: wb.sheet(0).get_page_setup(),
    ),
    "PageMarginsPatch": (
        "Sheet.update_page_margins",
        lambda wb, patch: wb.sheet(0).update_page_margins(**patch),
        lambda wb: wb.sheet(0).get_page_margins(),
    ),
    "PrintOptionsPatch": (
        "Sheet.update_print_options",
        lambda wb, patch: wb.sheet(0).update_print_options(**patch),
        lambda wb: wb.sheet(0).get_print_options(),
    ),
    "HeaderFooterPatch": (
        "Sheet.update_header_footer",
        lambda wb, patch: wb.sheet(0).update_header_footer(**patch),
        lambda wb: wb.sheet(0).get_header_footer(),
    ),
    "SheetFormatDefaultsPatch": (
        "Sheet.update_format_defaults",
        lambda wb, patch: wb.sheet(0).update_format_defaults(**patch),
        lambda wb: wb.sheet(0).get_format_defaults(),
    ),
    "SheetProtectionPatch": (
        "Sheet.update_sheet_protection",
        lambda wb, patch: wb.sheet(0).update_sheet_protection(**patch),
        lambda wb: wb.sheet(0).get_sheet_protection(),
    ),
}


class NonClearableKeyTest(unittest.TestCase):
    def test_none_on_a_non_clearable_key_is_refused_by_name(self) -> None:
        for record, (call, apply, _read) in RECORDS.items():
            for key in CASES[record]["non_clearable"]:
                with self.subTest(call=call, key=key), Workbook.create_default() as wb:
                    with self.assertRaises(TypeError) as caught:
                        apply(wb, {key: None})
                    self.assertEqual(str(caught.exception), f"{call} {key} must not be None")


class ClearableKeyTest(unittest.TestCase):
    def test_none_on_a_clearable_key_clears_it(self) -> None:
        for record, seed in SEEDS.items():
            call, apply, read = RECORDS[record]
            for key in CASES[record]["clearable"]:
                with self.subTest(call=call, key=key), Workbook.create_default() as wb:
                    apply(wb, {key: seed[key]})
                    stored = getattr(read(wb), key)
                    if key == "spin_count":
                        self.assertEqual(stored, seed[key])
                    else:
                        self.assertIsNotNone(stored)
                    apply(wb, {key: None})
                    # A cleared spin count reads back as its absent value 0.
                    self.assertEqual(getattr(read(wb), key), 0 if key == "spin_count" else None)


class HandleMethodTest(unittest.TestCase):
    def test_table_update_refuses_none(self) -> None:
        with Workbook.create_default() as wb:
            table = wb.sheet(0).add_table(TableInput(range=CellRect(0, 0, 2, 1), name="Sales", columns=["A", "B"]))
            for key in ("range", "header_row", "totals_row", "columns"):
                with self.subTest(key=key), self.assertRaises(TypeError) as caught:
                    table.update(**{key: None})  # type: ignore[arg-type]
                self.assertEqual(str(caught.exception), f"Table.update {key} must not be None")
            for key in ("show_first_column", "show_last_column", "show_row_stripes", "show_column_stripes"):
                with self.subTest(key=key), self.assertRaises(TypeError) as caught:
                    table.update_style_options(**{key: None})  # type: ignore[arg-type]
                self.assertEqual(str(caught.exception), f"Table.update_style_options {key} must not be None")
            table.update_style_options(style_name=None)

    def test_chart_display_areas_refuse_none(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for r in range(4):
                ws.set_number(r, 1, float(r + 1))
            chart = ws.add_chart(formulon.ChartInput(type=formulon.ChartPlotType.BAR, range="Sheet1!B1:B4"))
            for key in ("chart_area", "plot_area"):
                with self.subTest(key=key), self.assertRaises(TypeError) as caught:
                    chart.update_display(**{key: None})  # type: ignore[arg-type]
                self.assertEqual(str(caught.exception), f"Chart.update_display {key} must not be None")
            chart.update_display(style=None)


if __name__ == "__main__":
    unittest.main()
