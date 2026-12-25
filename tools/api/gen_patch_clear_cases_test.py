"""Tests for `gen_patch_clear_cases.py`.

Run: `python3 -m unittest tools/api/gen_patch_clear_cases_test.py`
"""

from __future__ import annotations

import contextlib
import io
import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0, str(Path(__file__).resolve().parent))

import gen_patch_clear_cases as gen  # noqa: E402

DTS = """
export type Patch<T> = { [K in keyof T]?: T[K] | null };
export interface StyleOptions { styleName: string | null; showRowStripes: boolean; }
export type StyleOptionsPatch = Patch<StyleOptions>;
export interface PlainPatch { name?: string; }
"""


HEADER = """
typedef struct {
  uint32_t struct_size;
  fm_patch_op_t style_name_op;
  const char* style_name;
  fm_patch_op_t row_stripes_op;
  int32_t row_stripes;
} fm_style_options_patch_t;
FM_API fm_status_t fm_sheet_update_style_options(fm_workbook_t* wb, const fm_style_options_patch_t* patch);
"""

RENAMED = gen.Exceptions(renamed={("StyleOptionsPatch", "show_row_stripes"): ("row_stripes",)})


def _data(**entries: dict) -> dict:
    return {"schema": 1, "entries": entries}


def _style_data() -> dict:
    return _data(a={"js": "StyleOptionsPatch", "c": "fm_style_options_patch_t", "clearable": ["style_name"]})


def _c_cases(data: dict, header: str = HEADER, exceptions: gen.Exceptions = RENAMED) -> list:
    return gen.c_cases(data, gen.cases(data, DTS), header, exceptions)


class ClearCasesTest(unittest.TestCase):
    def test_alias_and_interface_patch_types(self) -> None:
        data = _data(
            a={"js": "StyleOptionsPatch", "clearable": ["style_name"]},
            b={"js": "PlainPatch", "clearable": []},
        )
        self.assertEqual(
            gen.cases(data, DTS),
            {
                "PlainPatch": {"clearable": [], "non_clearable": ["name"]},
                "StyleOptionsPatch": {"clearable": ["style_name"], "non_clearable": ["show_row_stripes"]},
            },
        )

    def test_empty_value_is_an_empty_list(self) -> None:
        got = gen.cases(_data(a={"js": "PlainPatch", "clearable": None}), DTS)
        self.assertEqual(got["PlainPatch"]["clearable"], [])

    def test_entries_without_clearable_are_skipped(self) -> None:
        self.assertEqual(gen.cases(_data(a={"js": "PlainPatch"}), DTS), {})

    def test_unknown_field_is_refused(self) -> None:
        with self.assertRaises(SystemExit):
            gen.cases(_data(a={"js": "PlainPatch", "clearable": ["nope"]}), DTS)


class CClearCasesTest(unittest.TestCase):
    def test_keys_map_to_their_ops_and_renames(self) -> None:
        self.assertEqual(
            _c_cases(_style_data()),
            [
                gen.CCase(
                    "StyleOptionsPatch",
                    "fm_style_options_patch_t",
                    "show_row_stripes",
                    False,
                    (gen.COp("offsetof(fm_style_options_patch_t, row_stripes_op)", "row_stripes"),),
                ),
                gen.CCase(
                    "StyleOptionsPatch",
                    "fm_style_options_patch_t",
                    "style_name",
                    True,
                    (gen.COp("offsetof(fm_style_options_patch_t, style_name_op)", "style_name"),),
                ),
            ],
        )

    def test_unmapped_key_is_refused(self) -> None:
        with self.assertRaisesRegex(SystemExit, "show_row_stripes has no `show_row_stripes_op`"):
            _c_cases(_style_data(), exceptions=gen.Exceptions())

    def test_record_without_a_struct_is_refused(self) -> None:
        data = _data(a={"js": "StyleOptionsPatch", "clearable": ["style_name"]})
        with self.assertRaisesRegex(SystemExit, "has no `c` struct"):
            _c_cases(data)

    def test_record_without_an_update_path_is_refused(self) -> None:
        header = HEADER.split("FM_API")[0]
        with self.assertRaisesRegex(SystemExit, "no update function and no `via`"):
            _c_cases(_style_data(), header=header)

    def test_record_only_a_getter_takes_has_no_update_path(self) -> None:
        getter = "FM_API fm_status_t fm_sheet_get_style_options(fm_workbook_t* wb, fm_style_options_patch_t* out);\n"
        with self.assertRaisesRegex(SystemExit, "no update function and no `via`"):
            _c_cases(_style_data(), header=HEADER.split("FM_API")[0] + getter)

    def test_stale_exceptions_are_refused(self) -> None:
        stale = [
            gen.Exceptions(renamed={("StyleOptionsPatch", "show_row_stripes"): ("gone",)}),
            gen.Exceptions(
                renamed=RENAMED.renamed, unreachable={("StyleOptionsPatch", "style_name"): "has an op after all"}
            ),
            gen.Exceptions(renamed=RENAMED.renamed, unreachable={("PlainPatch", "name"): "no such record"}),
            gen.Exceptions(renamed=RENAMED.renamed, via={"PlainPatch": ("fm_style_options_patch_t", "plain")}),
            gen.Exceptions(renamed=RENAMED.renamed, nested=(("StyleOptionsPatch", "style_name"),)),
        ]
        for exceptions in stale:
            with self.subTest(exceptions=exceptions), self.assertRaisesRegex(SystemExit, "stale exception"):
                _c_cases(_style_data(), exceptions=exceptions)

    def test_check_fails_on_a_stale_inc(self) -> None:
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "names.yaml").write_text(json.dumps(_style_data()), encoding="utf-8")
            (root / "formulon.d.ts").write_text(DTS, encoding="utf-8")
            (root / "formulon_c.h").write_text(HEADER, encoding="utf-8")
            inc = root / "patch_clear_cases.inc"
            args = ["--ledger", str(root / "names.yaml"), "--dts", str(root / "formulon.d.ts")]
            args += ["--header", str(root / "formulon_c.h"), "--output", str(root / "cases.json")]
            args += ["--c-output", str(inc)]
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(gen.main([*args, "--write"], RENAMED), 0)
                self.assertEqual(gen.main([*args, "--check"], RENAMED), 0)
                inc.write_text(inc.read_text(encoding="utf-8").replace('"style_name", 1,', '"style_name", 0,'))
                self.assertEqual(gen.main([*args, "--check"], RENAMED), 1)


if __name__ == "__main__":
    unittest.main()
