#!/usr/bin/env python3
"""Fixture tests for the sheet-kind-guard check.

Run from the repo root: `python3 -m tools.dev.binding_drift.sheet_kind_guard_test`.
"""

from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from tools.dev.binding_drift.sheet_kind_guard import check_sheet_kind_guard

ENTRIES = {
    "kind.get": {"kind": "op", "scope": "sheet", "c": "fm_sheet_get_kind", "sheet_kinds": "all"},
    "value.get": {"kind": "op", "scope": "sheet", "c": "fm_sheet_get_value", "sheet_kinds": "worksheet"},
    "merge.get_count": {
        "kind": "op",
        "scope": "sheet",
        "c": "fm_sheet_get_merge_count",
        "sheet_kinds": "worksheet_or_chartsheet",
    },
    "gone": {"kind": "op", "scope": "sheet", "c": "fm_sheet_gone", "drop": {"c": "fm_sheet_gone"}},
}

GUARD = "  if (auto rc = check_sheet_use(wb, sheet_index, SheetUse::%s); rc != 0) {\n    return rc;\n  }\n"


def source(kind_guard: str = "", value_use: str = "kWorksheet", count_use: str = "kWorksheetOrChartsheet") -> str:
    return (
        'extern "C" fm_status_t fm_sheet_get_kind(const fm_workbook_t* wb, size_t sheet_index, int32_t* out) {\n'
        + kind_guard
        + "  return 0;\n}\n\n"
        + 'extern "C" fm_status_t fm_sheet_get_value(const fm_workbook_t* wb, size_t sheet_index, fm_value_t* out) {\n'
        + (GUARD % value_use if value_use else "")
        + "  return 0;\n}\n\n"
        + 'extern "C" fm_status_t fm_sheet_get_merge_count(const fm_workbook_t* wb, size_t sheet_index, size_t* n) {\n'
        + (GUARD % count_use if count_use else "")
        + "  return 0;\n}\n"
    )


def run(text: str) -> list:
    with TemporaryDirectory() as tmp:
        parts = Path(tmp) / "parts"
        parts.mkdir()
        (Path(tmp) / "generated").mkdir()
        (parts / "a.cpp").write_text(text, encoding="utf-8")
        return check_sheet_kind_guard(Path(tmp), ENTRIES)


class SheetKindGuardTest(unittest.TestCase):
    def test_matching_bodies_pass(self) -> None:
        self.assertEqual(run(source()), [])

    def test_all_entry_with_a_guard_fails(self) -> None:
        problems = run(source(kind_guard=GUARD % "kWorksheet"))
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_sheet_get_kind", problems[0])

    def test_combined_sheet_check_counts_as_the_guard(self) -> None:
        combined = "  if (auto rc = check_sheet(wb, sheet_index, SheetUse::%s); rc != 0) {\n    return rc;\n  }\n"
        text = source().replace(GUARD % "kWorksheet", combined % "kWorksheet")
        self.assertIn("check_sheet(wb", text)
        self.assertEqual(run(text), [])
        self.assertEqual(len(run(text.replace("SheetUse::kWorksheet)", "SheetUse::kChartsheet)"))), 1)

    def test_cell_and_area_checks_count_as_the_guard(self) -> None:
        tail = "; rc != 0) {\n    return rc;\n  }\n"
        cell = "  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::%s, row, col)" + tail
        area = "  if (auto rc = check_sheet_area(wb, sheet_index, SheetUse::%s, *rect)" + tail
        text = (
            source()
            .replace(GUARD % "kWorksheet", cell % "kWorksheet")
            .replace(GUARD % "kWorksheetOrChartsheet", area % "kWorksheetOrChartsheet")
        )
        self.assertIn("check_sheet_cell(wb", text)
        self.assertIn("check_sheet_area(wb", text)
        self.assertEqual(run(text), [])
        self.assertEqual(len(run(text.replace("SheetUse::kWorksheet,", "SheetUse::kChartsheet,"))), 1)

    def test_variable_kind_is_not_a_guard(self) -> None:
        for form in (
            "check_sheet_use(wb, sheet_index, use)",
            "check_sheet_cell(wb, sheet_index, use, row, col)",
            "check_sheet_area(wb, sheet_index, use, *rect)",
        ):
            variable = "  if (auto rc = %s; rc != 0) {\n    return rc;\n  }\n" % form
            problems = run(source().replace(GUARD % "kWorksheet", variable))
            self.assertEqual(len(problems), 1, form)
            self.assertIn("fm_sheet_get_value", problems[0])

    def test_missing_guard_fails(self) -> None:
        problems = run(source(value_use=""))
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_sheet_get_value", problems[0])

    def test_wrong_enumerator_fails(self) -> None:
        problems = run(source(count_use="kWorksheet"))
        self.assertEqual(len(problems), 1)
        self.assertIn("kWorksheetOrChartsheet", problems[0])

    def test_chartsheet_entry_needs_its_enumerator(self) -> None:
        entries = {
            "protection.set": {
                "kind": "op",
                "scope": "sheet",
                "c": "fm_sheet_set_chartsheet_protection",
                "sheet_kinds": "chartsheet",
            }
        }
        body = (
            'extern "C" fm_status_t fm_sheet_set_chartsheet_protection(fm_workbook_t* wb, size_t sheet_index) {\n%s}\n'
        )
        for use, expected in (("kChartsheet", 0), ("kWorksheet", 1)):
            with TemporaryDirectory() as tmp:
                (Path(tmp) / "parts").mkdir()
                (Path(tmp) / "generated").mkdir()
                (Path(tmp) / "parts" / "a.cpp").write_text(body % (GUARD % use), encoding="utf-8")
                self.assertEqual(len(check_sheet_kind_guard(Path(tmp), entries)), expected, use)

    def _helper_case(self, value_body: str, files: dict) -> list:
        text = source().replace(GUARD % "kWorksheet", value_body)
        with TemporaryDirectory() as tmp:
            parts = Path(tmp) / "parts"
            parts.mkdir()
            (Path(tmp) / "generated").mkdir()
            (parts / "a.cpp").write_text(text + files.pop("a.cpp", ""), encoding="utf-8")
            for name, body in files.items():
                (parts / name).write_text(body, encoding="utf-8")
            return check_sheet_kind_guard(Path(tmp), ENTRIES)

    _ROW_COL = (
        "\nnamespace {\n// A row or column edit.\n"
        "fm_status_t row_col_edit(fm_workbook_t* wb, std::size_t sheet_index, int first) {\n"
        + GUARD % "kWorksheet"
        + "  return 0;\n}\n}  // namespace\n"
    )

    def test_a_listed_helper_in_the_same_file_is_the_guard(self) -> None:
        self.assertEqual(
            self._helper_case("  return row_col_edit(wb, sheet_index, 1);\n", {"a.cpp": self._ROW_COL}), []
        )

    def test_a_static_or_template_helper_is_the_guard(self) -> None:
        static = "static fm_status_t prepare_hyperlink(fm_workbook_t* wb, std::size_t sheet_index) {\n"
        template = "template <typename Patch>\nfm_status_t patch_entry(const fm_workbook_t* wb, std::size_t sheet_index,\n    const Patch* patch) {\n"
        for head, call in (
            (static, "  if (auto rc = prepare_hyperlink(wb, sheet_index); rc != 0) return rc;\n"),
            (template, "  if (auto rc = patch_entry(wb, sheet_index, patch); rc != 0) return rc;\n"),
        ):
            helper = "\n" + head + GUARD % "kWorksheet" + "  return 0;\n}\n"
            self.assertEqual(self._helper_case(call, {"a.cpp": helper}), [], head)

    def test_a_listed_helper_defined_in_one_other_file_is_the_guard(self) -> None:
        other = (
            "namespace formulon::c_api::parts {\n"
            "fm_status_t pivot_table_edit(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {\n"
            + GUARD % "kWorksheet"
            + "  return 0;\n}\n}  // namespace formulon::c_api::parts\n"
        )
        call = "  return parts::pivot_table_edit(wb, sheet_index, 0);\n"
        self.assertEqual(self._helper_case(call, {"pivot.cpp": other}), [])
        self.assertEqual(len(self._helper_case(call, {"pivot.cpp": other, "pivot2.cpp": other})), 1)

    def test_an_unlisted_helper_is_not_the_guard(self) -> None:
        helper = self._ROW_COL.replace("row_col_edit", "row_col_shift")
        problems = self._helper_case("  return row_col_shift(wb, sheet_index, 1);\n", {"a.cpp": helper})
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_sheet_get_value", problems[0])

    def test_a_helper_named_only_in_a_comment_is_not_the_guard(self) -> None:
        problems = self._helper_case(
            "  // row_col_edit(wb, sheet_index, 1) is not used here\n  return 0;\n", {"a.cpp": self._ROW_COL}
        )
        self.assertEqual(len(problems), 1)

    def test_a_helper_is_followed_one_level_only(self) -> None:
        outer = "\nfm_status_t cell_shift_edit(fm_workbook_t* wb, std::size_t sheet_index) {\n  return row_col_edit(wb, sheet_index, 1);\n}\n"
        problems = self._helper_case("  return cell_shift_edit(wb, sheet_index);\n", {"a.cpp": self._ROW_COL + outer})
        self.assertEqual(len(problems), 1)

    def test_an_overloaded_helper_is_not_the_guard(self) -> None:
        overload = self._ROW_COL.replace("int first)", "long first)")
        problems = self._helper_case(
            "  return row_col_edit(wb, sheet_index, 1);\n", {"a.cpp": self._ROW_COL + overload}
        )
        self.assertEqual(len(problems), 1)

    def test_an_entry_guarding_beside_its_helper_guards_twice(self) -> None:
        call = GUARD % "kWorksheet" + "  return row_col_edit(wb, sheet_index, 1);\n"
        problems = self._helper_case(call, {"a.cpp": self._ROW_COL})
        self.assertEqual(len(problems), 1)
        self.assertIn("kWorksheet', 'kWorksheet", problems[0])

    def test_missing_body_fails(self) -> None:
        problems = run(source().replace("fm_sheet_get_merge_count", "fm_sheet_get_other"))
        self.assertEqual(len(problems), 1)
        self.assertIn("fm_sheet_get_merge_count", problems[0])


if __name__ == "__main__":
    unittest.main()
