"""Unit tests for check_label_classes.py."""

from __future__ import annotations

import re
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_label_classes as check  # noqa: E402

_OWNERS = {
    "addFont": frozenset({"WorkbookOoxml"}),
    "getRangeXfBases": frozenset({"SheetOoxml"}),
    "setText": frozenset({"Sheet"}),
    "setCalcMode": frozenset({"Workbook"}),
    "update": frozenset({"Drawing", "Picture", "Chart", "Table"}),
    "evaluateFormula": frozenset({"Formulon", "Sheet"}),
}
_BASES = {"Picture": "Drawing", "Chart": "Drawing"}

_COMMON = """
const KEY_FALLBACKS = Object.freeze({
  Picture: ['Drawing'],
  Chart: ['Drawing'],
});
  for (const cls of [Drawing, Picture, Chart]) installErrorLabels(cls.prototype, drawingClassName);
"""
_NATIVE = "return formulon::binding::param_name(label, index);\n"


def _findings(path: str, text: str) -> list:
    return check.check_source(path, text, _OWNERS)


class SourceTest(unittest.TestCase):
    def test_a_label_naming_the_wrong_class_is_refused(self) -> None:
        for text in (
            'JsNarrowNumericReader reader("Sheet.getRangeXfBases");',
            'xml_set(h, s, xml, f, "Workbook.addFont record must be an object");',
            "const where = 'Sheet.addFont';",
            "const where = `Workbook.getRangeXfBases`;",
        ):
            with self.subTest(text=text):
                self.assertEqual(len(_findings("x.cpp", text)), 1)

    def test_a_label_naming_the_owner_is_accepted(self) -> None:
        for text in (
            'JsNarrowNumericReader reader("SheetOoxml.getRangeXfBases");',
            "const where = 'WorkbookOoxml.addFont';",
            '"Sheet.setText value must be a string"',
            '{"Formulon.evaluateFormula", "formula"},',
        ):
            with self.subTest(text=text):
                self.assertEqual(_findings("x.cpp", text), [])

    def test_the_finding_names_the_line_the_literal_and_the_owners(self) -> None:
        text = 'int x;\nreader("Sheet.addFont");\n'
        self.assertEqual(_findings("x.cpp", text), [(2, "Sheet.addFont", frozenset({"WorkbookOoxml"}))])

    def test_a_method_no_op_publishes_and_a_word_that_is_no_class_are_ignored(self) -> None:
        self.assertEqual(_findings("x.cpp", 'f("Sheet.somethingElse");'), [])
        self.assertEqual(_findings("x.cpp", 'f("HostCall.addFont");'), [])

    def test_only_the_start_of_a_string_literal_is_a_label(self) -> None:
        self.assertEqual(_findings("x.cpp", 'f("see Sheet.addFont for details");'), [])

    def test_comments_and_docstrings_are_not_scanned(self) -> None:
        self.assertEqual(_findings("x.mjs", "// `Sheet.addFont` is the old name\n"), [])
        self.assertEqual(_findings("x.mjs", " * uses 'Sheet.addFont'\n"), [])
        self.assertEqual(_findings("x.mjs", "f(); // 'Sheet.addFont'\n"), [])
        self.assertEqual(_findings("x.py", '"""\nSheet.addFont\n"""\n'), [])
        self.assertEqual(len(_findings("x.py", 'label = "Sheet.addFont"\n')), 1)


class OwnersTest(unittest.TestCase):
    def test_an_ooxml_op_is_owned_by_its_ooxml_class_alone(self) -> None:
        owners = check.owners_by_method(check.facade_scope.load())
        self.assertEqual(owners["addFont"], frozenset({"WorkbookOoxml"}))
        self.assertEqual(owners["add_font"], frozenset({"WorkbookOoxml"}))
        self.assertEqual(owners["snapshotRangeXfs"], frozenset({"SheetOoxml"}))
        self.assertIn("Sheet", owners["setText"])
        self.assertNotIn("SheetOoxml", owners["setText"])

    def test_a_base_class_method_is_also_its_subclasses(self) -> None:
        owners = check.owners_by_method(check.facade_scope.load())
        self.assertLessEqual({"Picture", "Chart", "Shape", "Slicer"}, owners["setZOrder"])
        self.assertLessEqual({"Drawing", "Picture", "Chart", "Shape", "Slicer"}, owners["getDrawingProperties"])


class BasePairingTest(unittest.TestCase):
    def test_a_base_label_with_its_relabel_entries_is_accepted(self) -> None:
        self.assertEqual(check.check_base_pairing(_COMMON, _BASES), [])
        texts = {"x.inc": '{"Drawing.update", "patch"},'}
        self.assertEqual(check.check_texts(texts, _COMMON, _NATIVE, _OWNERS, _BASES), [])

    def test_a_base_label_without_a_relabel_entry_is_refused(self) -> None:
        no_fallback = _COMMON.replace("  Chart: ['Drawing'],\n", "")
        self.assertEqual(check.check_base_pairing(no_fallback, _BASES), ["KEY_FALLBACKS does not map Chart to Drawing"])
        no_labels = _COMMON.replace("installErrorLabels(cls.prototype, drawingClassName)", "noop()")
        self.assertEqual(len(check.check_base_pairing(no_labels, _BASES)), 2)
        texts = {"x.inc": '{"Drawing.update", "patch"},'}
        found = check.check_texts(texts, no_labels, _NATIVE, _OWNERS, _BASES)
        self.assertEqual(len(found), 2)
        self.assertTrue(all(f.startswith(check.COMMON_MJS) for f in found), found)

    def test_a_tree_without_a_base_label_needs_no_pairing(self) -> None:
        texts = {"x.inc": '{"Chart.update", "patch"},'}
        self.assertEqual(check.check_texts(texts, "", _NATIVE, _OWNERS, _BASES), [])


class NativeLabelTest(unittest.TestCase):
    def test_a_retry_under_an_ooxml_class_is_refused(self) -> None:
        retry = '  name = formulon::binding::param_name("SheetOoxml." + label.substr(6), index);\n'
        found = check.check_texts({}, _COMMON, retry, _OWNERS, _BASES)
        self.assertEqual(len(found), 1)
        self.assertIn(check.NATIVE_LABELS, found[0])
        self.assertEqual(check.check_texts({}, _COMMON, _NATIVE, _OWNERS, _BASES), [])


_CLASSES = ("Workbook", "Sheet", "WorkbookOoxml", "SheetOoxml")
_REAL_COMMON = (check.REPO_ROOT / check.COMMON_MJS).read_text(encoding="utf-8")


class OwnerRowTest(unittest.TestCase):
    def test_the_real_facade_rows_pair_each_class_with_its_own_name(self) -> None:
        self.assertEqual(check.check_owner_rows(_REAL_COMMON, _CLASSES), [])

    def test_an_ooxml_row_that_names_its_base_class_is_refused(self) -> None:
        for owner in ("WorkbookOoxml", "SheetOoxml"):
            bare = owner.removesuffix("Ooxml")
            text = re.sub(rf"\[(\s*)'{owner}',(\s*){owner}\b", rf"[\1'{bare}',\2{owner}", _REAL_COMMON)
            self.assertNotEqual(text, _REAL_COMMON)
            problems = check.check_owner_rows(text, _CLASSES)
            self.assertTrue(any(f"class {owner} names its owner '{bare}'" in p for p in problems), problems)

    def test_the_forwarder_facade_flag_must_list_the_ooxml_classes(self) -> None:
        text = _REAL_COMMON.replace("'WorkbookOoxml', 'SheetOoxml'].includes(owner)", "].includes(owner)")
        self.assertIn(
            "installForwarders does not treat WorkbookOoxml as a facade class", check.check_owner_rows(text, _CLASSES)
        )


class BuiltLabelTest(unittest.TestCase):
    def test_a_label_built_from_a_class_word_and_an_ooxml_method_is_refused(self) -> None:
        for text in (
            'return formulon::binding::field_path("Workbook", "addFont");',
            'auto label = std::string("Sheet") + ".getRangeXfBases";',
            'auto label = "Sheet" + ".getRangeXfBases";',
            'auto label = "Workbook." + "addFont";',
            'return formulon::binding::field_path(\n    "Workbook",\n    "addFont");',
        ):
            with self.subTest(text=text):
                self.assertEqual(len(_findings("x.cc", text)), 1)

    def test_a_built_label_naming_the_owner_or_a_variable_is_accepted(self) -> None:
        for text in (
            'return formulon::binding::field_path("WorkbookOoxml", "addFont");',
            'auto label = std::string("Sheet") + ".setText";',
            "return formulon::binding::field_path(owner, name);",
        ):
            with self.subTest(text=text):
                self.assertEqual(_findings("x.cc", text), [])

    def test_the_line_of_a_built_label_counts_comment_lines(self) -> None:
        text = '// c\n// c\nauto l = std::string("Sheet") + ".addFont";\n'
        self.assertEqual([f[0] for f in _findings("x.cc", text)], [3])


class RepositoryTest(unittest.TestCase):
    def test_every_label_of_the_binding_sources_names_its_owner(self) -> None:
        self.assertEqual(check.check_tree(), [])


if __name__ == "__main__":
    unittest.main()
