"""``None`` on a required field of a whole record is a ``TypeError``: ``<call> <path> is required``.

A ``None`` or non-record argument, and a ``None`` element of an array of records, are a ``TypeError`` too, and
``TableStyle.elements`` of ``None`` is no elements.
"""

from __future__ import annotations

import json
import unittest
from pathlib import Path
from typing import Any, Callable, Dict, List, Tuple

from formulon import (
    CellStyle,
    CfColorScaleInput,
    CfColorScaleRuleInput,
    CfIconSetInput,
    CfIconSetRuleInput,
    CfValueObject,
    CfValueObjectType,
    CommentInput,
    DataValidationInput,
    DxfInput,
    Fill,
    GradientFill,
    IconSetName,
    MentionInput,
    PersonInput,
    PhoneticRun,
    ProtectedRangeInput,
    Sheet,
    TableInput,
    TableStyle,
    TableStyleElement,
    TableStyleElementType,
    ThemeColorsInput,
    ThreadedCommentInput,
    ValidationType,
    Workbook,
)


def _person(ws: Sheet) -> str:
    return ws.workbook.add_person(PersonInput(display_name="Bob"))


# Each row passes a record whose one required field is ``None``; the message names that field.
ROWS: List[Tuple[str, Callable[[Sheet], Any]]] = [
    (
        "Sheet.add_validation validation.ranges",
        lambda ws: ws.add_validation(DataValidationInput(type=ValidationType.WHOLE, ranges=None)),  # type: ignore[arg-type]
    ),
    ("Sheet.set_comment comment.text", lambda ws: ws.set_comment("A1", CommentInput(text=None))),  # type: ignore[arg-type]
    (
        "Sheet.add_threaded_comment comment.person_id",
        lambda ws: ws.add_threaded_comment(ThreadedCommentInput(person_id=None, text="hi")),  # type: ignore[arg-type]
    ),
    (
        "Sheet.add_threaded_comment comment.text",
        lambda ws: ws.add_threaded_comment(ThreadedCommentInput(person_id=_person(ws), text=None)),  # type: ignore[arg-type]
    ),
    (
        "Sheet.add_threaded_comment comment.mentions[0].person_id",
        lambda ws: ws.add_threaded_comment(
            ThreadedCommentInput(
                person_id=_person(ws),
                text="hi @Bob",
                mentions=[MentionInput(person_id=None, start=3, end=7)],  # type: ignore[arg-type]
            )
        ),
    ),
    (
        "Sheet.add_protected_range input.name",
        lambda ws: ws.add_protected_range(ProtectedRangeInput(name=None, ranges="A1:B2")),  # type: ignore[arg-type]
    ),
    (
        "Sheet.update_threaded_comment mentions[0].person_id",
        lambda ws: ws.update_threaded_comment(
            ws.add_threaded_comment(ThreadedCommentInput(person_id=_person(ws), text="hi @Bob")),
            mentions=[MentionInput(person_id=None, start=3, end=7)],  # type: ignore[arg-type]
        ),
    ),
    ("Sheet.add_table input.name", lambda ws: ws.add_table(TableInput(range="A1:B3", name=None))),  # type: ignore[arg-type]
    (
        "Workbook.set_theme_colors colors.colors",
        lambda ws: ws.workbook.set_theme_colors(ThemeColorsInput(colors=None)),  # type: ignore[arg-type]
    ),
    (
        "Workbook.set_cell_style record.name",
        lambda ws: ws.workbook.set_cell_style(CellStyle(name=None)),  # type: ignore[arg-type]
    ),
    (
        "Workbook.add_person person.display_name",
        lambda ws: ws.workbook.add_person(PersonInput(display_name=None)),  # type: ignore[arg-type]
    ),
    (
        "Sheet.set_cell_phonetic_runs runs[0].text",
        lambda ws: ws.set_cell_phonetic_runs("A1", [PhoneticRun(0, 1, None)]),  # type: ignore[arg-type]
    ),
]

_COLORS = ["#FF0000", "#00FF00"]
_MIN = CfValueObject(CfValueObjectType.MIN)
_MAX = CfValueObject(CfValueObjectType.MAX)
_PERCENT = CfValueObject(CfValueObjectType.PERCENT, "33")
_STOPS = Fill(gradient=GradientFill(stops=[None]))  # type: ignore[list-item]


def _icon_set(**given: Any) -> CfIconSetRuleInput:
    fields: Any = {
        "name": IconSetName.THREE_ARROWS,
        "thresholds": [_PERCENT, CfValueObject(CfValueObjectType.PERCENT, "67")],
    }
    fields.update(given)
    return CfIconSetRuleInput(ranges="A1:A5", icon_set=CfIconSetInput(**fields))


_NULL_ELEMENT_CASES = json.loads(
    (Path(__file__).resolve().parents[3] / "tools" / "api" / "null_element_cases.json").read_text(encoding="utf-8")
)

# The Python call of each ``py.call`` key of the shared table; each puts ``None`` at index 0 of the case's array.
PY_CALLS: Dict[str, Callable[[Sheet], Any]] = {
    "add_fill": lambda ws: ws.workbook.ooxml.add_fill(_STOPS),
    "set_fill": lambda ws: ws.workbook.ooxml.set_fill(0, _STOPS),
    "add_dxf": lambda ws: ws.workbook.ooxml.add_dxf(DxfInput(fill=_STOPS)),
    "set_table_style": lambda ws: ws.workbook.set_table_style(
        TableStyle(name="Style1", elements=[None])  # type: ignore[list-item]
    ),
    "set_theme_colors": lambda ws: ws.workbook.set_theme_colors(
        ThemeColorsInput(colors=[None, *([0xFF000000] * 11)])  # type: ignore[list-item]
    ),
    "set_cell_phonetic_runs": lambda ws: ws.set_cell_phonetic_runs("A1", [None]),  # type: ignore[list-item]
    "add_cf_rule_color_scale_threshold": lambda ws: ws.add_cf_rule(
        CfColorScaleRuleInput(
            ranges="A1:A5",
            color_scale=CfColorScaleInput(thresholds=[None, _MAX], colors=_COLORS),  # type: ignore[list-item]
        )
    ),
    "add_cf_rule_icon_set_threshold": lambda ws: ws.add_cf_rule(_icon_set(thresholds=[None, _PERCENT])),  # type: ignore[list-item]
    "add_cf_rule_icon_set_icon": lambda ws: ws.add_cf_rule(_icon_set(icons=[None])),  # type: ignore[list-item]
}


def _update_icons(ws: Sheet) -> Any:
    ws.add_cf_rule(_icon_set())
    return ws.update_cf_rule(0, icon_set={"icons": [None]})


# Rows the shared table does not hold: a later index, and a patch.
ELEMENT_ROWS: List[Tuple[str, Callable[[Sheet], Any]]] = [
    (
        "Workbook.set_table_style style.elements[1] must be a TableStyleElement",
        lambda ws: ws.workbook.set_table_style(
            TableStyle(name="Style1", elements=[TableStyleElement(TableStyleElementType.WHOLE_TABLE), None])  # type: ignore[list-item]
        ),
    ),
    ("Sheet.update_cf_rule icon_set.icons[0] must be a CfIcon", _update_icons),
]

# Each row passes ``None`` for a whole-record argument; the message names the record type it takes.
GUARD_ROWS: List[Tuple[str, Callable[[Sheet], Any]]] = [
    ("WorkbookOoxml.add_font record must be a Font", lambda ws: ws.workbook.ooxml.add_font(None)),  # type: ignore[arg-type]
    ("WorkbookOoxml.set_font record must be a Font", lambda ws: ws.workbook.ooxml.set_font(0, None)),  # type: ignore[arg-type]
    ("WorkbookOoxml.add_fill record must be a Fill", lambda ws: ws.workbook.ooxml.add_fill(None)),  # type: ignore[arg-type]
    ("WorkbookOoxml.set_fill record must be a Fill", lambda ws: ws.workbook.ooxml.set_fill(0, None)),  # type: ignore[arg-type]
    (
        "Workbook.set_defined_name defined_name must be a DefinedNameInput",
        lambda ws: ws.workbook.set_defined_name(None),  # type: ignore[arg-type]
    ),
    (
        "Workbook.set_defined_name defined_name must be a DefinedNameInput",
        lambda ws: ws.workbook.set_defined_name(5),  # type: ignore[arg-type]
    ),
    ("Workbook.set_cell_style record must be a CellStyle", lambda ws: ws.workbook.set_cell_style(None)),  # type: ignore[arg-type]
    ("Workbook.set_table_style style must be a TableStyle", lambda ws: ws.workbook.set_table_style(None)),  # type: ignore[arg-type]
    ("Sheet.add_cf_rule rule must be a ConditionalFormatInput", lambda ws: ws.add_cf_rule(None)),  # type: ignore[arg-type]
    ("Sheet.add_validation validation must be a DataValidationInput", lambda ws: ws.add_validation(None)),  # type: ignore[arg-type]
    (
        "Sheet.add_threaded_comment comment must be a ThreadedCommentInput",
        lambda ws: ws.add_threaded_comment(None),  # type: ignore[arg-type]
    ),
]


class RequiredRecordFieldTests(unittest.TestCase):
    def test_none_on_a_required_field_is_required(self) -> None:
        for path, call in ROWS:
            with self.subTest(path=path), Workbook.create_default() as wb:
                with self.assertRaises(TypeError) as caught:
                    call(wb.sheet(0))
                self.assertEqual(str(caught.exception), f"{path} is required")

    def test_none_element_of_an_array_of_records_is_refused(self) -> None:
        for message, call in ELEMENT_ROWS:
            with self.subTest(message=message), Workbook.create_default() as wb:
                with self.assertRaises(TypeError) as caught:
                    call(wb.sheet(0))
                self.assertEqual(str(caught.exception), message)

    def test_none_element_of_the_shared_cases_is_refused(self) -> None:
        cases = [c for c in _NULL_ELEMENT_CASES["cases"] if c["py"] is not None]
        self.assertTrue(cases, "the table holds no Python case")
        for case in cases:
            with self.subTest(case=case["id"]), Workbook.create_default() as wb:
                with self.assertRaises(TypeError) as caught:
                    PY_CALLS[case["py"]["call"]](wb.sheet(0))
                self.assertEqual(str(caught.exception), case["py"]["message"])

    def test_none_or_non_record_argument_is_refused(self) -> None:
        for message, call in GUARD_ROWS:
            with self.subTest(message=message), Workbook.create_default() as wb:
                with self.assertRaises(TypeError) as caught:
                    call(wb.sheet(0))
                self.assertEqual(str(caught.exception), message)

    def test_table_style_elements_none_reads_as_no_elements(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_table_style(TableStyle(name="Plain", elements=None))  # type: ignore[arg-type]
            style = wb.get_table_style("Plain")
            assert style is not None
            self.assertEqual(style.elements, [])


if __name__ == "__main__":
    unittest.main()
