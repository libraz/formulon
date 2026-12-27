"""``None`` on a defaulted field of a whole input record stores what omitting the field stores."""

from __future__ import annotations

import dataclasses
import unittest
from typing import Any, Callable

from formulon import (
    Border,
    BorderSide,
    CellStyle,
    CellXfInput,
    DataValidationInput,
    DefinedNameInput,
    Fill,
    Font,
    GradientFill,
    GradientStop,
    PageBreakInput,
    PersonInput,
    ProtectedRangeInput,
    SheetSelectionInput,
    TableInput,
    TableStyle,
    TableStyleElement,
    TableStyleElementType,
    ThreadedCommentInput,
    ValidationType,
    Workbook,
    WorkbookProtectionInput,
)

PERSON = "{11111111-1111-1111-1111-111111111111}"
COMMENT = "{22222222-2222-2222-2222-222222222222}"


class NoneTakesDefaultTests(unittest.TestCase):
    def assert_same_as_omitted(self, store: Callable[[Workbook, bool], Any]) -> None:
        """``store(wb, explicit_none)`` writes one record and returns it as read back."""
        results = []
        for explicit_none in (False, True):
            with Workbook.create_default() as wb:
                results.append(store(wb, explicit_none))
        self.assertEqual(results[0], results[1])

    def test_page_breaks(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = dict(first=None, last=None, manual=None) if explicit_none else {}
            ws.set_row_break(5, PageBreakInput(**nones))
            ws.set_column_break(3, PageBreakInput(**nones))
            return ws.list_row_breaks(), ws.list_column_breaks()

        self.assert_same_as_omitted(store)

    def test_protected_range_spin_count(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = dict(spin_count=None) if explicit_none else {}
            ws.add_protected_range(ProtectedRangeInput(name="r", ranges="A1:B2", **nones))
            return ws.list_protected_ranges()

        self.assert_same_as_omitted(store)

    def test_selection_ranges(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = dict(ranges=None) if explicit_none else {}
            ws.set_selection(SheetSelectionInput(active="B2", **nones))
            return ws.get_selection()

        self.assert_same_as_omitted(store)

    def test_threaded_comment_done_and_mentions(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            wb.add_person(PersonInput(id=PERSON, display_name="Alice"))
            ws = wb.sheet(0)
            nones: Any = dict(done=None, mentions=None) if explicit_none else {}
            ws.add_threaded_comment(ThreadedCommentInput(person_id=PERSON, text="hi", id=COMMENT, **nones))
            return [dataclasses.replace(c, created=None) for c in ws.list_threaded_comments()]

        self.assert_same_as_omitted(store)

    def test_validation_operator_and_error_style(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = (
                dict(
                    operator=None,
                    error_style=None,
                    allow_blank=None,
                    show_input_message=None,
                    show_error_message=None,
                    show_in_cell_dropdown=None,
                )
                if explicit_none
                else {}
            )
            ws.add_validation(
                DataValidationInput(type=ValidationType.WHOLE, ranges="A1", formula1="1", formula2="9", **nones)
            )
            return [dataclasses.replace(v, id="") for v in ws.list_validations()]

        self.assert_same_as_omitted(store)

    def test_cell_xf_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = (
                dict(
                    apply_number_format=None,
                    apply_font=None,
                    apply_fill=None,
                    apply_border=None,
                    apply_alignment=None,
                    apply_protection=None,
                    quote_prefix=None,
                    style_xf_index=None,
                )
                if explicit_none
                else {}
            )
            record = CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=2, **nones)
            index = wb.ooxml.add_cell_xf(record)
            wb.ooxml.set_cell_xf(index, record)
            style_index = wb.ooxml.add_cell_style_xf(record)
            wb.ooxml.set_cell_style_xf(style_index, record)
            return wb.ooxml.get_cell_xf(index), wb.ooxml.get_cell_style_xf(style_index)

        self.assert_same_as_omitted(store)

    def test_font_enums(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(underline=None, vert_align=None, scheme=None) if explicit_none else {}
            return wb.ooxml.get_font(wb.ooxml.add_font(Font(name="Arial", size_pt=12.0, **nones)))

        self.assert_same_as_omitted(store)

    def test_fill_pattern_and_colors(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(pattern=None, foreground=None, background=None) if explicit_none else {}
            return wb.ooxml.get_fill(wb.ooxml.add_fill(Fill(**nones)))

        self.assert_same_as_omitted(store)

    def test_border_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            side: Any = dict(style=None, color=None) if explicit_none else {}
            flags: Any = dict(diagonal_up=None, diagonal_down=None) if explicit_none else {}
            return wb.ooxml.get_border(wb.ooxml.add_border(Border(left=BorderSide(**side), **flags)))

        self.assert_same_as_omitted(store)

    def test_fill_gradient_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            gradient: Any = dict(type=None, angle_deg=None, left=None, right=None, top=None, bottom=None)
            stop: Any = dict(position=None, color=None)
            if not explicit_none:
                gradient, stop = {}, {}
            fill = Fill(gradient=GradientFill(stops=[GradientStop(**stop)], **gradient))
            return wb.ooxml.get_fill(wb.ooxml.add_fill(fill))

        self.assert_same_as_omitted(store)

    def test_table_style_flags(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(pivot=None, table=None) if explicit_none else {}
            size: Any = dict(size=None) if explicit_none else {}
            element = TableStyleElement(type=TableStyleElementType.HEADER_ROW, **size)
            wb.set_table_style(TableStyle(name="Mine", elements=[element], **nones))
            return wb.get_table_style("Mine")

        self.assert_same_as_omitted(store)

    def test_workbook_protection_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = (
                dict(lock_structure=None, lock_revision=None, workbook_spin_count=None, revisions_spin_count=None)
                if explicit_none
                else {}
            )
            wb.set_workbook_protection(WorkbookProtectionInput(lock_windows=True, **nones))
            return wb.get_workbook_protection()

        self.assert_same_as_omitted(store)

    def test_defined_name_hidden(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(hidden=None) if explicit_none else {}
            wb.set_defined_name(DefinedNameInput(name="Rate", formula="1", **nones))
            return wb.get_defined_name("Rate")

        self.assert_same_as_omitted(store)

    def test_cell_style_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = (
                dict(style_xf_index=None, outline_level=None, hidden=None, custom_builtin=None) if explicit_none else {}
            )
            wb.set_cell_style(CellStyle(name="Mine", **nones))
            return wb.get_cell_style("Mine")

        self.assert_same_as_omitted(store)

    def test_table_flags(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Qty"], ["Apple", 3]])
            nones: Any = dict(styled=None, header_row=None, totals_row=None) if explicit_none else {}
            table = ws.add_table(TableInput(range="A1:B2", name="Sales", **nones))
            return table.get_properties(), table.get_style_options()

        self.assert_same_as_omitted(store)


if __name__ == "__main__":
    unittest.main()
