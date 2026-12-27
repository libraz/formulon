"""A required field left ``None`` inside a patch argument is refused at its full path: ``<Class.method> <keyword>.<path>
is required``, the colour kind, a drawing colour's base, a line end's type, a table range's coordinates and sheet and a
mention's span included.
"""

from __future__ import annotations

import datetime
import unittest

from formulon import (
    CellAddress,
    CellRect,
    ChartLineEndInput,
    Color,
    ColorKind,
    DrawingAnchorInput,
    DrawingColorInput,
    MentionInput,
    Person,
    ShapeInput,
    SheetRect,
    TableInput,
    ThreadedCommentInput,
    Workbook,
)

PERSON = "{6F1E0D2C-2222-4222-8222-000000000001}"
THREAD = "{6F1E0D2C-2222-4222-8222-000000000002}"


class PatchRequiredPathTests(unittest.TestCase):
    def assert_required(self, call, message: str) -> None:
        with self.assertRaises(TypeError) as caught:
            call()
        self.assertEqual(str(caught.exception), message)

    def test_a_cell_format_colour_without_a_kind_is_refused_at_its_path(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            none = Color(None)  # type: ignore[arg-type]
            self.assert_required(
                lambda: ws.update_cell_format("A1", font={"color": none}),
                "Sheet.update_cell_format font.color.kind is required",
            )
            self.assert_required(
                lambda: ws.update_cell_format("A1", fill={"foreground": none}),
                "Sheet.update_cell_format fill.foreground.kind is required",
            )
            self.assert_required(
                lambda: ws.update_cell_format("A1", border={"top": {"color": none}}),
                "Sheet.update_cell_format border.top.color.kind is required",
            )

    def test_a_shape_patch_names_a_missing_colour_or_line_end_field_at_its_path(self) -> None:
        with Workbook.create_default() as wb:
            shape = wb.sheet(0).add_shape(
                ShapeInput(anchor=DrawingAnchorInput(from_row=1, from_col=1, to_row=4, to_col=4))
            )
            none = Color(None)  # type: ignore[arg-type]
            for kwargs, message in (
                ({"fill": {"color": none}}, "Shape.update fill.color.kind is required"),
                ({"fill": {"color": DrawingColorInput(base=none)}}, "Shape.update fill.color.base.kind is required"),
                ({"fill": {"color": DrawingColorInput(base=None)}}, "Shape.update fill.color.base is required"),
                ({"line": {"color": DrawingColorInput(base=none)}}, "Shape.update line.color.base.kind is required"),
                ({"line": {"head_end": ChartLineEndInput(type=None)}}, "Shape.update line.head_end.type is required"),
            ):
                with self.subTest(message=message):
                    self.assert_required(lambda: shape.update(**kwargs), message)
            shape.update(fill={"color": DrawingColorInput(base=Color(ColorKind.RGB, argb=0xFFFF0000))})

    def test_a_table_range_record_names_its_missing_field_at_its_path(self) -> None:
        with Workbook.create_default() as wb:
            table = wb.sheet(0).add_table(TableInput(name="T", range=CellRect(0, 0, 2, 1)))
            rect = CellRect(0, 0, 3, 1)
            for range, message in (
                (CellRect(None, 0, 3, 1), "Table.update range.first_row is required"),
                (SheetRect(None, rect), "Table.update range.sheet is required"),
                (SheetRect(0, None), "Table.update range.rect is required"),
                (SheetRect(0, CellRect(0, 0, 3, None)), "Table.update range.rect.last_col is required"),
            ):
                with self.subTest(message=message):
                    self.assert_required(lambda: table.update(range=range), message)  # type: ignore[arg-type]
            table.update(range=SheetRect(0, rect))
            self.assertEqual(table.get_properties().range.rect, rect)

    def test_a_mention_span_left_none_is_refused_at_its_element_path(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            wb.add_person(Person(id=PERSON, display_name="Alice", user_id="alice", provider_id="None"))
            ws.add_threaded_comment(
                ThreadedCommentInput(
                    id=THREAD,
                    cell=CellAddress(1, 1),
                    person_id=PERSON,
                    text="hi @Alice",
                    created=datetime.datetime(2026, 1, 2, 3, 4, 5),
                )
            )
            for mention, message in (
                (MentionInput(person_id=PERSON, start=3, end=None), "mentions[0].end is required"),
                (MentionInput(person_id=PERSON, start=None, end=9), "mentions[0].start is required"),
                (MentionInput(person_id=None, start=3, end=9), "mentions[0].person_id is required"),
            ):
                with self.subTest(message=message):
                    self.assert_required(
                        lambda: ws.update_threaded_comment(THREAD, mentions=[mention]),  # type: ignore[list-item]
                        f"Sheet.update_threaded_comment {message}",
                    )


if __name__ == "__main__":
    unittest.main()
