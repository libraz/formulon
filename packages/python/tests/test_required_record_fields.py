"""``None`` on a required field of a whole record is a ``TypeError``: ``<call> <path> is required``."""

from __future__ import annotations

import unittest
from typing import Any, Callable, List, Tuple

from formulon import (
    CommentInput,
    DataValidationInput,
    MentionInput,
    PersonInput,
    ProtectedRangeInput,
    Sheet,
    TableInput,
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
]


class RequiredRecordFieldTests(unittest.TestCase):
    def test_none_on_a_required_field_is_required(self) -> None:
        for path, call in ROWS:
            with self.subTest(path=path), Workbook.create_default() as wb:
                with self.assertRaises(TypeError) as caught:
                    call(wb.sheet(0))
                self.assertEqual(str(caught.exception), f"{path} is required")


if __name__ == "__main__":
    unittest.main()
