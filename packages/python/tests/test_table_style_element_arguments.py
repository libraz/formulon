"""A refused table style element is named by its index, and the refusal leaves the style list unchanged."""

from __future__ import annotations

import unittest
from typing import Any

from formulon import (
    IndexOutOfRangeError,
    InvalidArgumentError,
    TableStyle,
    TableStyleElement,
    TableStyleElementType,
    Workbook,
)


def _style(name: str, second: TableStyleElement) -> TableStyle:
    return TableStyle(name=name, elements=[TableStyleElement(type=TableStyleElementType.WHOLE_TABLE), second])


def _element(**fields: Any) -> TableStyleElement:
    values = {"type": TableStyleElementType.HEADER_ROW, "size": 1, "dxf_index": None}
    values.update(fields)
    return TableStyleElement(**values)


class TableStyleElementArgumentTests(unittest.TestCase):
    def _assert_refused(self, wb: Workbook, element: TableStyleElement, error: type, path: str) -> None:
        count = len(wb.list_table_styles())
        with self.assertRaises(error) as caught:
            wb.set_table_style(_style("Bad", element))
        self.assertIn(path, str(caught.exception))
        self.assertEqual(len(wb.list_table_styles()), count)
        self.assertIsNone(wb.get_table_style("Bad"))

    def test_a_missing_type_is_required(self) -> None:
        with Workbook.create_default() as wb:
            self._assert_refused(wb, _element(type=None), TypeError, "style.elements[1].type")

    def test_a_non_integer_type_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            for bad in ("x", 1.5):
                with self.subTest(bad=bad):
                    self._assert_refused(wb, _element(type=bad), TypeError, "style.elements[1].type")

    def test_a_negative_type_or_size_is_an_invalid_argument(self) -> None:
        with Workbook.create_default() as wb:
            self._assert_refused(wb, _element(type=-1), InvalidArgumentError, "style.elements[1].type")
            self._assert_refused(wb, _element(size=-1), InvalidArgumentError, "style.elements[1].size")

    def test_a_negative_dxf_index_is_a_position_refusal(self) -> None:
        with Workbook.create_default() as wb:
            self._assert_refused(wb, _element(dxf_index=-1), IndexOutOfRangeError, "style.elements[1].dxf_index")

    def test_a_type_past_the_enum_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            count = len(wb.list_table_styles())
            with self.assertRaises(InvalidArgumentError):
                wb.set_table_style(_style("Bad", _element(type=len(TableStyleElementType))))
            self.assertEqual(len(wb.list_table_styles()), count)

    def test_a_valid_style_round_trips(self) -> None:
        with Workbook.create_default() as wb:
            wb.set_table_style(_style("Good", _element(size=2)))
            style = wb.get_table_style("Good")
            self.assertIsNotNone(style)
            assert style is not None
            self.assertEqual(
                [(e.type, e.size) for e in style.elements],
                [(TableStyleElementType.WHOLE_TABLE, 1), (TableStyleElementType.HEADER_ROW, 2)],
            )


if __name__ == "__main__":
    unittest.main()
