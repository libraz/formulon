"""The integer fields of a cell format patch take an ``int`` only, as every other integer field does: a ``float``
is a ``TypeError`` even when it is whole, and ``relative_indent`` past int32 is a ``ValueError``."""

from __future__ import annotations

import unittest

from formulon import Workbook

_WHOLE_FLOATS = (
    ("font", "underline", 1.0),
    ("font", "family", 2.0),
    ("font", "charset", 128.0),
    ("fill", "pattern", 1.0),
    ("alignment", "horizontal", 1.0),
    ("alignment", "indent", 2.0),
    ("alignment", "text_rotation", 45.0),
    ("alignment", "relative_indent", 3.0),
)


class CellFormatIntegerFieldsTest(unittest.TestCase):
    def test_a_whole_float_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            before = ws.get_cell_format("A1")
            for group, key, value in _WHOLE_FLOATS:
                with self.subTest(field=f"{group}.{key}"):
                    with self.assertRaisesRegex(TypeError, rf"{group}\.{key} must be an integer"):
                        ws.update_cell_format("A1", **{group: {key: value}})
                    self.assertEqual(ws.get_cell_format("A1"), before)

    def test_the_same_values_as_ints_are_taken(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for group, key, value in _WHOLE_FLOATS:
                with self.subTest(field=f"{group}.{key}"):
                    ws.update_cell_format("A1", **{group: {key: int(value)}})

    def test_relative_indent_past_int32_is_a_value_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for value in (2**31, -(2**31) - 1):
                with self.subTest(value=value), self.assertRaises(ValueError):
                    ws.update_cell_format("A1", alignment={"relative_indent": value})
            ws.update_cell_format("A1", alignment={"relative_indent": -(2**31)})


if __name__ == "__main__":
    unittest.main()
