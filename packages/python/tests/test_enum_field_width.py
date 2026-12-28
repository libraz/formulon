"""An enum field of an input record is a signed 32-bit value: past int32 it is a ``ValueError``, below the
enum's first member the engine's ``INVALID_ARGUMENT``, the same as every other enum field."""

from __future__ import annotations

import unittest

from formulon import (
    FormulonError,
    PhoneticProperties,
    StatusCode,
    TableStyle,
    TableStyleElement,
    Workbook,
)


class EnumFieldWidthTest(unittest.TestCase):
    def assert_invalid(self, fn) -> None:
        with self.assertRaises(FormulonError) as caught:
            fn()
        self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)

    def test_phonetic_type_and_alignment_are_int32(self) -> None:
        with Workbook.create_default() as wb:
            sheet = wb.sheet(0)
            sheet.set_text(0, 0, "x")
            for props in (
                PhoneticProperties(font_index=0, type=2**31, alignment=1),
                PhoneticProperties(font_index=0, type=1, alignment=2**31),
            ):
                with self.assertRaises(ValueError):
                    sheet.set_cell_phonetic_properties(0, 0, props)
            for props in (
                PhoneticProperties(font_index=0, type=-1, alignment=1),
                PhoneticProperties(font_index=0, type=1, alignment=-1),
            ):
                self.assert_invalid(lambda props=props: sheet.set_cell_phonetic_properties(0, 0, props))

    def test_table_style_element_type_is_int32(self) -> None:
        with Workbook.create_default() as wb:

            def style(element_type: int) -> TableStyle:
                return TableStyle(name="S", pivot=False, elements=[TableStyleElement(element_type)])

            with self.assertRaises(ValueError):
                wb.set_table_style(style(2**31))
            self.assert_invalid(lambda: wb.set_table_style(style(-1)))
            self.assertEqual(wb.list_table_styles(), [])


if __name__ == "__main__":
    unittest.main()
