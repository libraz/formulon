"""The ``apply_*`` flags of an xf record: omitted or ``None`` takes the table's default, included for a named style
and not applied for a cell format; a read is always a ``bool``."""

from __future__ import annotations

import dataclasses
import unittest

from formulon import CellXfInput, Workbook

_GROUPS = ("apply_number_format", "apply_font", "apply_fill", "apply_border", "apply_alignment", "apply_protection")


def _flags(record) -> dict:
    return {name: getattr(record, name) for name in _GROUPS}


def _every(value) -> dict:
    return {name: value for name in _GROUPS}


def _xf(**flags) -> CellXfInput:
    return CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=14, **flags)


class CellXfApplyDefaultTests(unittest.TestCase):
    def test_a_named_style_xf_includes_every_group_by_default(self) -> None:
        with Workbook.create_default() as wb:
            omitted = wb.ooxml.add_cell_style_xf(_xf())
            self.assertEqual(_flags(wb.ooxml.get_cell_style_xf(omitted)), _every(True))
            nones = wb.ooxml.add_cell_style_xf(_xf(**_every(None)))
            self.assertEqual(_flags(wb.ooxml.get_cell_style_xf(nones)), _every(True))

    def test_a_cell_xf_applies_no_group_by_default(self) -> None:
        with Workbook.create_default() as wb:
            omitted = wb.ooxml.add_cell_xf(_xf())
            self.assertEqual(_flags(wb.ooxml.get_cell_xf(omitted)), _every(False))
            nones = wb.ooxml.add_cell_xf(_xf(**_every(None)))
            self.assertEqual(_flags(wb.ooxml.get_cell_xf(nones)), _every(False))

    def test_a_stated_flag_is_kept_on_either_table(self) -> None:
        with Workbook.create_default() as wb:
            style = wb.ooxml.add_cell_style_xf(_xf(apply_font=False))
            self.assertEqual(_flags(wb.ooxml.get_cell_style_xf(style)), {**_every(True), "apply_font": False})
            cell = wb.ooxml.add_cell_xf(_xf(apply_font=True))
            self.assertEqual(_flags(wb.ooxml.get_cell_xf(cell)), {**_every(False), "apply_font": True})

    def test_a_record_set_back_as_read_is_unchanged(self) -> None:
        with Workbook.create_default() as wb:
            style = wb.ooxml.add_cell_style_xf(_xf(apply_fill=False))
            style_read = wb.ooxml.get_cell_style_xf(style)
            wb.ooxml.set_cell_style_xf(style, style_read)
            self.assertEqual(wb.ooxml.get_cell_style_xf(style), style_read)
            cell = wb.ooxml.add_cell_xf(_xf(apply_fill=True))
            cell_read = wb.ooxml.get_cell_xf(cell)
            wb.ooxml.set_cell_xf(cell, cell_read)
            self.assertEqual(wb.ooxml.get_cell_xf(cell), cell_read)

    def test_a_read_flag_is_a_bool(self) -> None:
        with Workbook.create_default() as wb:
            read = wb.ooxml.get_cell_style_xf(wb.ooxml.add_cell_style_xf(_xf(apply_border=False)))
            for field in dataclasses.fields(read):
                if field.name in _GROUPS:
                    self.assertIs(type(getattr(read, field.name)), bool, field.name)

    def test_a_flag_that_is_not_a_bool_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError):
                wb.ooxml.add_cell_style_xf(_xf(apply_font=1))
            with self.assertRaises(TypeError):
                wb.ooxml.add_cell_xf(_xf(apply_font=2))


if __name__ == "__main__":
    unittest.main()
