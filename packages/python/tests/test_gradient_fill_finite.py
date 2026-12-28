"""A gradient fill refuses a non-finite angle, edge or stop position, named by its public path."""

from __future__ import annotations

import math
import unittest

from formulon import DxfInput, Fill, GradientFill, GradientStop, InvalidArgumentError, Workbook


class GradientFillFiniteTests(unittest.TestCase):
    def assert_refused(self, call: object, message: str) -> None:
        with self.assertRaises(InvalidArgumentError) as raised:
            call()  # type: ignore[operator]
        self.assertEqual(raised.exception.message, message)

    def test_add_fill_and_set_fill_name_the_member(self) -> None:
        with Workbook.create_default() as wb:
            before = wb.ooxml.list_fills()
            self.assert_refused(
                lambda: wb.ooxml.add_fill(Fill(gradient=GradientFill(angle_deg=math.nan))),
                "WorkbookOoxml.add_fill record.gradient.angle_deg must be finite",
            )
            stops = [GradientStop(position=0.0), GradientStop(position=math.inf)]
            self.assert_refused(
                lambda: wb.ooxml.set_fill(0, Fill(gradient=GradientFill(stops=stops))),
                "WorkbookOoxml.set_fill record.gradient.stops[1].position must be finite",
            )
            self.assertEqual(wb.ooxml.list_fills(), before)

    def test_add_dxf_and_update_cell_format_name_the_member(self) -> None:
        with Workbook.create_default() as wb:
            self.assert_refused(
                lambda: wb.ooxml.add_dxf(DxfInput(fill=Fill(gradient=GradientFill(left=math.nan)))),
                "WorkbookOoxml.add_dxf input.fill.gradient.left must be finite",
            )
            self.assert_refused(
                lambda: wb.sheet(0).update_cell_format("B2", fill={"gradient": GradientFill(bottom=math.inf)}),
                "Sheet.update_cell_format fill.gradient.bottom must be finite",
            )


if __name__ == "__main__":
    unittest.main()
