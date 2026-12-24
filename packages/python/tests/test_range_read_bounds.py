"""Range reads: ``iter_rows`` and ``get_typed_values`` refuse an inverted or negative rectangle and a float coordinate."""

from __future__ import annotations

import unittest

from formulon import CellRect, FormulonError, StatusCode, Workbook


def _reads(ws):  # type: ignore[no-untyped-def]
    return (("get_typed_values", ws.get_typed_values), ("iter_rows", ws.iter_rows))


class InvertedRangeTests(unittest.TestCase):
    def test_inverted_rectangles_are_invalid_argument(self) -> None:
        cases = {
            "rows": CellRect(5, 0, 2, 3),
            "cols": CellRect(0, 5, 3, 2),
            "both": CellRect(5, 5, 2, 2),
            "both_large": CellRect(1_000_000, 16_000, 0, 0),
        }
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_number(0, 0, 1.0)
            for case, rect in cases.items():
                for name, read in _reads(ws):
                    with self.subTest(case=case, read=name), self.assertRaises(FormulonError) as caught:
                        read(rect)
                    self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)
                    self.assertIn("inverted", str(caught.exception))


class CoordinateTests(unittest.TestCase):
    def test_negative_coordinate_is_invalid_argument(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for rect in (CellRect(-1, 0, 1, 1), CellRect(0, -1, 1, 1), CellRect(0, 0, -1, 1), CellRect(0, 0, 1, -1)):
                for name, read in _reads(ws):
                    with self.subTest(rect=rect, read=name), self.assertRaises(FormulonError) as caught:
                        read(rect)
                    self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)

    def test_float_coordinate_is_type_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for rect in (CellRect(0.0, 0, 1, 1), CellRect(0, 0, 1, 1.5)):  # type: ignore[arg-type]
                for name, read in _reads(ws):
                    with self.subTest(rect=rect, read=name), self.assertRaises(TypeError):
                        read(rect)


if __name__ == "__main__":
    unittest.main()
