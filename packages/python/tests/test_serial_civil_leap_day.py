"""``convert_serial_to_civil``: serials that round to Excel's 1900-02-29 are refused with a ``ValueError``."""

from __future__ import annotations

import datetime
import unittest

from formulon import convert_serial_to_civil


class SerialToCivilLeapDayTests(unittest.TestCase):
    def test_serials_that_round_to_60_are_refused(self) -> None:
        for serial in (59.999995, 60, 60.5):
            with self.subTest(serial=serial), self.assertRaises(ValueError) as caught:
                convert_serial_to_civil(serial)
            self.assertIn("1900-02-29", str(caught.exception))
            self.assertNotIn(str(serial), str(caught.exception))

    def test_neighbouring_serials_convert(self) -> None:
        self.assertEqual(convert_serial_to_civil(59.99999), datetime.datetime(1900, 2, 28, 23, 59, 59))
        self.assertEqual(convert_serial_to_civil(61), datetime.datetime(1900, 3, 1))

    def test_the_1904_system_has_no_leap_day_to_refuse(self) -> None:
        self.assertEqual(convert_serial_to_civil(60, date1904=True), datetime.datetime(1904, 3, 1))


if __name__ == "__main__":
    unittest.main()
