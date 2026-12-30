"""A loaded sparkline source or date range without a sheet name reads on the group's own sheet and saves qualified."""

from __future__ import annotations

import io
import re
import unittest
import zipfile

from formulon import SparklineGroupInput, SparklineInput, Workbook

_PART = "xl/worksheets/sheet2.xml"


def _strip_sheet_names(data: bytes) -> tuple[bytes, int]:
    """A copy of the package whose second sheet part has the ``Data!`` prefix removed from each ``<xm:f>``."""
    out = io.BytesIO()
    count = 0
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            body = src.read(info.filename)
            if info.filename == _PART:
                text, count = re.subn(r"<xm:f>Data!", "<xm:f>", body.decode("utf-8"))
                body = text.encode("utf-8")
            dst.writestr(info.filename, body)
    return out.getvalue(), count


class SparklineUnqualifiedSourceTests(unittest.TestCase):
    def test_an_unqualified_loaded_source_and_date_range_read_on_the_group_sheet(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.add_sheet("Data")
            ws.add_sparkline_group(
                SparklineGroupInput(
                    date_axis_range="Data!A1:D1",
                    sparklines=[SparklineInput("Data!A2:D2", "F2")],
                )
            )
            before = ws.list_sparkline_groups()[0]
            data, stripped = _strip_sheet_names(wb.save())
        self.assertEqual(stripped, 2)
        with Workbook.load(data) as loaded:
            group = loaded.sheet(1).list_sparkline_groups()[0]
            self.assertEqual(group.sparklines[0].source, before.sparklines[0].source)
            self.assertEqual(group.date_axis_range, before.date_axis_range)
            with Workbook.load(loaded.save()) as again:
                back = again.sheet(1).list_sparkline_groups()[0]
                self.assertEqual(back.sparklines[0].source, before.sparklines[0].source)
                self.assertEqual(back.date_axis_range, before.date_axis_range)


if __name__ == "__main__":
    unittest.main()
