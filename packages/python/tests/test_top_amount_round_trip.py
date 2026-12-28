"""A Top 10 amount read from a file outside the entry bounds passes back to its setter unchanged; a different
out-of-range amount is still refused."""

from __future__ import annotations

import dataclasses
import io
import re
import unittest
import zipfile
from typing import Callable

from formulon import (
    AutoFilterColumn,
    AutoFilterInput,
    FilterKind,
    InvalidArgumentError,
    PivotAggregation,
    PivotAxis,
    PivotDataFieldInput,
    PivotFilterInput,
    PivotFilterKind,
    PivotInput,
    PivotWorksheetSourceInput,
    Workbook,
)

_TOP10 = re.compile(r"<top10\b[^>]*>")


def _set_top10(xml: str, amount: float) -> str:
    """``xml`` with the ``val`` of its one ``<top10>`` set to ``amount`` (and ``filterVal`` when present)."""
    tags = _TOP10.findall(xml)
    assert len(tags) == 1, tags
    text = repr(amount)
    edited = re.sub(r'\bval="[^"]*"', f'val="{text}"', tags[0])
    edited = re.sub(r'\bfilterVal="[^"]*"', f'filterVal="{text}"', edited)
    assert edited != tags[0]
    return xml.replace(tags[0], edited)


def _load_rewritten(build: Callable[[Workbook], None], part: str, amount: float) -> Workbook:
    """Saves ``build``'s workbook, rewrites the one ``<top10>`` of ``part`` to ``amount`` and loads the result."""
    with Workbook.create_default() as source:
        build(source)
        saved = source.save()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(saved)) as package, zipfile.ZipFile(out, "w") as edited:
        names = package.namelist()
        assert part in names, names
        for name in names:
            data = package.read(name)
            if name == part:
                data = _set_top10(data.decode("utf-8"), amount).encode("utf-8")
            edited.writestr(name, data)
    return Workbook.load(out.getvalue())


class TopAmountRoundTripTests(unittest.TestCase):
    # (stored amount, percent, a different amount the setter still refuses)
    AUTO_FILTER_CASES = (
        (0.3, False, 0.4),
        (0.0, False, 0.5),
        (-2.0, False, -3.0),
        (1000.0, False, 1001.0),
        (0.5, True, 0.25),
        (2.5, False, 0.5),
    )

    def test_a_loaded_auto_filter_top10_amount_passes_back_unchanged(self) -> None:
        for amount, percent, other in self.AUTO_FILTER_CASES:

            def build(wb: Workbook, percent: bool = percent) -> None:
                ws = wb.sheet(0)
                for row in range(6):
                    ws.set_number(row, 0, float(row + 1))
                column = AutoFilterColumn(column_offset=0, kind=FilterKind.TOP10, percent=percent, top_value=5.0)
                ws.set_auto_filter(AutoFilterInput(range="A1:A6", columns=[column]))

            with self.subTest(amount=amount, percent=percent):
                with _load_rewritten(build, "xl/worksheets/sheet1.xml", amount) as wb:
                    ws = wb.sheet(0)
                    read = ws.get_auto_filter()
                    assert read is not None
                    self.assertEqual(read.columns[0].top_value, amount)
                    self.assertEqual(read.columns[0].percent, percent)
                    ws.set_auto_filter(read)
                    self.assertEqual(ws.get_auto_filter(), read)

                    def with_column(**changes: object) -> AutoFilterInput:
                        column = dataclasses.replace(read.columns[0], **changes)
                        return AutoFilterInput(range=read.range, columns=[column])

                    with self.assertRaises(InvalidArgumentError):
                        ws.set_auto_filter(with_column(top_value=other))
                    if amount < 1:
                        with self.assertRaises(InvalidArgumentError):
                            ws.set_auto_filter(with_column(percent=not percent))
                        with self.assertRaises(InvalidArgumentError):
                            ws.set_auto_filter(with_column(top=not read.columns[0].top))
                    self.assertEqual(ws.get_auto_filter(), read)

    def test_a_loaded_pivot_top_sum_is_taken_back_while_a_filter_holds_it(self) -> None:
        rows = (("East", 10.0), ("West", 30.0))

        def build(wb: Workbook) -> None:
            ws = wb.sheet(0)
            ws.set_text(0, 0, "Region")
            ws.set_text(0, 1, "Amount")
            for row, (region, amount) in enumerate(rows, start=1):
                ws.set_text(row, 0, region)
                ws.set_number(row, 1, amount)
            cache = wb.add_pivot_cache()
            cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:B3", sheet="Sheet1"))
            cache.add_field("Region")
            cache.add_field("Amount")
            for region, amount in rows:
                record = cache.add_record()
                cache.set_record_value(record, 0, region)
                cache.set_record_value(record, 1, amount)
            pivot = ws.add_pivot(PivotInput(name="Pivot1", cache_id=cache, anchor="E1"))
            pivot.set_field_axis("Region", PivotAxis.ROW)
            pivot.add_data_field(
                PivotDataFieldInput(name="Sum of Amount", field_index="Amount", aggregation=PivotAggregation.SUM)
            )
            pivot.add_filter(
                PivotFilterInput(
                    field_index="Region", kind=PivotFilterKind.VALUE_TOP_SUM, data_field_index=0, value=5.0
                )
            )

        with _load_rewritten(build, "xl/pivotTables/pivotTable1.xml", -1.0) as wb:
            pivot = wb.sheet(0).pivot(0)
            read = pivot.get_filter(0)
            self.assertEqual(read.kind, PivotFilterKind.VALUE_TOP_SUM)
            self.assertEqual(read.value, -1.0)
            self.assertEqual(pivot.add_filter(read), 1)
            self.assertEqual(pivot.get_filter(1), read)
            with self.assertRaises(InvalidArgumentError):
                pivot.add_filter(dataclasses.replace(read, value=-2.0))
            self.assertEqual(len(pivot.list_filters()), 2)
            pivot.clear_filters()
            with self.assertRaises(InvalidArgumentError):
                pivot.add_filter(read)
            self.assertEqual(pivot.list_filters(), [])


if __name__ == "__main__":
    unittest.main()
