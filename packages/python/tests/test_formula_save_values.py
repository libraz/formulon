"""Values at the public entry: signs inside array constants, the kinds a save names when it defers a feature, and
table columns read by the conditional aggregates.

The deferred kinds reach a host only through the log records, which this binding leaves on stderr."""

from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import List, Tuple

import formulon
from formulon import (
    FormulaSyntaxError,
    LogLevel,
    ParseErrorCode,
    SaveDiagnostics,
    StatusCode,
    TableInput,
    Workbook,
    WorkbookFormat,
)

CHILDREN = Path(__file__).resolve().parents[3] / "tests" / "fixtures" / "excel" / "retained_children_edit"

_SHEET_CHILDREN = (
    '<scenarios unknownAttr="1"><scenario name="a"><inputCells r="A1" val="1"/></scenario>'
    '<scenario name="b"><inputCells r="A1" val="2"/></scenario></scenarios>'
    '<dataConsolidate function="median"/><oleObjects/>'
    '<webPublishItems><webPublishItem id="1" divId="a" sourceType="query" destinationFile="b"/></webPublishItems>'
    '<cellWatches><cellWatch r="A1:B2"/></cellWatches><ignoredErrors><ignoredError sqref="C3"/></ignoredErrors>'
)
_MRU_COLORS = '<colors><mruColors><color rgb="FF112233"/></mruColors></colors>'


def _with_unwritable_content(package: bytes) -> bytes:
    edits = {
        "xl/worksheets/sheet1.xml": ("</sheetData>", "</sheetData>" + _SHEET_CHILDREN),
        "xl/styles.xml": ("</styleSheet>", _MRU_COLORS + "</styleSheet>"),
    }
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(package)) as source, zipfile.ZipFile(out, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name in edits:
                old, new = edits[name]
                text = data.decode("utf-8")
                assert old in text, (name, old)
                data = text.replace(old, new, 1).encode("utf-8")
            target.writestr(name, data)
    return out.getvalue()


def _save_with_records(package: bytes, fmt: WorkbookFormat, event: str) -> Tuple[SaveDiagnostics, List[dict]]:
    """Save the workbook read from ``package``, with the ``event`` records the engine wrote to descriptor 2."""
    with Workbook.load(package) as wb, tempfile.TemporaryFile(mode="w+") as sink:
        saved_fd = os.dup(2)
        try:
            sys.stderr.flush()
            os.dup2(sink.fileno(), 2)
            formulon.set_log_min_level(LogLevel.WARN)
            saved = wb.save_with_diagnostics(format=fmt)
        finally:
            formulon.set_log_min_level(LogLevel.OFF)
            os.dup2(saved_fd, 2)
            os.close(saved_fd)
        sink.seek(0)
        records = [json.loads(line) for line in sink if line.startswith("{")]
    return saved, [record for record in records if record["event"] == event]


class ArrayConstantSignTests(unittest.TestCase):
    def test_sign_on_a_logical_or_error_element_is_a_syntax_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for formula, start, end in (("={-TRUE}", 3, 7), ("={+#N/A}", 3, 7), ("=SUM({-TRUE,2})", 7, 11)):
                with self.subTest(formula=formula):
                    with self.assertRaises(FormulaSyntaxError) as cm:
                        ws.set_formula("A1", formula)
                    self.assertEqual(cm.exception.code, StatusCode.PARSER_UNEXPECTED_TOKEN)
                    self.assertEqual(cm.exception.message, "Sheet.set_formula expected expression")
                    record = cm.exception.parse_error
                    self.assertEqual(record.code, ParseErrorCode.EXPECTED_EXPRESSION)
                    self.assertEqual((record.start, record.end), (start, end))
                    self.assertIsNone(ws.get_formula("A1"))
            ws.set_formula("A1", "={-1}")
            self.assertEqual(ws.get_formula("A1"), "={-1}")
            ws.set_formula("A2", "={+1}")
            self.assertEqual(ws.get_formula("A2"), "={1}")


class DeferredKindTests(unittest.TestCase):
    def test_xlsb_save_names_each_deferred_kind(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).set_number("A1", 1)
            plain = wb.save(format=WorkbookFormat.XLSX)
        event = "xlsb.writer.deferred"
        base, _ = _save_with_records(plain, WorkbookFormat.XLSB, event)
        saved, records = _save_with_records(_with_unwritable_content(plain), WorkbookFormat.XLSB, event)
        self.assertEqual(saved.deferred_feature_count, base.deferred_feature_count + 8)
        for kind, count in (
            ("cell_watches", 1),
            ("ignored_errors", 1),
            ("scenarios", 2),
            ("data_consolidation", 1),
            ("web_publish_items", 1),
            ("worksheet_children", 1),
            ("styles", 1),
        ):
            with self.subTest(kind=kind):
                self.assertEqual([r["count"] for r in records if r["kind"] == kind], [count])

    def test_xlsb_save_defers_retained_worksheet_children(self) -> None:
        package = (CHILDREN / "ole_move_0_base.xlsx").read_bytes()
        _, records = _save_with_records(package, WorkbookFormat.XLSB, "xlsb.writer.deferred")
        self.assertEqual([r["count"] for r in records if r["kind"] == "worksheet_children"], [1])

    def test_xlsx_save_defers_retained_record_blocks(self) -> None:
        package = (CHILDREN / "ole_move_0_base.xlsb").read_bytes()
        saved, records = _save_with_records(package, WorkbookFormat.XLSX, "ooxml_writer.tail_records_left_out")
        self.assertEqual(saved.deferred_feature_count, 1)
        self.assertEqual([r["blocks"] for r in records], [1])


class TableColumnAggregateTests(unittest.TestCase):
    def test_table_column_is_read_as_its_area_by_the_conditional_aggregates(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            # Qty over A2:A5 holds 1, 2, a blank and 5.
            ws.set_text("A1", "Qty")
            ws.set_number("A2", 1)
            ws.set_number("A3", 2)
            ws.set_number("A5", 5)
            ws.add_table(TableInput(range="A1:A5", name="Table1"))
            # The criteria column G ends at G1, above the last value rows of H.
            ws.set_text("G1", "k")
            ws.set_number("H1", 1)
            ws.set_number("H8", 7)
            ws.set_number("H9", 9)
            cases = (
                ('=COUNTIF(Table1[Qty],">1")', 2),
                ('=SUMIF(Table1[Qty],">1")', 7),
                ("=SUMPRODUCT(Table1[Qty])", 8),
                ("=COUNTBLANK(Table1[Qty])", 1),
                ('=SUMIF(G:G,"",H1)', 16),
                ('=AVERAGEIF(G:G,"",H1)', 8),
            )
            for row, (formula, _) in enumerate(cases, start=1):
                ws.set_formula(f"D{row}", formula)
            wb.recalc()
            for row, (formula, expected) in enumerate(cases, start=1):
                with self.subTest(formula=formula):
                    self.assertEqual(ws.get_value(f"D{row}"), expected)


if __name__ == "__main__":
    unittest.main()
