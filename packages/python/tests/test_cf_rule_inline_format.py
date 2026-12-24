"""A conditional-format rule added with an inline ``format`` stores the format with the rule in one call, so a refused
rule leaves no differential format or number format behind."""

from __future__ import annotations

import unittest
from typing import Any, Callable, Dict, Tuple

from formulon import (
    AlreadyExistsError,
    CfExpressionRuleInput,
    DxfInput,
    Fill,
    FillPattern,
    Font,
    FormulonError,
    InvalidArgumentError,
    StatusCode,
    Workbook,
)

HELD_ID = "{3B4F1C22-0000-4000-8000-0123456789AB}"


def _counts(wb: Workbook) -> Tuple[int, int, int]:
    return (
        len(wb.sheet(0).list_cf_rules()),
        len(wb.ooxml.list_dxfs()),
        len(wb.ooxml.list_number_formats()),
    )


class CfRuleInlineFormatTests(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.ws = self.wb.sheet(0)
        self.ws.add_cf_rule(CfExpressionRuleInput(ranges="A1", formula1="TRUE", id=HELD_ID))
        self.serial = 0

    def tearDown(self) -> None:
        self.wb.close()

    def _fresh(self, **parts: Any) -> DxfInput:
        self.serial += 1
        values: Dict[str, Any] = {
            "fill": Fill(pattern=FillPattern.SOLID, foreground="#102030"),
            "number_format": f'0"fresh{self.serial}"',
        }
        values.update(parts)
        return DxfInput(**values)

    def _rule(self, **fields: Any) -> CfExpressionRuleInput:
        values: Dict[str, Any] = {"ranges": "B2:C3", "formula1": "TRUE", "format": self._fresh()}
        values.update(fields)
        return CfExpressionRuleInput(**values)

    def _assert_refused(self, error: type, make: Callable[[], CfExpressionRuleInput]) -> None:
        before = _counts(self.wb)
        with self.assertRaises(error):
            self.ws.add_cf_rule(make())
        self.assertEqual(_counts(self.wb), before)

    def test_a_refused_rule_leaves_no_format_behind(self) -> None:
        cases: Dict[str, Tuple[type, Callable[[], CfExpressionRuleInput]]] = {
            "held id": (AlreadyExistsError, lambda: self._rule(id=HELD_ID)),
            "bad id": (InvalidArgumentError, lambda: self._rule(id="sales-rule")),
            "empty ranges": (FormulonError, lambda: self._rule(ranges=[])),
            "formula that does not parse": (FormulonError, lambda: self._rule(formula1="1+")),
            "font size 500": (InvalidArgumentError, lambda: self._rule(format=self._fresh(font=Font(size_pt=500.0)))),
            "refused number-format code": (
                InvalidArgumentError,
                lambda: self._rule(format=DxfInput(number_format="0d")),
            ),
            "format with dxf_index": (TypeError, lambda: self._rule(dxf_index=0)),
            "format that is not a DxfInput": (TypeError, lambda: self._rule(format={"number_format": "0"})),
        }
        for name, (error, make) in cases.items():
            with self.subTest(name):
                self._assert_refused(error, make)

    def test_a_full_number_format_table_refuses_the_rule(self) -> None:
        for i in range(206):
            self.wb.ooxml.add_number_format(f'0"c{i}"')
        before = _counts(self.wb)
        with self.assertRaises(FormulonError) as caught:
            self.ws.add_cf_rule(self._rule(format=DxfInput(number_format='0"new"')))
        self.assertEqual(caught.exception.code, StatusCode.PRECONDITION_FAILED)
        self.assertEqual(_counts(self.wb), before)

    def test_the_rule_stores_and_applies_the_format(self) -> None:
        rules, dxfs, _ = _counts(self.wb)
        rule_id = self.ws.add_cf_rule(self._rule(format=DxfInput(font=Font(bold=True), number_format='0.000"u"')))
        self.assertEqual(_counts(self.wb)[:2], (rules + 1, dxfs + 1))
        added = next(r for r in self.ws.list_cf_rules() if r.id == rule_id)
        self.assertEqual(added.dxf_index, dxfs)
        stored = self.wb.ooxml.get_dxf(added.dxf_index)
        self.assertTrue(stored.font is not None and stored.font.bold)
        self.assertEqual(stored.number_format, '0.000"u"')

    def test_an_identical_stored_format_is_reused(self) -> None:
        format_input = DxfInput(number_format='0"g"')
        existing = self.wb.ooxml.add_dxf(format_input)
        dxfs = len(self.wb.ooxml.list_dxfs())
        rule_id = self.ws.add_cf_rule(self._rule(format=format_input))
        self.assertEqual(len(self.wb.ooxml.list_dxfs()), dxfs)
        self.assertEqual(next(r for r in self.ws.list_cf_rules() if r.id == rule_id).dxf_index, existing)


if __name__ == "__main__":
    unittest.main()
