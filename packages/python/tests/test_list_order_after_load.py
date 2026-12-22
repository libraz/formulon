"""The order a reloaded book lists its conditional-format rules and its defined names in."""

from __future__ import annotations

import unittest
from typing import List, Tuple

from formulon import CfExpressionRuleInput, DefinedNameInput, Sheet, Workbook, WorkbookFormat


def _rects(ws: Sheet) -> List[List[Tuple[int, int, int, int]]]:
    return [[(a.first_row, a.first_col, a.last_row, a.last_col) for a in r.ranges] for r in ws.list_cf_rules()]


class ListOrderAfterLoadTests(unittest.TestCase):
    def test_cf_rules_list_in_the_order_added_and_by_position_after_a_reload(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            # Distinct formulas, so the load merge of equal rules leaves each rule on its own.
            for i, ranges in enumerate(("B1", "A2", "A1:A3", "A1")):
                ws.add_cf_rule(CfExpressionRuleInput(ranges=ranges, formula1=f"{i}={i}"))
            self.assertEqual(_rects(ws), [[(0, 1, 0, 1)], [(1, 0, 1, 0)], [(0, 0, 2, 0)], [(0, 0, 0, 0)]])
            # First column, then first row, last column, last row.
            with Workbook.load(wb.save(format=WorkbookFormat.XLSX)) as back:
                self.assertEqual(
                    _rects(back.sheet(0)), [[(0, 0, 0, 0)], [(0, 0, 2, 0)], [(1, 0, 1, 0)], [(0, 1, 0, 1)]]
                )

    def test_defined_names_list_in_xlsb_record_order_after_an_xlsb_reload(self) -> None:
        with Workbook.create_default() as wb:
            wb.add_sheet("Sheet2")
            wb.set_defined_name(DefinedNameInput(name="zeta", formula="=1"))
            wb.set_defined_name(DefinedNameInput(name="beta", formula="=2", scope=1))
            wb.set_defined_name(DefinedNameInput(name="beta", formula="=3"))
            wb.set_defined_name(DefinedNameInput(name="Alpha", formula="=4"))
            wb.set_defined_name(DefinedNameInput(name="beta", formula="=5", scope=0))
            # By text under the profile's collation; equal text puts sheet-local names first, by sheet, then the
            # workbook's.
            with Workbook.load(wb.save(format=WorkbookFormat.XLSB)) as back:
                self.assertEqual(
                    [(n.name, n.scope) for n in back.list_defined_names()],
                    [("Alpha", None), ("beta", 0), ("beta", 1), ("beta", None), ("zeta", None)],
                )


if __name__ == "__main__":
    unittest.main()
