"""A print name whose body yields no areas on its sheet reads as no print area and no titles, as in Excel."""

from __future__ import annotations

import unittest

from formulon import DefinedNameInput, Workbook


class PrintNamesAbsentTests(unittest.TestCase):
    def test_print_names_on_another_sheet_read_none(self) -> None:
        with Workbook.create_default() as wb:
            wb.add_sheet("Other")
            wb.set_defined_name(DefinedNameInput(name="_xlnm.Print_Area", formula="=Other!$A$1:$B$2", scope=0))
            wb.set_defined_name(DefinedNameInput(name="_xlnm.Print_Titles", formula="=Other!$1:$1", scope=0))
            self.assertIsNone(wb.sheet(0).get_print_area())
            self.assertIsNone(wb.sheet(0).get_print_titles())
            wb.set_defined_name(
                DefinedNameInput(name="_xlnm.Print_Titles", formula="=Sheet1!$1:$1,Sheet1!$2:$2,Sheet1!$3:$3", scope=0)
            )
            self.assertIsNone(wb.sheet(0).get_print_titles())


if __name__ == "__main__":
    unittest.main()
