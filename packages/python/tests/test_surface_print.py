"""Print settings surface tests."""

from __future__ import annotations

import unittest

from formulon import (
    Alignment,
    CellRect,
    CellXfInput,
    ColumnBreak,
    FormulonError,
    IndexOutOfRangeError,
    InvalidArgumentError,
    PageOrientation,
    PrintTitles,
    RowBreak,
    SecurityError,
    Span,
    Workbook,
)


class PrintSettingsTests(unittest.TestCase):
    def test_raw_xml_roundtrip_and_removal(self) -> None:
        with Workbook.create_default() as wb:
            # An absent element reads back as "" rather than raising.
            self.assertIsNone(wb.sheet(0).ooxml.get_page_setup_xml())
            fragment = '<pageSetup paperSize="9" orientation="portrait" scale="85"/>'
            wb.sheet(0).ooxml.set_page_setup_xml(fragment)
            self.assertEqual(wb.sheet(0).ooxml.get_page_setup_xml(), fragment)

            setup = wb.sheet(0).get_page_setup()
            self.assertEqual(setup.paper_size, 9)
            self.assertEqual(setup.scale_pct, 85)
            self.assertTrue(setup.scale_pct_stated)

            # None removes the element and restores the defaults.
            wb.sheet(0).ooxml.set_page_setup_xml(None)
            self.assertIsNone(wb.sheet(0).ooxml.get_page_setup_xml())
            cleared = wb.sheet(0).get_page_setup()
            self.assertEqual(cleared.scale_pct, 100)
            self.assertFalse(cleared.scale_pct_stated)

    def test_malformed_fragment_is_rejected_at_set_time(self) -> None:
        with Workbook.create_default() as wb:
            for bad in ("<pageSetup/><pageSetup/>", '<pageMargins left="1"/>', '<pageSetup orientation="p"'):
                with self.assertRaises(FormulonError, msg=bad):
                    wb.sheet(0).ooxml.set_page_setup_xml(bad)
            self.assertIsNone(wb.sheet(0).ooxml.get_page_setup_xml())

    def test_prefixed_fragment_is_stored_in_excels_spelling(self) -> None:
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        with Workbook.create_default() as wb:
            ooxml = wb.sheet(0).ooxml
            ooxml.set_sheet_pr_xml(f'<sheetPr xmlns:s="{main}"><s:outlinePr summaryBelow="0"/></sheetPr>')
            self.assertEqual(
                ooxml.get_sheet_pr_xml(), f'<sheetPr xmlns="{main}"><outlinePr summaryBelow="0"/></sheetPr>'
            )
            with self.assertRaises(FormulonError):
                ooxml.set_sheet_pr_xml('<sheetPr xmlns="urn:foreign"/>')
            self.assertEqual(
                ooxml.get_sheet_pr_xml(), f'<sheetPr xmlns="{main}"><outlinePr summaryBelow="0"/></sheetPr>'
            )

    def test_fit_to_page_keeps_the_rest_of_sheet_pr(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).ooxml.set_sheet_pr_xml('<sheetPr codeName="Sheet1"><tabColor argb="FFFF0000"/></sheetPr>')
            wb.sheet(0).update_page_setup(fit_to_page=True)
            xml = wb.sheet(0).ooxml.get_sheet_pr_xml()
            # A VBA binding and a tab colour are not print settings, and
            # toggling fit-to-page must not be how they get lost.
            self.assertIn('codeName="Sheet1"', xml)
            self.assertIn('<tabColor argb="FFFF0000"/>', xml)
            self.assertIn('fitToPage="1"', xml)
            self.assertTrue(wb.sheet(0).get_page_setup().fit_to_page)

    def test_typed_patch_preserves_unmodelled_attributes(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).ooxml.set_page_setup_xml(
                '<pageSetup paperSize="9" orientation="portrait" horizontalDpi="600" copies="3"/>'
            )
            wb.sheet(0).update_page_setup(orientation=PageOrientation.LANDSCAPE)
            xml = wb.sheet(0).ooxml.get_page_setup_xml()
            self.assertIn('orientation="landscape"', xml)
            self.assertIn('horizontalDpi="600"', xml)
            self.assertIn('copies="3"', xml)
            self.assertIn('paperSize="9"', xml)

    def test_scale_outside_excels_range_is_rejected(self) -> None:
        with Workbook.create_default() as wb:
            # Rejected rather than clamped: a mis-stated print scale lands
            # on paper, unlike the on-screen zoom.
            with self.assertRaises(FormulonError):
                wb.sheet(0).update_page_setup(scale_pct=9)
            with self.assertRaises(FormulonError):
                wb.sheet(0).update_page_setup(scale_pct=401)
            wb.sheet(0).update_page_setup(scale_pct=400)
            self.assertEqual(wb.sheet(0).get_page_setup().scale_pct, 400)

    def test_margins_patch_reports_presence_separately(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).update_page_margins(left_in=0.25, top_in=1.5)
            margins = wb.sheet(0).get_page_margins()
            self.assertAlmostEqual(margins.left_in, 0.25)
            self.assertAlmostEqual(margins.top_in, 1.5)
            self.assertTrue(margins.left_in_stated)
            # An unstated margin still reports its effective default, with
            # the flag clear so the caller can tell the two apart.
            self.assertAlmostEqual(margins.right_in, 0.7)
            self.assertFalse(margins.right_in_stated)

    def test_negative_margin_is_rejected(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(FormulonError):
                wb.sheet(0).update_page_margins(bottom_in=-1.0)

    def test_header_footer_sections_take_decoded_text(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).update_header_footer(odd_header="&C\u5e33\u7968", odd_footer="&R&P / &N")
            # `&` introduces Excel's codes but lives in XML element text, so
            # it reaches the file escaped and decodes back to `&C...`.
            self.assertEqual(
                wb.sheet(0).ooxml.get_header_footer_xml(),
                "<headerFooter><oddHeader>&amp;C\u5e33\u7968</oddHeader>"
                "<oddFooter>&amp;R&amp;P / &amp;N</oddFooter></headerFooter>",
            )
            # Omitting a section leaves it; "" clears it.
            wb.sheet(0).update_header_footer(odd_footer="")
            self.assertEqual(
                wb.sheet(0).ooxml.get_header_footer_xml(),
                "<headerFooter><oddHeader>&amp;C\u5e33\u7968</oddHeader></headerFooter>",
            )

    def test_header_footer_section_over_255_units_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).update_header_footer(odd_header="&C" + "a" * 253)
            held = wb.sheet(0).ooxml.get_header_footer_xml()
            with self.assertRaises(InvalidArgumentError) as cm:
                wb.sheet(0).update_header_footer(odd_header="&CTitle", even_footer="&C" + "a" * 254)
            self.assertIn("even_footer", cm.exception.message)
            self.assertEqual(cm.exception.context, "even_footer_units=256")
            self.assertEqual(wb.sheet(0).ooxml.get_header_footer_xml(), held)
            with self.assertRaises(InvalidArgumentError):
                wb.sheet(0).ooxml.set_header_footer_xml(
                    "<headerFooter><oddHeader>&amp;C" + "a" * 254 + "</oddHeader></headerFooter>"
                )
            self.assertEqual(wb.sheet(0).ooxml.get_header_footer_xml(), held)

    def test_print_options_patch(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).update_print_options(grid_lines=True, horizontal_centered=True)
            self.assertEqual(
                wb.sheet(0).ooxml.get_print_options_xml(),
                '<printOptions gridLines="1" horizontalCentered="1"/>',
            )

    def test_page_setup_stated_flags(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            current = ws.get_page_setup()
            self.assertFalse(current.scale_pct_stated)
            ws.update_page_setup(scale_pct=current.scale_pct, scale_pct_stated=False)
            self.assertFalse(ws.get_page_setup().scale_pct_stated)
            ws.update_page_setup(scale_pct=current.scale_pct + 20, scale_pct_stated=False)
            self.assertTrue(ws.get_page_setup().scale_pct_stated)
            self.assertEqual(ws.get_page_setup().scale_pct, current.scale_pct + 20)
            ws.update_page_setup(paper_size_stated=True)
            self.assertFalse(ws.get_page_setup().paper_size_stated)
            before = ws.get_page_setup()
            ws.update_page_setup(scale_pct_stated=None)  # type: ignore[arg-type]
            self.assertEqual(ws.get_page_setup(), before)
            with self.assertRaisesRegex(TypeError, r"update_page_setup.*bool"):
                ws.update_page_setup(fit_to_page_stated=1)  # type: ignore[arg-type]
            stated = ws.get_page_setup()
            ws.update_page_setup(scale_pct=stated.scale_pct, scale_pct_stated=False)
            self.assertEqual(ws.get_page_setup(), stated)

    def test_page_setup_bool_beside_unstated_int_is_still_refused(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            current = ws.get_page_setup()
            self.assertFalse(current.fit_to_width_stated)
            self.assertEqual(current.fit_to_width, 1)
            with self.assertRaises(TypeError):
                ws.update_page_setup(fit_to_width=True, fit_to_width_stated=False)  # type: ignore[arg-type]

    def test_page_margins_stated_flags(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            current = ws.get_page_margins()
            self.assertFalse(current.left_in_stated)
            ws.update_page_margins(left_in=current.left_in, left_in_stated=False)
            self.assertFalse(ws.get_page_margins().left_in_stated)
            ws.update_page_margins(left_in=current.left_in + 0.25, left_in_stated=False)
            self.assertTrue(ws.get_page_margins().left_in_stated)
            self.assertEqual(ws.get_page_margins().left_in, current.left_in + 0.25)
            ws.update_page_margins(top_in_stated=True)
            self.assertFalse(ws.get_page_margins().top_in_stated)
            before = ws.get_page_margins()
            ws.update_page_margins(left_in_stated=None)  # type: ignore[arg-type]
            self.assertEqual(ws.get_page_margins(), before)
            stated = ws.get_page_margins()
            ws.update_page_margins(left_in=stated.left_in, left_in_stated=False)
            self.assertEqual(ws.get_page_margins(), stated)

    def test_print_options_stated_flags(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            current = ws.get_print_options()
            self.assertFalse(current.grid_lines_stated)
            ws.update_print_options(grid_lines=current.grid_lines, grid_lines_stated=False)
            self.assertFalse(ws.get_print_options().grid_lines_stated)
            ws.update_print_options(grid_lines=not current.grid_lines, grid_lines_stated=False)
            self.assertTrue(ws.get_print_options().grid_lines_stated)
            self.assertEqual(ws.get_print_options().grid_lines, not current.grid_lines)
            ws.update_print_options(headings_stated=True)
            self.assertFalse(ws.get_print_options().headings_stated)
            before = ws.get_print_options()
            ws.update_print_options(grid_lines_stated=None)  # type: ignore[arg-type]
            self.assertEqual(ws.get_print_options(), before)
            stated = ws.get_print_options()
            ws.update_print_options(grid_lines=stated.grid_lines, grid_lines_stated=False)
            self.assertEqual(ws.get_print_options(), stated)

    def test_header_footer_stated_flags(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            current = ws.get_header_footer()
            self.assertFalse(current.different_first_stated)
            ws.update_header_footer(different_first=current.different_first, different_first_stated=False)
            self.assertFalse(ws.get_header_footer().different_first_stated)
            ws.update_header_footer(different_first=not current.different_first, different_first_stated=False)
            self.assertTrue(ws.get_header_footer().different_first_stated)
            self.assertEqual(ws.get_header_footer().different_first, not current.different_first)
            ws.update_header_footer(scale_with_doc_stated=True)
            self.assertFalse(ws.get_header_footer().scale_with_doc_stated)
            before = ws.get_header_footer()
            ws.update_header_footer(different_first_stated=None)  # type: ignore[arg-type]
            self.assertEqual(ws.get_header_footer(), before)
            stated = ws.get_header_footer()
            ws.update_header_footer(different_first=stated.different_first, different_first_stated=False)
            self.assertEqual(ws.get_header_footer(), stated)

    def test_print_area_and_titles(self) -> None:
        with Workbook.create_default() as wb:
            area = [CellRect(0, 0, 7, 5)]
            wb.sheet(0).set_print_area(area)
            self.assertEqual(wb.sheet(0).get_print_area(), area)
            with self.assertRaises(FormulonError):
                wb.sheet(0).set_print_area([CellRect(5, 0, 4, 0)])
            with self.assertRaises(TypeError):
                wb.sheet(0).set_print_area(5)  # type: ignore[arg-type]
            self.assertEqual(wb.sheet(0).get_print_area(), area)
            # One A1 string is one rectangle.
            wb.sheet(0).set_print_area("A1:F8")
            self.assertEqual(wb.sheet(0).get_print_area(), [CellRect(0, 0, 7, 5)])
            wb.sheet(0).set_print_area([])
            self.assertIsNone(wb.sheet(0).get_print_area())

            titles = PrintTitles(rows=Span(0, 1), columns=Span(0, 0))
            wb.sheet(0).set_print_titles(titles)
            self.assertEqual(wb.sheet(0).get_print_titles(), titles)
            wb.sheet(0).set_print_titles(None)
            self.assertIsNone(wb.sheet(0).get_print_titles())

    def test_manual_breaks(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).set_row_break(40, RowBreak(row=40))
            wb.sheet(0).set_row_break(10, RowBreak(row=10))
            wb.sheet(0).set_column_break(5, ColumnBreak(col=5))
            rows = wb.sheet(0).list_row_breaks()
            # Kept sorted by index regardless of insertion order.
            self.assertEqual([b.row for b in rows], [10, 40])
            self.assertEqual(rows[0].last, 16383)
            self.assertTrue(rows[0].manual)
            self.assertEqual(wb.sheet(0).list_column_breaks()[0].last, 1048575)

            # Setting an existing index replaces rather than duplicates.
            wb.sheet(0).set_row_break(10, RowBreak(row=10, manual=False))
            rows = wb.sheet(0).list_row_breaks()
            self.assertEqual(len(rows), 2)
            self.assertFalse(rows[0].manual)

            # None removes a break; removing an absent one does nothing.
            wb.sheet(0).set_row_break(999, None)
            self.assertEqual(len(wb.sheet(0).list_row_breaks()), 2)
            wb.sheet(0).set_row_break(40, None)
            self.assertEqual([b.row for b in wb.sheet(0).list_row_breaks()], [10])
            wb.sheet(0).clear_breaks()
            self.assertEqual(wb.sheet(0).list_row_breaks(), [])
            self.assertEqual(wb.sheet(0).list_column_breaks(), [])

    def test_settings_reach_paginate_without_a_save_cycle(self) -> None:
        with Workbook.create_default() as wb:
            for row in range(200):
                for col in range(20):
                    wb.sheet(0).set_number(row, col, 1.0)
            portrait = wb.sheet(0).get_pagination().page_count
            wb.sheet(0).update_page_setup(orientation=PageOrientation.LANDSCAPE)
            self.assertNotEqual(wb.sheet(0).get_pagination().page_count, portrait)

    def test_authored_report_survives_save_and_load(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).set_text(0, 0, "\u58f2\u4e0a")
            wb.sheet(0).update_page_setup(
                paper_size=9, orientation=PageOrientation.PORTRAIT, fit_to_page=True, fit_to_width=1, fit_to_height=0
            )
            wb.sheet(0).update_page_margins(left_in=0.5, right_in=0.5, top_in=0.8, bottom_in=0.8)
            wb.sheet(0).update_header_footer(odd_header="&C\u6708\u6b21\u5831\u544a")
            wb.sheet(0).set_print_area([CellRect(0, 0, 79, 5)])
            wb.sheet(0).set_print_titles(PrintTitles(rows=Span(0, 1), columns=None))
            wb.sheet(0).set_row_break(39, RowBreak(row=39))
            data = wb.save()

        with Workbook.load(data) as reloaded:
            setup = reloaded.sheet(0).get_page_setup()
            self.assertEqual(setup.paper_size, 9)
            self.assertEqual(setup.orientation, PageOrientation.PORTRAIT)
            self.assertTrue(setup.fit_to_page)
            self.assertEqual(setup.fit_to_height, 0)
            self.assertAlmostEqual(reloaded.sheet(0).get_page_margins().left_in, 0.5)
            self.assertEqual(reloaded.sheet(0).get_print_area(), [CellRect(0, 0, 79, 5)])
            self.assertEqual(reloaded.sheet(0).get_print_titles(), PrintTitles(rows=Span(0, 1), columns=None))
            self.assertEqual([b.row for b in reloaded.sheet(0).list_row_breaks()], [39])

    def test_set_range_xf_index_formats_every_cell_of_the_rectangle(self) -> None:
        with Workbook.create_default() as wb:
            # Something other than the seeded default xf, so the range
            # write is observable rather than deduping to index 0.
            xf = wb.ooxml.add_cell_xf(
                CellXfInput(
                    font_index=0,
                    fill_index=0,
                    border_index=0,
                    num_fmt_id=0,
                    alignment=Alignment(horizontal=0, vertical=2, wrap_text=True),
                )
            )
            wb.sheet(0).ooxml.set_range_xf_index(CellRect(0, 0, 2, 2), xf)
            for row, col in ((0, 0), (1, 1), (2, 2)):
                self.assertEqual(wb.sheet(0).ooxml.get_cell_xf_index(row, col), xf)
            self.assertIsNone(wb.sheet(0).ooxml.get_cell_xf_index(3, 3))

    def test_a_partial_rect_past_134217728_cells_is_a_security_error_and_changes_nothing(self) -> None:
        with Workbook.create_default() as wb:
            xf = wb.ooxml.add_cell_xf(CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=2))
            ooxml = wb.sheet(0).ooxml
            ooxml.set_range_xf_index("A1:Z100000", xf)
            self.assertEqual(ooxml.get_cell_xf_index("Z100000"), xf)
            ooxml.set_range_xf_index("B1:XFD8192", xf)
            self.assertEqual(ooxml.get_cell_xf_index("XFD8192"), xf)
            with self.assertRaises(SecurityError):
                ooxml.set_range_xf_index("B1:XFD8193", 0)
            with self.assertRaises(SecurityError):
                ooxml.remap_range_xfs("B1:XFD8193", {xf: 0})
            self.assertEqual(ooxml.get_cell_xf_index("XFD8192"), xf)
            self.assertIsNone(ooxml.get_cell_xf_index("AA8193"))

    def test_a_remap_target_past_the_xf_table_is_an_index_error_and_changes_nothing(self) -> None:
        with Workbook.create_default() as wb:
            xf = wb.ooxml.add_cell_xf(CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=2))
            ooxml = wb.sheet(0).ooxml
            ooxml.set_range_xf_index("A1:B2", xf)
            past = len(wb.ooxml.list_cell_xfs())
            with self.assertRaises(IndexOutOfRangeError):
                ooxml.remap_range_xfs("A1:B2", {xf: past})
            self.assertEqual(ooxml.get_cell_xf_index("A1"), xf)
            self.assertEqual(ooxml.get_cell_xf_index("B2"), xf)

    def test_restore_range_xfs_refuses_bytes_that_are_not_a_capture(self) -> None:
        with Workbook.create_default() as wb:
            xf = wb.ooxml.add_cell_xf(CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=2))
            ooxml = wb.sheet(0).ooxml
            ooxml.set_range_xf_index("A1:B2", xf)
            with self.assertRaises(InvalidArgumentError):
                ooxml.restore_range_xfs(b"\xff\xff\xff\xff")
            self.assertEqual(ooxml.get_cell_xf_index("A1"), xf)

    def test_set_range_xf_index_to_zero_over_a_partial_rect_leaves_no_listed_cell(self) -> None:
        with Workbook.create_default() as wb:
            xf = wb.ooxml.add_cell_xf(CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=2))
            ooxml = wb.sheet(0).ooxml
            ooxml.set_range_xf_index("A1:C3", xf)
            ooxml.set_range_xf_index("A1:C3", 0)
            self.assertEqual(list(ooxml.list_cell_xf_indices()), [])
            self.assertIsNone(ooxml.get_cell_xf_index("B2"))


if __name__ == "__main__":
    unittest.main()
