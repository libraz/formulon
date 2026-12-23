"""Cell-style records, number formats, workbook formats, conditional-format fields and table-style defaults."""

from __future__ import annotations

import datetime
import io
import unittest
import zipfile

import formulon
from formulon import (
    CellStyle,
    CfDataBarInput,
    CfDataBarRuleInput,
    CfIconSetInput,
    CfIconSetRuleInput,
    CfValueObject,
    IconSetName,
    Workbook,
)


def _xf(num_fmt_id: int) -> formulon.CellXfInput:
    return formulon.CellXfInput(
        font_index=0,
        fill_index=0,
        border_index=0,
        num_fmt_id=num_fmt_id,
    )


def _part(package: bytes, name: str) -> bytes:
    with zipfile.ZipFile(io.BytesIO(package)) as z:
        return z.read(name)


def _replace_in_part(package: bytes, name: str, old: bytes, new: bytes) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(package)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == name:
                assert data.count(old) == 1, name
                data = data.replace(old, new)
            dst.writestr(info, data)
    return out.getvalue()


class _Base(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook.create_default()
        self.addCleanup(self.wb.close)
        self.ws = self.wb.sheet(0)


class StyleTableTests(_Base):
    def test_set_cell_style_xf(self) -> None:
        ooxml = self.wb.ooxml
        index = ooxml.add_cell_style_xf(_xf(2))
        ooxml.set_cell_style_xf(index, _xf(4))
        self.assertEqual(ooxml.get_cell_style_xf(index).num_fmt_id, 4)
        record = ooxml.get_cell_style_xf(index)
        ooxml.set_cell_style_xf(index, record)
        self.assertEqual(ooxml.get_cell_style_xf(index), record)
        with self.assertRaises(formulon.FormulonError) as caught:
            ooxml.set_cell_style_xf(index + 1000, _xf(4))
        self.assertEqual(caught.exception.code, formulon.StatusCode.INDEX_OUT_OF_RANGE)

    def test_list_number_formats(self) -> None:
        ooxml = self.wb.ooxml
        first = ooxml.add_number_format('0.000" kg"')
        second = ooxml.add_number_format('0.0" m"')
        listed = ooxml.list_number_formats()
        self.assertIsInstance(listed[0], formulon.NumberFormat)
        ids = [f.num_fmt_id for f in listed]
        self.assertEqual(ids, sorted(ids))
        by_id = {f.num_fmt_id: f.number_format for f in listed}
        self.assertEqual(by_id[first], '0.000" kg"')
        self.assertEqual(by_id[second], '0.0" m"')

    def test_add_number_format_reads_the_code_as_typed(self) -> None:
        self.wb.set_profile_id("mac-365-ja_JP")
        ooxml = self.wb.ooxml
        comma = ooxml.add_number_format("0\u3001")
        self.assertEqual(ooxml.get_number_format(comma), "0,")
        self.assertEqual(ooxml.add_number_format("0,"), comma)
        self.assertEqual(ooxml.add_number_format("0\uff05"), 9)
        self.ws.update_cell_format("A1", number_format="0\u3002")
        self.assertEqual(self.ws.get_cell_format("A1").number_format, "0.")
        self.assertEqual(ooxml.get_dxf(ooxml.add_dxf(formulon.DxfInput(number_format="0\uff05"))).number_format, "0%")

    def test_add_number_format_reads_a_currency_sign_as_the_locale_currency(self) -> None:
        self.wb.set_profile_id("mac-365-ja_JP")
        ooxml = self.wb.ooxml
        currency = ooxml.add_number_format("$0")
        self.assertEqual(ooxml.get_number_format(currency), "$0")
        self.assertEqual(ooxml.add_number_format('"$"0'), currency)
        self.assertEqual(ooxml.add_number_format("\uff040"), currency)
        literal = ooxml.add_number_format('"\u00a5"0')
        self.assertNotEqual(literal, currency)
        self.ws.update_cell_format("A1", number_format="$0")
        self.assertEqual(self.ws.get_cell_format("A1").number_format, "$0")
        self.assertEqual(ooxml.get_dxf(ooxml.add_dxf(formulon.DxfInput(number_format="$0"))).number_format, "$0")

    def test_add_number_format_reuses_a_code_saved_alike(self) -> None:
        ooxml = self.wb.ooxml
        held = ooxml.add_number_format("d,")
        self.assertEqual(ooxml.add_number_format("d\\,"), held)
        other = ooxml.add_number_format("h\\,")
        self.assertEqual(ooxml.add_number_format("h,"), other)

    def test_add_number_format_refuses_a_new_code_past_the_custom_cap(self) -> None:
        ooxml = self.wb.ooxml
        for i in range(206):
            ooxml.add_number_format(f'0"c{i}"')
        with self.assertRaises(formulon.FormulonError) as err:
            ooxml.add_number_format('0"new"')
        self.assertEqual(err.exception.code, formulon.StatusCode.PRECONDITION_FAILED)
        with self.assertRaises(formulon.FormulonError) as err:
            ooxml.add_dxf(formulon.DxfInput(number_format='0"new"'))
        self.assertEqual(err.exception.code, formulon.StatusCode.PRECONDITION_FAILED)
        self.assertGreaterEqual(ooxml.add_number_format('0"c0"'), 164)
        self.assertEqual(ooxml.add_number_format("0.00"), 2)

    def test_a_new_code_excel_refuses_raises_invalid_argument_from_every_setter(self) -> None:
        ooxml = self.wb.ooxml
        with self.assertRaises(formulon.InvalidArgumentError):
            ooxml.add_number_format("0d")
        with self.assertRaises(formulon.InvalidArgumentError):
            ooxml.add_dxf(formulon.DxfInput(number_format="General0"))
        with self.assertRaises(formulon.InvalidArgumentError):
            self.ws.update_cell_format("A1", number_format="@0")
        self.assertEqual(ooxml.add_number_format('0"x"'), 164)

    def test_a_loaded_code_excel_refuses_is_kept_and_saved(self) -> None:
        # The setters refuse such a code; one read from a file is kept, and both saves write it with its literals
        # escaped, rendering every value as before.
        cases = (("#0#", "#0d", "#0d"), ("0.000", "0.00d", "0\\.00d"))
        values = (45356, -1.5, 0, 0.25)
        for stored, refused, written in cases:
            with self.assertRaises(formulon.InvalidArgumentError):
                self.wb.ooxml.add_number_format(refused)
            for fmt, part, enc in (
                (formulon.WorkbookFormat.XLSX, "xl/styles.xml", "utf-8"),
                (formulon.WorkbookFormat.XLSB, "xl/styles.bin", "utf-16-le"),
            ):
                with self.subTest(code=refused, fmt=fmt):
                    src = Workbook.create_default()
                    self.addCleanup(src.close)
                    # A cell uses the record: a loaded record no xf uses is not saved.
                    for row, value in enumerate(values, start=1):
                        src.sheet(0).set_number("A%d" % row, value)
                        src.sheet(0).update_cell_format("A%d" % row, number_format=stored)
                    package = _replace_in_part(src.save(format=fmt), part, stored.encode(enc), refused.encode(enc))
                    loaded = Workbook.load(package)
                    self.addCleanup(loaded.close)
                    self.assertEqual(loaded.sheet(0).get_cell_format("A1").number_format, refused)
                    shown = [loaded.sheet(0).get_display_text("A%d" % row).text for row in range(1, len(values) + 1)]
                    package = loaded.save(format=fmt)
                    saved = _part(package, part)
                    self.assertEqual(saved.count(written.encode(enc)), 1)
                    self.assertNotIn(stored.encode(enc), saved)
                    again = Workbook.load(package)
                    self.addCleanup(again.close)
                    self.assertEqual(again.sheet(0).get_cell_format("A1").number_format, written)
                    self.assertEqual(
                        [again.sheet(0).get_display_text("A%d" % row).text for row in range(1, len(values) + 1)], shown
                    )

    def test_an_added_code_is_saved_with_its_literals_escaped(self) -> None:
        # The getter returns the code as entered until a save; the reloaded book holds the code as saved.
        rows = (("d,", "d\\,"), (":d", "\\:d"), ("General%", "General\\%"), ("0;0;0;General", "0;0;0"))
        for code, written in rows:
            for fmt in (formulon.WorkbookFormat.XLSX, formulon.WorkbookFormat.XLSB):
                with self.subTest(code=code, fmt=fmt):
                    src = Workbook.create_default()
                    self.addCleanup(src.close)
                    src.sheet(0).set_number("A1", 45356.25)
                    src.sheet(0).update_cell_format("A1", number_format=code)
                    self.assertEqual(src.sheet(0).get_cell_format("A1").number_format, code)
                    shown = src.sheet(0).get_display_text("A1").text
                    again = Workbook.load(src.save(format=fmt))
                    self.addCleanup(again.close)
                    self.assertEqual(again.sheet(0).get_cell_format("A1").number_format, written)
                    self.assertEqual(again.sheet(0).get_display_text("A1").text, shown)


class CellStyleTests(_Base):
    def test_cell_style_name_only_defaults(self) -> None:
        style = CellStyle(name="Mine")
        self.assertEqual((style.style_xf_index, style.outline_level, style.hidden), (0, 0, False))
        # Only the RowLevel_n / ColLevel_n built-ins (builtin_id 1 and 2) carry an outline level.
        self.wb.set_cell_style(CellStyle(name="RowLevel_3", builtin_id=1, outline_level=2))
        read = self.wb.get_cell_style("RowLevel_3")
        self.assertEqual(read.outline_level, 2)
        self.assertFalse(hasattr(read, "i_level"))
        self.wb.set_cell_style(style)
        self.assertEqual(self.wb.get_cell_style("Mine").style_xf_index, 0)


class WorkbookFormatTests(unittest.TestCase):
    def test_ordinals(self) -> None:
        fmt = formulon.WorkbookFormat
        self.assertEqual((fmt.XLSX, fmt.XLSB), (0, 1))
        self.assertFalse(hasattr(fmt, "UNKNOWN"))
        self.assertEqual([m.name for m in fmt], ["XLSX", "XLSB"])

    def test_save_default_and_binary_round_trip(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).set_value("A1", 3)
            plain = wb.save()
            binary = wb.save(format=formulon.WorkbookFormat.XLSB)
        self.assertEqual(plain[:2], b"PK")
        for data in (plain, binary):
            with Workbook.load(data) as again:
                self.assertEqual(again.sheet(0).get_value("A1"), 3.0)


class CfTests(_Base):
    def test_match_icon_fields(self) -> None:
        for i, value in enumerate((1, 50, 100)):
            self.ws.set_value(i, 0, value)
        self.ws.add_cf_rule(
            CfIconSetRuleInput(
                ranges=["A1:A3"],
                icon_set=CfIconSetInput(0, [CfValueObject(1, "33"), CfValueObject(1, "67")]),
            )
        )
        cells = self.ws.evaluate_cf_range("A1:A3")
        icons = [m.icon for cell in cells for m in cell.matches if m.icon is not None]
        self.assertEqual(len(icons), 3)
        self.assertTrue(all(icon.icon_set == IconSetName.THREE_ARROWS for icon in icons))
        self.assertEqual(sorted(icon.icon_index for icon in icons), [0, 1, 2])
        self.assertFalse(hasattr(icons[0], "set_name"))
        self.assertFalse(hasattr(icons[0], "index"))

    def test_data_bar_min_max(self) -> None:
        bar = CfDataBarInput(
            min=CfValueObject(3),
            max=CfValueObject(4),
            fill=formulon.Color(formulon.ColorKind.RGB, argb=0xFF0000FF),
        )
        self.ws.add_cf_rule(CfDataBarRuleInput(ranges=["A1:A3"], data_bar=bar))
        (rule,) = self.ws.list_cf_rules()
        self.assertEqual((rule.data_bar.min, rule.data_bar.max), (CfValueObject(3), CfValueObject(4)))
        self.assertFalse(hasattr(rule.data_bar, "minimum"))
        self.assertFalse(hasattr(rule.data_bar, "maximum"))


class TableStyleDefaultsTests(_Base):
    def test_names(self) -> None:
        self.wb.update_table_style_defaults(table_style_name="TableStyleLight1", pivot_style_name="PivotStyleLight2")
        defaults = self.wb.get_table_style_defaults()
        self.assertEqual(
            (defaults.table_style_name, defaults.pivot_style_name), ("TableStyleLight1", "PivotStyleLight2")
        )
        self.assertFalse(hasattr(defaults, "table_style"))
        self.wb.update_table_style_defaults(pivot_style_name=None)
        defaults = self.wb.get_table_style_defaults()
        self.assertEqual((defaults.table_style_name, defaults.pivot_style_name), ("TableStyleLight1", None))


class FontPatchSchemeTests(_Base):
    """A patch stating a font name unlinks the font from the theme, even the current name; size-only patches keep the link."""

    def _cell_font(self):
        return self.ws.get_cell_format("B2").font

    def test_a_new_name_without_scheme_unlinks_from_the_theme(self) -> None:
        wb = formulon.Workbook.create_for_profile("mac-365-ja_JP")
        ws = wb.sheet(0)
        self.assertEqual(ws.get_cell_format("B2").font.scheme, formulon.FontScheme.MINOR)
        ws.update_cell_format("B2", font={"size_pt": 14.0})
        self.assertEqual(ws.get_cell_format("B2").font.scheme, formulon.FontScheme.MINOR)
        ws.update_cell_format("B2", font={"name": ws.get_cell_format("B2").font.name})
        self.assertEqual(ws.get_cell_format("B2").font.scheme, formulon.FontScheme.NONE)
        ws.update_cell_format("B2", font={"name": "Arial"})
        font = ws.get_cell_format("B2").font
        self.assertEqual((font.name, font.scheme), ("Arial", formulon.FontScheme.NONE))
        self.assertEqual((font.family, font.charset), (formulon.FontFamily.SWISS, None))

    def test_a_stated_scheme_wins(self) -> None:
        wb = formulon.Workbook.create_for_profile("mac-365-ja_JP")
        ws = wb.sheet(0)
        ws.update_cell_format("B2", font={"name": "Arial", "scheme": formulon.FontScheme.MAJOR})
        self.assertEqual(ws.get_cell_format("B2").font.scheme, formulon.FontScheme.MAJOR)


class CellRenameFaceTableTests(unittest.TestCase):
    """Renaming a cell font with only a name gives the family and charset Excel holds for the new face."""

    def _renamed(self, profile: str, name: str):
        wb = formulon.Workbook.create_for_profile(profile)
        self.addCleanup(wb.close)
        ws = wb.sheet(0)
        ws.update_cell_format("B2", font={"name": name})
        reloaded = formulon.Workbook.load(wb.save())
        self.addCleanup(reloaded.close)
        return reloaded.sheet(0).get_cell_format("B2").font

    def test_face_table(self) -> None:
        family = formulon.FontFamily
        cases = (
            ("mac-365-ja_JP", "游ゴシック", family.SWISS, 128),
            ("mac-365-ja_JP", "Aptos Narrow", None, None),
            ("mac-365-ja_JP", "游明朝", family.ROMAN, 128),
            ("mac-365-ja_JP", "Calibri", family.SWISS, None),
            ("mac-365-en_US", "游ゴシック", None, 128),
            ("mac-365-en_US", "Aptos Narrow", family.SWISS, None),
        )
        for profile, name, expected_family, expected_charset in cases:
            with self.subTest(profile=profile, name=name):
                font = self._renamed(profile, name)
                self.assertEqual(
                    (font.name, font.family, font.charset, font.scheme),
                    (name, expected_family, expected_charset, formulon.FontScheme.NONE),
                )

    def test_an_all_unchanged_font_patch_changes_nothing(self) -> None:
        with formulon.Workbook.create_for_profile("mac-365-ja_JP") as wb:
            ws = wb.sheet(0)
            before = ws.get_cell_format("B2")
            xfs = len(wb.ooxml.list_cell_xfs())
            ws.update_cell_format("B2", font={})
            self.assertEqual(ws.get_cell_format("B2"), before)
            self.assertEqual(len(wb.ooxml.list_cell_xfs()), xfs)


class DateEntryNumberFormatTests(unittest.TestCase):
    def test_a_date_in_a_general_cell_takes_the_builtin_id_under_ja(self) -> None:
        with formulon.Workbook.create_for_profile("mac-365-ja_JP") as wb:
            ws = wb.sheet(0)
            ws.set_value("B2", datetime.date(2024, 1, 31))
            xf = wb.ooxml.get_cell_xf(ws.ooxml.get_cell_xf_index("B2"))
            self.assertEqual(xf.num_fmt_id, 14)
            self.assertTrue(xf.apply_number_format)

    def test_a_formula_in_a_general_cell_takes_the_format_its_text_gives(self) -> None:
        with formulon.Workbook.create_for_profile("mac-365-ja_JP") as wb:
            ws = wb.sheet(0)

            def num_fmt(a1: str) -> int:
                return wb.ooxml.get_cell_xf(ws.ooxml.get_effective_style(a1).xf_index).num_fmt_id

            ws.update_cell_format("A1", number_format="0.00")
            ws.set_formula("B1", "=TODAY()")
            ws.set_formula("C1", "=SUM(A1)+1")
            ws.set_formula("D1", "=A1/2")
            ws.set_array_formula(formulon.ArrayFormula(range="E1", formula="=NOW()"))
            ws.update_cell_format("F1", number_format="0%")
            percent = num_fmt("F1")
            ws.set_formula("F1", "=NOW()")
            self.assertEqual(num_fmt("B1"), 14)
            self.assertEqual(num_fmt("C1"), num_fmt("A1"))
            self.assertEqual(num_fmt("D1"), 0)
            self.assertEqual(num_fmt("E1"), 0)
            self.assertEqual(num_fmt("F1"), percent)

    def test_a_formula_in_a_text_formatted_cell_is_stored_as_its_text(self) -> None:
        with formulon.Workbook.create_for_profile("mac-365-ja_JP") as wb:
            ws = wb.sheet(0)
            ws.update_cell_format("A1:A3", number_format="@")
            ws.set_formula("A1", "=1+1")
            ws.set_value("A2", "=1+")
            ws.set_array_formula(formulon.ArrayFormula(range="A3:A4", formula="=1+1"))
            ws.update_cell_format("B1", number_format="0;-0;0;@")
            ws.set_formula("B1", "=1+1")
            self.assertEqual(ws.get_value("A1"), "=1+1")
            self.assertIsNone(ws.get_formula("A1"))
            self.assertEqual(ws.get_value("A2"), "=1+")
            self.assertEqual(ws.get_value("A3"), "=1+1")
            self.assertEqual(ws.get_value("A4"), "=1+1")
            self.assertEqual(ws.get_formula("B1"), "=1+1")


class NormalFontInheritanceTests(_Base):
    def test_cleared_size_and_name_take_the_normal_font_and_cleared_colour_is_none(self) -> None:
        self.wb.set_default_font(formulon.Font(name="Arial", size_pt=14.0))
        self.assertEqual(self.wb.ooxml.get_font(0).size_pt, 14.0)
        self.ws.update_cell_format("B2", font={"name": "Courier New", "size_pt": 20.0, "color": "#FF0000"})
        self.assertEqual(self.ws.get_cell_format("B2").font.size_pt, 20.0)

        self.ws.update_cell_format("B2", font={"name": None, "size_pt": None, "color": None})
        font = self.ws.get_cell_format("B2").font
        self.assertEqual(font.size_pt, 14.0)
        self.assertEqual(font.name, "Arial")
        self.assertEqual(font.color.kind, formulon.ColorKind.NONE)

        added = self.wb.ooxml.add_font(formulon.Font(name="Courier New"))
        self.assertEqual(self.wb.ooxml.get_font(added).size_pt, 14.0)
        unnamed = self.wb.ooxml.add_font(formulon.Font(size_pt=9.0))
        self.assertEqual(self.wb.ooxml.get_font(unnamed).name, "Arial")

        self.wb.set_default_font(formulon.Font(name="Calibri"))
        self.assertEqual(self.wb.ooxml.get_font(0).size_pt, 14.0)


if __name__ == "__main__":
    unittest.main()
