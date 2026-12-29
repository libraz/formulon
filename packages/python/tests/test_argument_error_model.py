"""Argument errors: the class and status code each kind of bad argument raises.

A non-integer where an integer is required is a ``TypeError`` (every ``float``
and ``bool`` included); a negative position is an out-of-range failure; a
negative coordinate or quantity is an invalid argument; a value past the integer
width is a ``ValueError``. Only classes and codes are asserted, never message text.
"""

from __future__ import annotations

import copy
import unittest

import _chart_input

import formulon
from formulon import (
    CellAddress,
    CellRect,
    ChartLegendPosition,
    FormulaSyntaxError,
    FormulonError,
    GeometryMode,
    IndexOutOfRangeError,
    InvalidArgumentError,
    PivotAggregation,
    PivotAxis,
    PivotDataFieldInput,
    PivotInput,
    ShapeInput,
    SheetRect,
    StatusCode,
    TableInput,
    Workbook,
)

_PROFILE = "mac-365-de_DE"


class EnumOrdinalTests(unittest.TestCase):
    """An int32 enum field is passed through unnarrowed; the engine refuses an ordinal outside its enum."""

    def test_style_record_ordinals_outside_the_enum_are_invalid_arguments(self) -> None:
        cases = [
            (
                "fill.pattern",
                lambda wb: wb.ooxml.add_fill(formulon.Fill(pattern=300)),
                lambda wb: wb.ooxml.list_fills(),
            ),
            (
                "fill.foreground.kind",
                lambda wb: wb.ooxml.add_fill(formulon.Fill(pattern=1, foreground=formulon.Color(kind=300))),
                lambda wb: wb.ooxml.list_fills(),
            ),
            (
                "border.left.style",
                lambda wb: wb.ooxml.add_border(formulon.Border(left=formulon.BorderSide(style=300))),
                lambda wb: wb.ooxml.list_borders(),
            ),
            (
                "xf.horizontal",
                lambda wb: wb.ooxml.add_cell_xf(
                    formulon.CellXfInput(0, 0, 0, 0, alignment=formulon.Alignment(horizontal=300))
                ),
                lambda wb: wb.ooxml.list_cell_xfs(),
            ),
            (
                "xf.vertical",
                lambda wb: wb.ooxml.add_cell_xf(
                    formulon.CellXfInput(0, 0, 0, 0, alignment=formulon.Alignment(vertical=300))
                ),
                lambda wb: wb.ooxml.list_cell_xfs(),
            ),
        ]
        for label, call, read in cases:
            with self.subTest(field=label), Workbook.create_default() as wb:
                before = read(wb)
                with self.assertRaises(InvalidArgumentError):
                    call(wb)
                self.assertEqual(read(wb), before)

    def test_sheet_rule_ordinals_outside_the_enum_are_invalid_arguments(self) -> None:
        whole = formulon.ValidationType.WHOLE
        cases = [
            ("validation.type", lambda ws: ws.add_validation(formulon.DataValidationInput(type=300, ranges="A1"))),
            (
                "validation.operator",
                lambda ws: ws.add_validation(
                    formulon.DataValidationInput(type=whole, ranges="A1", operator=300, formula1="1")
                ),
            ),
            (
                "validation.error_style",
                lambda ws: ws.add_validation(
                    formulon.DataValidationInput(type=whole, ranges="A1", error_style=300, formula1="1")
                ),
            ),
            (
                "cf.operator",
                lambda ws: ws.add_cf_rule(
                    formulon.CfCellIsRuleInput(ranges=[CellRect(0, 0, 0, 0)], operator=300, formula1="5")
                ),
            ),
        ]
        for label, call in cases:
            with self.subTest(field=label), Workbook.create_default() as wb:
                ws = wb.sheet(0)
                with self.assertRaises(InvalidArgumentError):
                    call(ws)
                self.assertEqual(ws.list_validations(), [])
                self.assertEqual(ws.list_cf_rules(), [])


class ErrorContextTests(unittest.TestCase):
    """An error context names a member as the message does."""

    def test_a_field_value_holds_the_public_path(self) -> None:
        rule = formulon.DataValidationInput(type=formulon.ValidationType.CUSTOM, ranges="A1", formula1="=(")
        with Workbook.create_default() as wb, self.assertRaises(FormulaSyntaxError) as caught:
            wb.sheet(0).add_validation(rule)
        self.assertRegex(caught.exception.context, r"^field=validation\.formula1(?: |$)")

    def test_a_leading_key_holds_the_public_path(self) -> None:
        with Workbook.create_default() as wb, self.assertRaises(InvalidArgumentError) as caught:
            wb.ooxml.add_font(formulon.Font(name="Arial", size_pt=500.0))
        self.assertEqual(caught.exception.message, "WorkbookOoxml.add_font record.size_pt must be in 1..409")
        self.assertRegex(caught.exception.context, r"^record\.size_pt=500(\.0+)?$")

    def test_a_position_past_the_count_is_keyed_by_the_argument(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for lookup, expected in ((ws.table, "table=3 count=0"), (ws.pivot, "pivot=3 count=0")):
                with self.subTest(expected=expected), self.assertRaises(IndexOutOfRangeError) as caught:
                    lookup(3)
                self.assertEqual(caught.exception.context, expected)

    def test_a_non_finite_page_margin_names_the_argument(self) -> None:
        with Workbook.create_default() as wb, self.assertRaises(InvalidArgumentError) as caught:
            wb.sheet(0).update_page_margins(left_in=float("nan"))
        self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)
        self.assertEqual(caught.exception.message, "Sheet.update_page_margins left_in must be finite and not negative")
        self.assertEqual(caught.exception.context, "left_in=NaN")

    def test_a_non_finite_font_size_patch_is_refused_by_the_engine(self) -> None:
        with Workbook.create_default() as wb:
            for value, spelled in ((float("nan"), "NaN"), (float("inf"), "Infinity")):
                with self.subTest(value=value), self.assertRaises(InvalidArgumentError) as caught:
                    wb.sheet(0).update_cell_format("A1", font={"size_pt": value})
                self.assertEqual(caught.exception.message, "Sheet.update_cell_format font.size_pt must be finite")
                self.assertEqual(caught.exception.context, f"font.size_pt={spelled}")

    def test_engine_checked_sizes_and_angles_carry_the_engine_constraint(self) -> None:
        nan = float("nan")
        constraint = "must be finite and not negative"
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_text(0, 0, "Product")
            ws.add_table(TableInput(range=CellRect(0, 0, 1, 0), name="Sales", columns=["Product"]))
            anchor = formulon.DrawingAnchorInput(from_row=4, from_col=3, to_row=14, to_col=5)
            slicer = ws.add_slicer("Sales", 0, formulon.SlicerInput(anchor=anchor))
            shape = ws.add_shape(ShapeInput(anchor=anchor))
            cases = (
                (
                    f"Sheet.add_slicer spec.row_height_pt {constraint}",
                    lambda: ws.add_slicer("Sales", 0, formulon.SlicerInput(anchor=anchor, row_height_pt=nan)),
                ),
                (f"Slicer.update row_height_pt {constraint}", lambda: slicer.update(row_height_pt=nan)),
                (f"Sheet.update_view split_x_twips {constraint}", lambda: ws.update_view(split_x_twips=nan)),
                (f"Sheet.update_view split_y_twips {constraint}", lambda: ws.update_view(split_y_twips=nan)),
            )
            for expected, call in cases:
                with self.subTest(expected=expected), self.assertRaises(InvalidArgumentError) as caught:
                    call()
                self.assertEqual(caught.exception.message, expected)
            picture = ws.add_picture(
                b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
                b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89"
            )
            rotations = (
                (
                    r"^Sheet\.add_shape spec\.rotation_deg ",
                    lambda: ws.add_shape(ShapeInput(anchor=anchor, rotation_deg=nan)),
                ),
                (r"^\w+\.update rotation_deg ", lambda: shape.update(rotation_deg=nan)),
                (r"^\w+\.update rotation_deg ", lambda: picture.update(rotation_deg=nan)),
            )
            for prefix, call in rotations:
                with self.subTest(prefix=prefix), self.assertRaises(InvalidArgumentError) as caught:
                    call()
                self.assertRegex(caught.exception.message, prefix)

    def test_a_nan_value_is_an_invalid_argument(self) -> None:
        value = formulon.Value(kind=formulon.ValueKind.NUMBER, number=float("nan"))
        with Workbook.create_default() as wb:
            calls = (lambda: wb.format_value(value, "0"), lambda: wb.sheet(0).validate_value(0, 0, value))
            for call in calls:
                with self.assertRaises(InvalidArgumentError) as caught:
                    call()
                self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)
                self.assertEqual(caught.exception.context, "value=NaN")

    def test_an_empty_number_format_is_keyed_by_the_argument(self) -> None:
        with Workbook.create_default() as wb, self.assertRaises(InvalidArgumentError) as caught:
            wb.sheet(0).update_cell_format("A1", number_format="")
        self.assertEqual(caught.exception.context, "number_format=")

    def test_a_lookup_is_keyed_by_the_argument(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            cases = (
                (lambda: ws.pivot(-1), "pivot=-1"),
                (lambda: wb.sheet(-1), "key=-1"),
                (lambda: wb.sheet(5), "key=5 sheet_count=1"),
                (lambda: wb.remove_sheet(5), "sheet=5 sheet_count=1"),
                (lambda: wb.pivot_cache(99), "cache_id=99"),
                (lambda: ws.drawing(99), "object_id=99"),
            )
            for call, expected in cases:
                with self.subTest(expected=expected), self.assertRaises(FormulonError) as caught:
                    call()
                self.assertEqual(caught.exception.context, expected)

    def test_a_keyed_position_past_the_count_is_refused_by_the_binding(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            cases = (
                ("remove_validation", ws.remove_validation, "validation"),
                ("get_validation", ws.get_validation, "validation"),
                ("remove_protected_range", ws.remove_protected_range, "protected_range"),
                ("get_protected_range", ws.get_protected_range, "protected_range"),
                ("remove_sparkline_group", ws.remove_sparkline_group, "sparkline_group"),
            )
            for method, call, path in cases:
                with self.subTest(method=method), self.assertRaises(IndexOutOfRangeError) as caught:
                    call(3)
                self.assertEqual(caught.exception.message, f"Sheet.{method} {path} 3 is out of range (0 items)")
                self.assertEqual(caught.exception.context, f"{path}=3 count=0")

    def test_a_member_is_quoted_as_it_was_passed(self) -> None:
        with Workbook.create_default() as wb:
            cache, pivot = _add_pivot(wb)
            ws = wb.sheet(0)
            wb.add_sheet("Other")
            gone = wb.add_sheet("x")
            wb.remove_sheet(gone)
            tables = wb.add_sheet("T")
            tables.set_text(0, 0, "Item")
            tables.set_text(0, 1, "Qty")
            table = tables.add_table(TableInput(range=CellRect(0, 0, 1, 1), name="Sales", columns=["Item", "Qty"]))
            chart = _chart_input.add_chart(ws, _chart_input.COLUMN, "Sheet1!$A$1:$B$3")
            sparkline_group = tables.add_sparkline_group(
                formulon.SparklineGroupInput(sparklines=[formulon.SparklineInput("Sheet1!A1:B1", "D1")])
            )
            custom = formulon.ValidationType.CUSTOM
            title = formulon.ChartTitle(kind=formulon.ChartTitleKind.TEXT)
            category = formulon.ChartAxisKind.CATEGORY
            nan_value = formulon.Value(kind=formulon.ValueKind.NUMBER, number=float("nan"))
            groups = (
                (
                    "lookups by name",
                    (
                        (lambda: wb.sheet("Nope"), 'key="Nope"'),
                        (lambda: wb.sheet(""), "key="),
                        (lambda: wb.remove_sheet("Nope"), 'sheet="Nope"'),
                        (lambda: wb.copy_sheet("Nope"), 'source="Nope"'),
                        (lambda: wb.add_sheet("y", insert_before="Nope"), 'insert_before="Nope"'),
                        (lambda: wb.remove_defined_name("N", "Nope"), 'scope="Nope"'),
                        (lambda: wb.table("Nope"), 'name="Nope"'),
                        (lambda: ws.table("Nope"), 'table="Nope"'),
                        (lambda: ws.pivot("Nope"), 'pivot="Nope"'),
                        (lambda: ws.add_slicer("Nope", 0, None), 'table="Nope"'),
                        (lambda: ws.add_slicer("Sales", "Nope", None), 'column="Nope"'),
                        (lambda: cache.list_field_shared_items("Nope"), 'field="Nope"'),
                        (lambda: pivot.get_field("Nope"), 'field_index="Nope"'),
                        (lambda: pivot.set_row_field_order(["Nope"]), 'fields[0]="Nope"'),
                        (lambda: ws.update_cf_rule("nope", priority=1), 'cf_rule="nope"'),
                        (lambda: ws.set_cf_rule_priority("nope", 1), 'cf_rule="nope"'),
                        (lambda: ws.remove_cf_rule("nope"), 'cf_rule="nope"'),
                        (lambda: ws.remove_validation("nope"), 'validation="nope"'),
                        (lambda: ws.update_validation("nope", allow_blank=True), 'validation="nope"'),
                        (lambda: ws.remove_sparkline_group("nope"), 'sparkline_group="nope"'),
                        (
                            lambda: ws.add_threaded_comment(
                                formulon.ThreadedCommentInput(cell="A1", parent_id="nope", person_id="nope", text="x")
                            ),
                            'comment.parent_id="nope"',
                        ),
                        (
                            lambda: _chart_input.add_chart(ws, _chart_input.COLUMN, "Nope!A1:B3"),
                            'input.range="Nope!A1:B3"',
                        ),
                        (lambda: table.update(range="Nope!A1"), 'range="Nope!A1"'),
                    ),
                ),
                (
                    "address and span text",
                    (
                        (lambda: ws.get_value("A1:B2"), 'a1="A1:B2"'),
                        (lambda: ws.get_value("S!A1"), 'a1="S!A1"'),
                        (lambda: ws["S!A1"], 'key="S!A1"'),
                        (lambda: ws.get_values("Sheet1!A1:B2"), 'range="Sheet1!A1:B2"'),
                        (
                            lambda: ws.add_validation(
                                formulon.DataValidationInput(type=custom, ranges="Sheet1!A1", formula1="=1")
                            ),
                            'validation.ranges[0]="Sheet1!A1"',
                        ),
                        (
                            lambda: ws.add_pivot(PivotInput(name="Q", cache_id=cache.cache_id, anchor="A1:B2")),
                            'input.anchor="A1:B2"',
                        ),
                        (lambda: ws.insert_rows("B"), 'span="B"'),
                        (lambda: ws.insert_rows("Sheet1!3:3"), 'span="Sheet1!3:3"'),
                        (lambda: ws.get_column_width_pt("B:D"), 'col="B:D"'),
                        (lambda: ws.get_column_width_pt("3"), 'col="3"'),
                        (
                            lambda: ws.set_print_titles(formulon.PrintTitlesInput(rows="B", columns=None)),
                            'titles.rows="B"',
                        ),
                        (
                            lambda: ws.set_print_titles(formulon.PrintTitlesInput(rows=None, columns="3")),
                            'titles.columns="3"',
                        ),
                    ),
                ),
                (
                    "nested members",
                    (
                        (lambda: chart.update_axis(99), "axis=99"),
                        (lambda: chart.update_axis(formulon.ChartAxisKey(category, plot=5)), "axis.plot=5 count=1"),
                        (lambda: chart.update_axis(formulon.ChartAxisKey(category, plot=-1)), "axis.plot=-1"),
                        (lambda: chart.update_axis(formulon.ChartAxisKind.SERIES), "axis.plot=0 kind=3"),
                        (
                            lambda: pivot.set_field_numeric_group(
                                0, formulon.PivotNumericGroupInput(interval=float("inf"))
                            ),
                            "group.interval=Infinity",
                        ),
                        (
                            lambda: cache.set_worksheet_source(
                                formulon.PivotWorksheetSourceInput(range="Sheet1!A1:B3", sheet="Other")
                            ),
                            'source.sheet="Other"',
                        ),
                        (
                            lambda: _chart_input.add_chart(ws, _chart_input.COLUMN, "A1:B3", title=title),
                            "field=input.title.text",
                        ),
                    ),
                ),
                (
                    "values and rectangles",
                    (
                        (
                            lambda: ws.get_values(CellRect(1, 0, 0, 0)),
                            "range.first_row=1 last_row=0 first_col=0 last_col=0",
                        ),
                        (lambda: ws.set_values(0, 0, [[1, 2], [3]]), "values[1]=[] count=1"),
                        (lambda: ws.set_values(1048575, 0, [[1], [2]]), "values=[] row=1048575 col=0 rows=2 cols=1"),
                        (lambda: ws.__setitem__("A1:B2", [[1]]), "value=[] rows=2 cols=2"),
                        (lambda: ws.set_value("A1", float("nan")), "value=NaN"),
                        (lambda: ws.set_values("A1", [[1, float("-inf")]]), "values[0][1]=-Infinity"),
                        (lambda: wb.format_value(nan_value, "0"), "value=NaN"),
                        (lambda: ws.validate_value(0, 0, nan_value), "value=NaN"),
                        (
                            lambda: formulon.get_collation_classes(
                                [nan_value], formulon.CollationStrength.COMPARE, "mac-365-en_US"
                            ),
                            "values[0].number=NaN",
                        ),
                        (lambda: wb.remove_pivot_cache(cache), f"cache_id={cache.cache_id} sheet_index=0"),
                    ),
                ),
                (
                    "empty lists and unknown picture ids",
                    (
                        (
                            lambda: ws.add_sparkline_group(formulon.SparklineGroupInput(sparklines=[])),
                            "spec.sparklines=[] count=0",
                        ),
                        (
                            lambda: tables.update_sparkline_group(sparkline_group, sparklines=[]),
                            "sparklines=[] count=0",
                        ),
                        (lambda: ws.set_value("G20", formulon.ExcelPicture(999)), "value.picture_id=999"),
                    ),
                ),
                (
                    "receiver keys",
                    (
                        (lambda: table.update(range=SheetRect(sheet=0, rect=CellRect(0, 0, 1, 1))), "sheet_index=2"),
                        (lambda: gone.get_value("A1"), 'sheet_name="x"'),
                    ),
                ),
            )
            for group, cases in groups:
                for call, expected in cases:
                    with self.subTest(group=group, expected=expected), self.assertRaises(FormulonError) as caught:
                        call()
                    self.assertEqual(caught.exception.context, expected)


class SheetReferenceTests(unittest.TestCase):
    def test_negative_sheet_index_is_a_sheet_index_failure(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(IndexOutOfRangeError) as caught:
                wb.sheet(-1)
            self.assertEqual(caught.exception.code, StatusCode.SHEET_INDEX_OUT_OF_RANGE)

    def test_past_the_end_sheet_index_is_a_sheet_index_failure(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(IndexOutOfRangeError) as caught:
                wb.sheet(5)
            self.assertEqual(caught.exception.code, StatusCode.SHEET_INDEX_OUT_OF_RANGE)

    def test_non_integers_are_type_errors(self) -> None:
        with Workbook.create_default() as wb:
            for bad in (1.5, 1.0, float("nan"), True, False, None, b"0"):
                with self.subTest(bad=bad):
                    with self.assertRaises(TypeError):
                        wb.sheet(bad)  # type: ignore[arg-type]

    def test_index_past_the_integer_width_is_a_value_error(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(ValueError) as caught:
                wb.sheet(2**64)
            self.assertNotIsInstance(caught.exception, FormulonError)

    def test_unknown_sheet_name_is_not_found(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(formulon.NotFoundError) as caught:
                wb.sheet("missing")
            self.assertEqual(caught.exception.code, StatusCode.NOT_FOUND)


class CoordinateTests(unittest.TestCase):
    def test_negative_coordinates_are_invalid_arguments(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for row, col in ((-1, 0), (0, -1)):
                with self.subTest(row=row, col=col):
                    with self.assertRaises(InvalidArgumentError) as caught:
                        ws.get_value(row, col)
                    self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)

    def test_a_coordinate_the_grid_cannot_hold_is_an_invalid_argument(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for row in (2**31, 2**32 + 5):
                with self.subTest(row=row):
                    with self.assertRaises(InvalidArgumentError):
                        ws.get_value(row, 0)

    def test_a_coordinate_past_the_integer_width_is_refused(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(ValueError):
                wb.sheet(0).get_value(0, 2**64)

    def test_non_integer_coordinates_are_type_errors(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for bad in (1.5, 2.0, True, "1", None):
                with self.subTest(bad=bad):
                    with self.assertRaises(TypeError):
                        ws.get_value(bad, 0)  # type: ignore[arg-type]

    def test_an_integer_like_object_is_accepted(self) -> None:
        class Index:
            def __index__(self) -> int:
                return 0

        with Workbook.create_default() as wb:
            wb.sheet(0).set_number(0, 0, 4.0)
            self.assertEqual(wb.sheet(0).get_typed_value(Index(), 0).number, 4.0)


class PositionTests(unittest.TestCase):
    @staticmethod
    def _table(wb: Workbook):
        ws = wb.sheet(0)
        ws.set_text(0, 0, "Product")
        ws.set_text(0, 1, "Amount")
        return ws.add_table(TableInput(range=CellRect(0, 0, 1, 1), name="Tbl", columns=["Product", "Amount"]))

    def test_negative_and_past_the_end_table_positions_are_out_of_range(self) -> None:
        with Workbook.create_default() as wb:
            self._table(wb)
            for position in (-1, 1):
                with self.subTest(position=position):
                    with self.assertRaises(IndexOutOfRangeError) as caught:
                        wb.sheet(0).table(position)
                    self.assertEqual(caught.exception.code, StatusCode.INDEX_OUT_OF_RANGE)

    def test_table_column_position(self) -> None:
        with Workbook.create_default() as wb:
            table = self._table(wb)
            with self.assertRaises(IndexOutOfRangeError) as caught:
                table.rename_column(-1, "x")
            self.assertEqual(caught.exception.code, StatusCode.INDEX_OUT_OF_RANGE)
            with self.assertRaises(TypeError):
                table.rename_column(1.0, "x")  # type: ignore[arg-type]

    def test_negative_pivot_position_is_out_of_range(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(IndexOutOfRangeError) as caught:
                wb.sheet(0).pivot(-1)
            self.assertEqual(caught.exception.code, StatusCode.INDEX_OUT_OF_RANGE)


class GeometryModeTests(unittest.TestCase):
    def test_an_integer_outside_the_enum_is_an_invalid_argument(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            for bad in (5, -1, 99):
                with self.subTest(mode=bad):
                    with self.assertRaises(InvalidArgumentError) as caught:
                        ws.get_column_width_pt(0, bad)  # type: ignore[arg-type]
                    self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)

    def test_a_non_integer_mode_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            for bad in ("1", 1.0, None, True):
                with self.subTest(mode=bad):
                    with self.assertRaises(TypeError):
                        wb.sheet(0).get_column_width_pt(0, bad)  # type: ignore[arg-type]

    def test_every_member_is_accepted(self) -> None:
        with Workbook.create_default() as wb:
            for mode in GeometryMode:
                with self.subTest(mode=mode.name):
                    self.assertGreaterEqual(wb.sheet(0).get_column_width_pt(0, mode), 0.0)


class SetValuesShapeTests(unittest.TestCase):
    def test_ragged_rows_are_an_invalid_argument(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(InvalidArgumentError) as caught:
                wb.sheet(0).set_values("A1", [[1, 2], [3]])
            self.assertEqual(caught.exception.code, StatusCode.INVALID_ARGUMENT)
            self.assertIsNone(wb.sheet(0).get_value("A1"))

    def test_a_grid_past_the_sheet_edge_is_an_invalid_argument(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(InvalidArgumentError):
                wb.sheet(0).set_values(1048575, 0, [[1], [2]])

    def test_a_non_sequence_grid_or_row_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            for bad in (5, [1, 2]):
                with self.subTest(grid=bad):
                    with self.assertRaises(TypeError):
                        wb.sheet(0).set_values("A1", bad)  # type: ignore[arg-type]


class ParseReferenceBaseTests(unittest.TestCase):
    def test_one_base_coordinate_alone_is_a_type_error(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError):
                wb.parse_reference("RC", base_row=1)
            with self.assertRaises(TypeError):
                wb.parse_reference("RC", base_col=1)

    def test_both_base_coordinates_are_accepted(self) -> None:
        with Workbook.create_default() as wb:
            ref = wb.parse_reference("R[-1]C", r1c1=True, base_row=5, base_col=5)
            self.assertEqual(ref.range, CellRect(4, 5, 4, 5))


class FormulaLocaleValidationTests(unittest.TestCase):
    def test_canonicalize_reports_a_syntax_error_in_the_localized_text(self) -> None:
        text = "=SUMME(1;"
        with self.assertRaises(FormulaSyntaxError) as caught:
            formulon.canonicalize_formula(text, _PROFILE)
        self.assertGreaterEqual(int(caught.exception.code), 1000)
        self.assertLessEqual(int(caught.exception.code), 1014)
        record = caught.exception.parse_error
        self.assertIsNotNone(record)
        self.assertEqual(record.end, len(text))

    def test_canonicalize_locates_an_error_in_the_caller_text(self) -> None:
        text = '=WENN(A1>0;SUMME(B1:B3;"x);0)'
        with self.assertRaises(FormulaSyntaxError) as caught:
            formulon.canonicalize_formula(text, _PROFILE)
        record = caught.exception.parse_error
        self.assertIsNotNone(record)
        self.assertEqual(record.start, 23)
        self.assertLessEqual(record.start, record.end)
        self.assertLessEqual(record.end, len(text))

    def test_localize_reports_a_syntax_error_in_the_canonical_text(self) -> None:
        text = "=SUM(1,"
        with self.assertRaises(FormulaSyntaxError) as caught:
            formulon.localize_formula(text, _PROFILE)
        record = caught.exception.parse_error
        self.assertIsNotNone(record)
        self.assertEqual(record.end, len(text))

    def test_a_valid_formula_round_trips(self) -> None:
        local = formulon.localize_formula("=SUM(1.5,2)", _PROFILE)
        self.assertEqual(local, "=SUMME(1,5;2)")
        self.assertEqual(formulon.canonicalize_formula(local, _PROFILE), "=SUM(1.5,2)")


class FormulaNotationTests(unittest.TestCase):
    """``r1c1`` / ``base_row`` / ``base_col`` of ``localize_formula`` / ``canonicalize_formula``, as ``parse_reference``."""

    _CASES = (
        ("mac-365-de_DE", "=SUM(C3,$B$2)", "=SUMME(Z(-2)S(-2);Z2S2)"),
        ("mac-365-es_ES", "=SUM(C3,$B$2)", "=SUMA(F[-2]C[-2];F2C2)"),
        ("mac-365-en_US", "=SUM(C3,$B$2)", "=SUM(R[-2]C[-2],R2C2)"),
    )

    def test_r1c1_round_trips_with_a_base(self) -> None:
        for profile, a1, local in self._CASES:
            with self.subTest(profile=profile):
                self.assertEqual(formulon.localize_formula(a1, profile, r1c1=True, base_row=4, base_col=4), local)
                self.assertEqual(formulon.canonicalize_formula(local, profile, r1c1=True, base_row=4, base_col=4), a1)

    def test_default_keeps_a1_and_the_base_alone_changes_nothing(self) -> None:
        a1 = "=SUM(C3,$B$2)"
        shown = formulon.localize_formula(a1, _PROFILE)
        self.assertEqual(shown, "=SUMME(C3;$B$2)")
        self.assertEqual(formulon.localize_formula(a1, _PROFILE, r1c1=False, base_row=4, base_col=4), shown)
        self.assertEqual(formulon.canonicalize_formula(shown, _PROFILE, base_row=4, base_col=4), a1)

    def test_absolute_references_need_no_base(self) -> None:
        local = formulon.localize_formula("=$A$1+SUM($1:$2)", _PROFILE, r1c1=True)
        self.assertEqual(local, "=Z1S1+SUMME(Z1:Z2)")
        self.assertEqual(formulon.canonicalize_formula(local, _PROFILE, r1c1=True), "=$A$1+SUM($1:$2)")

    def test_a_relative_reference_without_a_base_is_an_invalid_reference(self) -> None:
        text = "=SUM(A1,$B$2)"
        with self.assertRaises(FormulaSyntaxError) as caught:
            formulon.localize_formula(text, "mac-365-en_US", r1c1=True)
        self.assertEqual(caught.exception.code, StatusCode.PARSER_INVALID_REFERENCE)
        record = caught.exception.parse_error
        self.assertIsNotNone(record)
        self.assertEqual((record.start, record.end), (5, 7))
        with self.assertRaises(FormulaSyntaxError) as caught:
            formulon.canonicalize_formula("=1+Z(-1)S", _PROFILE, r1c1=True)
        self.assertEqual(caught.exception.code, StatusCode.PARSER_INVALID_REFERENCE)

    def test_arguments_are_checked_as_parse_reference_checks_them(self) -> None:
        for convert in (formulon.localize_formula, formulon.canonicalize_formula):
            with self.subTest(convert=convert.__name__):
                with self.assertRaises(TypeError):
                    convert("=1", _PROFILE, r1c1=True, base_row=1)
                with self.assertRaises(TypeError):
                    convert("=1", _PROFILE, r1c1=True, base_col=1)
                with self.assertRaises(TypeError):
                    convert("=1", _PROFILE, r1c1=1)  # type: ignore[arg-type]
                with self.assertRaises(TypeError):
                    convert("=1", _PROFILE, r1c1=True, base_row=True, base_col=0)  # type: ignore[arg-type]
                with self.assertRaises(FormulonError):
                    convert("=1", _PROFILE, base_row=1048576, base_col=0)
                with self.assertRaises(TypeError):
                    convert("=1", _PROFILE, True)  # type: ignore[misc]
                with self.assertRaises(TypeError):
                    convert("=1", _PROFILE, r1c1=True, base=1)  # type: ignore[call-arg]
                with Workbook.create_default() as wb:
                    with self.assertRaises(TypeError):
                        wb.parse_reference("RC", r1c1=True, base_row=1)


def _add_pivot(wb: Workbook):
    ws = wb.sheet(0)
    ws.set_text(0, 0, "Region")
    ws.set_text(0, 1, "Amount")
    ws.set_text(1, 0, "East")
    ws.set_number(1, 1, 10)
    ws.set_text(2, 0, "West")
    ws.set_number(2, 1, 30)
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(formulon.PivotWorksheetSourceInput(range="A1:B3", sheet="Sheet1"))
    cache.add_field("Region")
    cache.add_field("Amount")
    for region, amount in (("East", 10), ("West", 30)):
        record = cache.add_record()
        cache.set_record_value(record, 0, region)
        cache.set_record_value(record, 1, amount)
    pivot = ws.add_pivot(PivotInput(name="P1", cache_id=cache.cache_id, anchor=CellAddress(0, 4)))
    pivot.set_field_axis("Region", PivotAxis.ROW)
    pivot.set_field_axis("Amount", PivotAxis.VALUE)
    amount = pivot.get_field("Amount").cache_field_index
    pivot.add_data_field(PivotDataFieldInput(name="Sum", field_index=amount, aggregation=PivotAggregation.SUM))
    return cache, pivot


class BoundedSettingTests(unittest.TestCase):
    """A bounded setting is a signed integer: a negative is an invalid argument, 2**31 and up a ``ValueError``."""

    def _refused(self, call) -> None:
        for value in (-1, -(2**31)):
            with self.subTest(value=value), self.assertRaises(InvalidArgumentError):
                call(value)
        for value in (2**31, 2**32):
            with self.subTest(value=value), self.assertRaises(ValueError):
                call(value)

    def test_alignment_indent_and_rotation(self) -> None:
        with Workbook.create_default() as wb:
            for name in ("indent", "text_rotation"):

                def add(value, name=name):
                    wb.ooxml.add_cell_xf(
                        formulon.CellXfInput(
                            font_index=0,
                            fill_index=0,
                            border_index=0,
                            num_fmt_id=0,
                            alignment=formulon.Alignment(**{name: value}),
                        )
                    )

                with self.subTest(field=name):
                    self._refused(add)

    def test_pivot_options_indent_and_page_wrap(self) -> None:
        with Workbook.create_default() as wb:
            _, pivot = _add_pivot(wb)
            for name in ("indent", "page_wrap"):
                with self.subTest(field=name):
                    self._refused(lambda value, name=name: pivot.update_options(**{name: value}))

    def test_pivot_cache_missing_items_limit(self) -> None:
        with Workbook.create_default() as wb:
            cache, _ = _add_pivot(wb)
            self._refused(lambda value: cache.update_options(missing_items_limit=value))

    def test_iterative_iteration_cap(self) -> None:
        with Workbook.create_default() as wb:
            self._refused(lambda value: wb.update_iterative(max_iterations=value))

    def test_sheet_zoom_and_print_scale(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            self._refused(lambda value: ws.update_view(zoom_pct=value))
            self._refused(lambda value: ws.update_page_setup(scale_pct=value))

    def test_cell_style_built_in_ordinal_and_outline_level(self) -> None:
        with Workbook.create_default() as wb:
            self._refused(lambda value: wb.set_cell_style(formulon.CellStyle("S", builtin_id=value)))
            self._refused(lambda value: wb.set_cell_style(formulon.CellStyle("S", builtin_id=2, outline_level=value)))

    def test_outline_level(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            self._refused(lambda value: ws.set_column_outline(0, 0, value))
            self._refused(lambda value: ws.set_row_outline(0, 0, value))


class HandleCopyTests(unittest.TestCase):
    def _handles(self, wb: Workbook) -> dict:
        ws = wb.sheet(0)
        cache, pivot = _add_pivot(wb)
        table_sheet = wb.add_sheet("T")
        table_sheet.set_text(0, 0, "Product")
        table_sheet.set_text(0, 1, "Amount")
        table = table_sheet.add_table(TableInput(range=CellRect(0, 0, 1, 1), name="Tbl", columns=["Product", "Amount"]))
        chart = _chart_input.add_chart(ws, _chart_input.COLUMN, "Sheet1!$A$1:$B$3", legend=ChartLegendPosition.RIGHT)
        shape = ws.add_shape(
            ShapeInput(
                preset_geometry="rect",
                anchor=formulon.DrawingAnchorInput(
                    kind=formulon.AnchorKind.ONE_CELL, from_row=2, width_emu=914400, height_emu=457200
                ),
            )
        )
        return {
            "Workbook": wb,
            "WorkbookOoxml": wb.ooxml,
            "Sheet": ws,
            "SheetOoxml": ws.ooxml,
            "Table": table,
            "Pivot": pivot,
            "PivotCache": cache,
            "Chart": chart,
            "Shape": shape,
        }

    def test_copy_deepcopy_and_serialization_are_type_errors(self) -> None:
        with Workbook.create_default() as wb:
            for name, handle in self._handles(wb).items():
                with self.subTest(handle=name):
                    with self.assertRaises(TypeError):
                        copy.copy(handle)
                    with self.assertRaises(TypeError):
                        copy.deepcopy(handle)
                    # The hook the stdlib serializer calls, at every protocol it supports.
                    for protocol in range(6):
                        with self.assertRaises(TypeError):
                            handle.__reduce_ex__(protocol)

    def test_the_original_stays_usable_after_a_refused_copy(self) -> None:
        with Workbook.create_default() as wb:
            handles = self._handles(wb)
            for handle in handles.values():
                with self.assertRaises(TypeError):
                    copy.copy(handle)
                with self.assertRaises(TypeError):
                    copy.deepcopy(handle)
            self.assertFalse(wb.closed)
            self.assertEqual(wb.sheet(0).get_value(0, 0), "Region")
            self.assertEqual(handles["Table"].name, "Tbl")

    def test_the_refusal_names_the_class_and_the_supported_route(self) -> None:
        with Workbook.create_default() as wb:
            with self.assertRaises(TypeError) as caught:
                copy.copy(wb)
            self.assertIn("Workbook", str(caught.exception))
            self.assertIn("save", str(caught.exception))

    def test_save_and_load_is_the_supported_copy(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).set_number(0, 0, 9.0)
            with Workbook.load(wb.save()) as other:
                self.assertEqual(other.sheet(0).get_typed_value(0, 0).number, 9.0)
            self.assertFalse(wb.closed)


if __name__ == "__main__":
    unittest.main()
