"""``None`` on a defaulted field of a whole input record stores what omitting the field stores."""

from __future__ import annotations

import dataclasses
import datetime
import unittest
from typing import Any, Callable

from test_pivot_refresh import _build

from formulon import (
    AutoFilter,
    AutoFilterColumn,
    AutoFilterDateGroup,
    AutoFilterInput,
    AutoFilterSortCondition,
    AutoFilterSortState,
    Border,
    BorderSide,
    CellAddress,
    CellRect,
    CellStyle,
    CellXfInput,
    CfCellIsRuleInput,
    CfIconSetInput,
    CfIconSetRuleInput,
    CfValueObject,
    CfValueObjectType,
    ChartInput,
    ChartPlotType,
    ChartSourceInput,
    Color,
    ColorKind,
    ComparisonOperator,
    DataValidationInput,
    DefinedNameInput,
    Fill,
    FillPattern,
    FilterKind,
    Font,
    GradientFill,
    GradientStop,
    HostFunctionInput,
    HostParamInput,
    IconSetName,
    PageBreakInput,
    PersonInput,
    PivotAxis,
    PivotDataFieldInput,
    PivotDateGroupInput,
    PivotDatePeriod,
    PivotFilterInput,
    PivotFilterKind,
    PivotInput,
    ProtectedRangeInput,
    SheetSelectionInput,
    SparklineGroupInput,
    SparklineInput,
    TableInput,
    TableStyle,
    TableStyleElement,
    TableStyleElementType,
    ThreadedCommentInput,
    ValidationType,
    Workbook,
    WorkbookProtectionInput,
)

PERSON = "{11111111-1111-1111-1111-111111111111}"
COMMENT = "{22222222-2222-2222-2222-222222222222}"


class NoneTakesDefaultTests(unittest.TestCase):
    def assert_same_as_omitted(self, store: Callable[[Workbook, bool], Any]) -> None:
        """``store(wb, explicit_none)`` writes one record and returns it as read back."""
        results = []
        for explicit_none in (False, True):
            with Workbook.create_default() as wb:
                results.append(store(wb, explicit_none))
        self.assertEqual(results[0], results[1])

    def test_page_breaks(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = dict(first=None, last=None, manual=None) if explicit_none else {}
            ws.set_row_break(5, PageBreakInput(**nones))
            ws.set_column_break(3, PageBreakInput(**nones))
            return ws.list_row_breaks(), ws.list_column_breaks()

        self.assert_same_as_omitted(store)

    def test_protected_range_spin_count(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = dict(spin_count=None) if explicit_none else {}
            ws.add_protected_range(ProtectedRangeInput(name="r", ranges="A1:B2", **nones))
            return ws.list_protected_ranges()

        self.assert_same_as_omitted(store)

    def test_selection_ranges(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = dict(ranges=None) if explicit_none else {}
            ws.set_selection(SheetSelectionInput(active="B2", **nones))
            return ws.get_selection()

        self.assert_same_as_omitted(store)

    def test_threaded_comment_done_and_mentions(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            wb.add_person(PersonInput(id=PERSON, display_name="Alice"))
            ws = wb.sheet(0)
            nones: Any = dict(done=None, mentions=None) if explicit_none else {}
            ws.add_threaded_comment(ThreadedCommentInput(person_id=PERSON, text="hi", id=COMMENT, **nones))
            return [dataclasses.replace(c, created=None) for c in ws.list_threaded_comments()]

        self.assert_same_as_omitted(store)

    def test_validation_operator_and_error_style(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            nones: Any = (
                dict(
                    operator=None,
                    error_style=None,
                    allow_blank=None,
                    show_input_message=None,
                    show_error_message=None,
                    show_in_cell_dropdown=None,
                )
                if explicit_none
                else {}
            )
            ws.add_validation(
                DataValidationInput(type=ValidationType.WHOLE, ranges="A1", formula1="1", formula2="9", **nones)
            )
            return [dataclasses.replace(v, id="") for v in ws.list_validations()]

        self.assert_same_as_omitted(store)

    def test_cell_xf_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = (
                dict(
                    apply_number_format=None,
                    apply_font=None,
                    apply_fill=None,
                    apply_border=None,
                    apply_alignment=None,
                    apply_protection=None,
                    quote_prefix=None,
                    style_xf_index=None,
                )
                if explicit_none
                else {}
            )
            record = CellXfInput(font_index=0, fill_index=0, border_index=0, num_fmt_id=2, **nones)
            index = wb.ooxml.add_cell_xf(record)
            wb.ooxml.set_cell_xf(index, record)
            style_index = wb.ooxml.add_cell_style_xf(record)
            wb.ooxml.set_cell_style_xf(style_index, record)
            return wb.ooxml.get_cell_xf(index), wb.ooxml.get_cell_style_xf(style_index)

        self.assert_same_as_omitted(store)

    def test_font_enums(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(underline=None, vert_align=None, scheme=None) if explicit_none else {}
            return wb.ooxml.get_font(wb.ooxml.add_font(Font(name="Arial", size_pt=12.0, **nones)))

        self.assert_same_as_omitted(store)

    def test_fill_pattern_and_colors(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(pattern=None, foreground=None, background=None) if explicit_none else {}
            return wb.ooxml.get_fill(wb.ooxml.add_fill(Fill(**nones)))

        self.assert_same_as_omitted(store)

    def test_border_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            side: Any = dict(style=None, color=None) if explicit_none else {}
            flags: Any = dict(diagonal_up=None, diagonal_down=None) if explicit_none else {}
            return wb.ooxml.get_border(wb.ooxml.add_border(Border(left=BorderSide(**side), **flags)))

        self.assert_same_as_omitted(store)

    def test_fill_gradient_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            gradient: Any = dict(type=None, angle_deg=None, left=None, right=None, top=None, bottom=None)
            stop: Any = dict(position=None, color=None)
            if not explicit_none:
                gradient, stop = {}, {}
            fill = Fill(gradient=GradientFill(stops=[GradientStop(**stop)], **gradient))
            return wb.ooxml.get_fill(wb.ooxml.add_fill(fill))

        self.assert_same_as_omitted(store)

    def test_table_style_flags(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(pivot=None, table=None) if explicit_none else {}
            size: Any = dict(size=None) if explicit_none else {}
            element = TableStyleElement(type=TableStyleElementType.HEADER_ROW, **size)
            wb.set_table_style(TableStyle(name="Mine", elements=[element], **nones))
            return wb.get_table_style("Mine")

        self.assert_same_as_omitted(store)

    def test_workbook_protection_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = (
                dict(lock_structure=None, lock_revision=None, workbook_spin_count=None, revisions_spin_count=None)
                if explicit_none
                else {}
            )
            wb.set_workbook_protection(WorkbookProtectionInput(lock_windows=True, **nones))
            return wb.get_workbook_protection()

        self.assert_same_as_omitted(store)

    def test_defined_name_hidden(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(hidden=None) if explicit_none else {}
            wb.set_defined_name(DefinedNameInput(name="Rate", formula="1", **nones))
            return wb.get_defined_name("Rate")

        self.assert_same_as_omitted(store)

    def test_cell_style_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = (
                dict(style_xf_index=None, outline_level=None, hidden=None, custom_builtin=None) if explicit_none else {}
            )
            wb.set_cell_style(CellStyle(name="Mine", **nones))
            return wb.get_cell_style("Mine")

        self.assert_same_as_omitted(store)

    def test_table_flags(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            ws.set_values("A1", [["Item", "Qty"], ["Apple", 3]])
            nones: Any = dict(styled=None, header_row=None, totals_row=None) if explicit_none else {}
            table = ws.add_table(TableInput(range="A1:B2", name="Sales", **nones))
            return table.get_properties(), table.get_style_options()

        self.assert_same_as_omitted(store)

    def test_cf_rule_priority_stop_and_icon_reverse(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            rule: Any = dict(priority=None, stop_if_true=None) if explicit_none else {}
            icons: Any = dict(reverse=None) if explicit_none else {}
            ws.add_cf_rule(
                CfCellIsRuleInput(
                    ranges="A1:A3", operator=ComparisonOperator.GREATER_THAN, formula1="1", id=COMMENT, **rule
                )
            )
            thresholds = [CfValueObject(CfValueObjectType.PERCENT, value) for value in ("33", "67")]
            icon_set = CfIconSetInput(IconSetName.THREE_ARROWS, thresholds, **icons)
            ws.add_cf_rule(CfIconSetRuleInput(ranges="B1:B3", icon_set=icon_set, id=PERSON, **rule))
            return ws.list_cf_rules()

        self.assert_same_as_omitted(store)

    def test_sparkline_group_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            names = (
                "type markers high low first last negative display_x_axis display_hidden right_to_left "
                "min_axis_type max_axis_type date_axis line_width_pt empty_cells_as"
            ).split()
            nones: Any = dict.fromkeys(names) if explicit_none else {}
            ws = wb.sheet(0)
            ws.add_sparkline_group(SparklineGroupInput(sparklines=[SparklineInput("A1:D1", "F1")], **nones))
            return [dataclasses.replace(group, id="") for group in ws.list_sparkline_groups()]

        self.assert_same_as_omitted(store)

    def test_chart_grouping_and_direction(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            ws = wb.sheet(0)
            ws.set_values("A1", [["", "a"], ["x", 1], ["y", 2]])
            nones: Any = dict(grouping=None, direction=None) if explicit_none else {}
            chart = ws.add_chart(ChartInput(type=ChartPlotType.LINE, range="A1:B3", **nones))
            added = chart.get_properties()
            source: Any = dict(direction=None) if explicit_none else {}
            chart.set_source(ChartSourceInput(range="A1:B3", **source))
            return added, chart.get_properties()

        self.assert_same_as_omitted(store)

    def test_pivot_data_field_and_filter(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            _, pivot = _build(wb)
            field: Any = dict(aggregation=None, show_as=None) if explicit_none else {}
            pivot.set_data_field(0, PivotDataFieldInput(field_index="Amount", **field))
            pivot.add_data_field(PivotDataFieldInput(field_index="Amount", name="Again", **field))
            nones: Any = dict(data_field_index=None) if explicit_none else {}
            pivot.add_filter(
                PivotFilterInput(field_index="Region", kind=PivotFilterKind.VALUE_GREATER_THAN, value=20.0, **nones)
            )
            return pivot.list_data_fields(), pivot.list_filters()

        self.assert_same_as_omitted(store)

    def test_pivot_date_group_calendar_and_interval(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            cache = wb.add_pivot_cache()
            cache.add_field("When")
            record = cache.add_record()
            cache.set_record_value(record, 0, datetime.date(2024, 1, 5))
            ws = wb.sheet(0)
            pivot = ws.pivot(ws.add_pivot(PivotInput(name="P", cache_id=cache.cache_id, anchor=CellAddress(0, 4))))
            pivot.set_field_axis("When", PivotAxis.ROW)
            nones: Any = dict(calendar=None, interval_days=None) if explicit_none else {}
            pivot.set_field_date_group(0, PivotDateGroupInput(periods=PivotDatePeriod.MONTHS, **nones))
            return pivot.get_field_date_group(0)

        self.assert_same_as_omitted(store)

    def test_auto_filter_fields_and_nested_records(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            column: Any = {}
            group: Any = {}
            condition: Any = {}
            sort: Any = {}
            if explicit_none:
                column = dict.fromkeys(
                    (
                        "hidden_button show_button kind filter_blank values date_groups custom_and conditions "
                        "top percent top_value dynamic_type cell_color icon_set"
                    ).split()
                )
                group = dict.fromkeys("month day hour minute second grouping".split())
                condition = dict.fromkeys("descending sort_by icon_set".split())
                sort = dict.fromkeys("column_sort case_sensitive sort_method".split())
            rect = CellRect(0, 0, 3, 1)
            values = dict(column, kind=FilterKind.VALUES, date_groups=[AutoFilterDateGroup(year=2024, **group)])
            ws = wb.sheet(0)
            ws.set_auto_filter(
                AutoFilter(
                    range=rect,
                    columns=[AutoFilterColumn(column_offset=0, **column), AutoFilterColumn(column_offset=1, **values)],
                    sort=AutoFilterSortState(
                        range=rect,
                        conditions=[AutoFilterSortCondition(range=CellRect(0, 0, 3, 0), **condition)],
                        **sort,
                    ),
                )
            )
            return ws.get_auto_filter()

        self.assert_same_as_omitted(store)

    def test_auto_filter_lists(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(columns=None) if explicit_none else {}
            sort: Any = dict(conditions=None) if explicit_none else {}
            rect = CellRect(0, 0, 3, 0)
            ws = wb.sheet(0)
            ws.set_auto_filter(AutoFilterInput(range=rect, sort=AutoFilterSortState(range=rect, **sort), **nones))
            return ws.get_auto_filter()

        self.assert_same_as_omitted(store)

    def test_host_function_fields(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(repeating_count=None, mode=None) if explicit_none else {}
            param: Any = dict(kind=None) if explicit_none else {}
            empty: Any = dict(params=None) if explicit_none else {}
            one = HostFunctionInput(name="ONE", params=[HostParamInput("x", **param)], **nones)
            wb.add_host_function(one, lambda _call: 0)
            wb.add_host_function(HostFunctionInput(name="TWO", **empty), lambda _call: 0)
            return wb.get_host_function("ONE"), wb.get_host_function("TWO")

        self.assert_same_as_omitted(store)

    def test_color_components(self) -> None:
        def store(wb: Workbook, explicit_none: bool) -> Any:
            nones: Any = dict(argb=None, theme=None, tint=None, indexed=None) if explicit_none else {}
            color = Color(ColorKind.THEME, **nones)
            return wb.ooxml.get_fill(wb.ooxml.add_fill(Fill(pattern=FillPattern.SOLID, foreground=color)))

        self.assert_same_as_omitted(store)


if __name__ == "__main__":
    unittest.main()
