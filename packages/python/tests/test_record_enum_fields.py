"""A record read from the engine carries each enum field as its ``IntEnum`` member, as the field's annotation says.

The static sweep finds every record construction that hands an enum field a raw dictionary read (``d["x"]``) when
the record's ``__post_init__`` does not wrap that field through ``_enum`` itself. A ``**`` splat is not followed;
the reads below pin the records that are built that way.
"""

from __future__ import annotations

import ast
import enum
import unittest
from pathlib import Path

from formulon import (
    AutoFilter,
    AutoFilterColumn,
    AutoFilterDateGroup,
    AutoFilterSortCondition,
    AutoFilterSortState,
    CellRect,
    DataValidationInput,
    DateTimeGrouping,
    FilterKind,
    SortMethod,
    SparklineAxisType,
    SparklineGroupInput,
    SparklineInput,
    SparklineType,
    ValidationErrorStyle,
    Workbook,
)

_PKG = Path(__file__).resolve().parent.parent / "formulon"


def _enum_classes(trees: dict) -> set:
    return {
        node.name
        for tree in trees.values()
        for node in tree.body
        if isinstance(node, ast.ClassDef) and any(ast.unparse(base) in ("IntEnum", "IntFlag") for base in node.bases)
    }


def _names_an_enum(annotation: ast.AST, enums: set) -> bool:
    for node in ast.walk(annotation):
        if isinstance(node, ast.Name) and node.id in enums:
            return True
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            words = node.value.replace("[", " ").replace("]", " ").replace(",", " ").split()
            if enums.intersection(words):
                return True
    return False


def _unwrapped_enum_fields(trees: dict) -> dict:
    """Record name -> its enum-annotated fields that ``__post_init__`` does not wrap."""
    enums = _enum_classes(trees)
    records = {}
    for tree in trees.values():
        for node in tree.body:
            if not isinstance(node, ast.ClassDef):
                continue
            if not any("dataclass" in ast.unparse(d) for d in node.decorator_list):
                continue
            annotated = [s for s in node.body if isinstance(s, ast.AnnAssign) and isinstance(s.target, ast.Name)]
            fields = [s.target.id for s in annotated if _names_an_enum(s.annotation, enums)]
            post = next((s for s in node.body if isinstance(s, ast.FunctionDef) and s.name == "__post_init__"), None)
            wrapped = (
                {c.value for c in ast.walk(post) if isinstance(c, ast.Constant) and isinstance(c.value, str)}
                if post is not None
                else set()
            )
            records[node.name] = set(fields) - wrapped
    return records


def _is_raw_read(value: ast.AST) -> bool:
    if isinstance(value, ast.IfExp):
        return _is_raw_read(value.body) or _is_raw_read(value.orelse)
    return isinstance(value, ast.Subscript)


def raw_enum_field_reads(package: Path) -> list:
    """``file:line Record.field`` for each enum field a construction fills from a raw read."""
    trees = {p.name: ast.parse(p.read_text(encoding="utf-8")) for p in sorted(package.glob("*.py"))}
    records = _unwrapped_enum_fields(trees)
    found = []
    for name, tree in trees.items():
        for node in ast.walk(tree):
            if not (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and records.get(node.func.id)):
                continue
            for kw in node.keywords:
                if kw.arg in records[node.func.id] and _is_raw_read(kw.value):
                    found.append(f"{name}:{node.lineno} {node.func.id}.{kw.arg}")
    return found


class RecordEnumFieldTests(unittest.TestCase):
    def assert_members(self, record, *names: str) -> None:
        for name in names:
            self.assertIsInstance(getattr(record, name), enum.Enum, f"{type(record).__name__}.{name}")

    def test_no_enum_field_is_filled_from_a_raw_read(self) -> None:
        self.assertEqual(raw_enum_field_reads(_PKG), [])

    def test_auto_filter_reads_carry_members(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.set_text(0, 0, "n")
            for i in range(5):
                ws.set_number(1 + i, 0, float(i + 1))
            ws.set_auto_filter(
                AutoFilter(
                    range=CellRect(0, 0, 5, 0),
                    columns=[
                        AutoFilterColumn(
                            column_offset=0,
                            kind=FilterKind.VALUES,
                            values=["1"],
                            date_groups=[AutoFilterDateGroup(year=2024, month=5, grouping=DateTimeGrouping.MONTH)],
                        )
                    ],
                    sort=AutoFilterSortState(
                        range=CellRect(1, 0, 5, 0),
                        sort_method=SortMethod.STROKE,
                        conditions=[AutoFilterSortCondition(range=CellRect(1, 0, 5, 0))],
                    ),
                )
            )
            got = ws.get_auto_filter()
            assert got is not None and got.sort is not None
            column = got.columns[0]
            self.assert_members(column, "kind", "dynamic_type", "icon_set")
            self.assert_members(column.date_groups[0], "grouping")
            self.assert_members(got.sort, "sort_method")
            self.assert_members(got.sort.conditions[0], "sort_by", "icon_set")
            self.assertIs(got.sort.sort_method, SortMethod.STROKE)

    def test_sparkline_group_reads_carry_members(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_sparkline_group(
                SparklineGroupInput(
                    type=SparklineType.COLUMN,
                    min_axis_type=SparklineAxisType.CUSTOM,
                    manual_min=-1.5,
                    sparklines=[SparklineInput("Sheet1!A9:D9", "G9")],
                )
            )
            group = ws.list_sparkline_groups()[0]
            self.assert_members(group, "type", "min_axis_type", "max_axis_type", "empty_cells_as")
            self.assertIs(group.type, SparklineType.COLUMN)

    def test_validation_reads_carry_members(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb.sheet(0)
            ws.add_validation(
                DataValidationInput(
                    type=3, ranges=[CellRect(0, 3, 9, 3)], formula1='"Yes,No"', error_style=ValidationErrorStyle.WARNING
                )
            )
            rule = ws.list_validations()[0]
            self.assert_members(rule, "type", "operator", "error_style")
            self.assertIs(rule.error_style, ValidationErrorStyle.WARNING)


if __name__ == "__main__":
    unittest.main()
