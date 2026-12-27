#!/usr/bin/env python3
"""Fixture tests for the required-fields check.

Run from the repo root: `python3 -m tools.dev.binding_drift.required_fields_test`.
"""

from __future__ import annotations

import importlib.util
import json
import re
import unittest
from pathlib import Path
from typing import List, NamedTuple

from tools.dev.binding_drift import required_fields as rf
from tools.dev.binding_drift.api_conventions import Ledger

DTS = """
export interface PointInput {
  x: number;
  y?: number;
  label: string | null;
}
export interface Point {
  readonly x: number;
}
export interface BoxInput {
  corner: PointInput;
  extra?: readonly PointInput[];
}
"""

LEDGER = Ledger(
    {
        "entries": {
            "record.point_input": {"kind": "record", "role": "input", "js": "PointInput", "py": "PointInput"},
            "record.point": {"kind": "record", "role": "result", "js": "Point", "py": "Point"},
            "record.box_input": {"kind": "record", "role": "input", "js": "BoxInput", "py": "BoxInput"},
        }
    }
)


class F(NamedTuple):
    """A C field as the header parser gives it."""

    name: str
    ctype: str
    base_type: str


def struct(*fields: str, arrays=()) -> rf._Struct:
    """`name:ctype` fields."""
    out = []
    for spec in fields:
        name, _, ctype = spec.partition(":")
        ctype = ctype or "int32_t"
        out.append(F(name, ctype, ctype.replace("const ", "").replace("*", "").strip()))
    return rf._Struct("fm_fixture_t", tuple(out), set(arrays))


def keys(**types: str):
    return {name: rf.Key(name, t, False, False, False) for name, t in types.items()}


def place(s: rf._Struct, field: str, k, sub=None):
    index = [f.name for f in s.fields].index(field)
    return rf.classify_c_field(s, index, k, sub or (lambda _k: {}))


class DtsKindsTest(unittest.TestCase):
    def test_required_optional_and_nullable_keys(self) -> None:
        dts = rf.Dts(DTS, LEDGER)
        found = {k.name: k.kind for k in dts.keys("PointInput").values()}
        self.assertEqual(found, {"x": "required", "y": "optional", "label": "required_nullable"})

    def test_refs_follow_arrays(self) -> None:
        dts = rf.Dts(DTS, LEDGER)
        self.assertEqual(dts.refs("readonly PointInput[]"), [rf.Ref("PointInput", True)])
        self.assertEqual(dts.refs("Patch<PointInput>"), [])

    def test_walk_reaches_nested_required_keys(self) -> None:
        dts = rf.Dts(DTS, LEDGER)
        paths = sorted(rf._path(s) for s, _c, k in rf._walk(dts, "BoxInput", (), (), ("BoxInput",)) if not k.optional)
        self.assertEqual(paths, ["corner", "corner.label", "corner.x", "extra[0].label", "extra[0].x"])

    def test_readonly_input_member_fails(self) -> None:
        text = DTS.replace("  x: number;\n  y?", "  readonly x: number;\n  y?")
        problems = rf.check_input_readonly(LEDGER, rf.Dts(text, LEDGER))
        self.assertEqual(problems, ["PointInput.x: an input interface member is not readonly"])
        self.assertEqual(rf.check_input_readonly(LEDGER, rf.Dts(DTS, LEDGER)), [])


class DerivationRulesTest(unittest.TestCase):
    def test_camel_case_and_c_words(self) -> None:
        s = struct("struct_size:uint32_t", "column_offset", "op", "dyn_max_val:double")
        k = keys(columnOffset="number", operator="ComparisonOperator", dynamicMaxValue="number")
        self.assertEqual(place(s, "struct_size", k), ("infra", ()))
        self.assertEqual(place(s, "column_offset", k), ("key", ("columnOffset",)))
        self.assertEqual(place(s, "op", k), ("key", ("operator",)))
        self.assertEqual(place(s, "dyn_max_val", k), ("key", ("dynamicMaxValue",)))

    def test_presence_count_and_length_mates(self) -> None:
        s = struct("has_size", "size", "items:const fm_item_t*", "item_count:uint32_t", "bytes:const uint8_t*", "len")
        k = keys(size="number", items="readonly ItemInput[]", bytes="BytesInput")
        self.assertEqual(place(s, "has_size", k), ("has", ()))
        self.assertEqual(place(s, "item_count", k), ("count", ()))
        self.assertEqual(place(s, "len", k), ("length", ()))

    def test_sub_record_behind_a_presence_flag(self) -> None:
        s = struct("has_sort", "sort_ref:fm_cell_rect_t", "case_sensitive")
        k = keys(sort="SortInput | null")
        inner = keys(range="CellRect | string", caseSensitive="boolean")
        self.assertEqual(
            place(s, "case_sensitive", k, lambda key: inner if key == "sort" else {}),
            ("sub-record", ("sort", "caseSensitive")),
        )

    def test_reference_text_and_arrays(self) -> None:
        s = struct(
            "source:const char*",
            "column_names:const char*const*",
            "column_count:uint32_t",
            "argb:uint32_t",
            arrays=("argb",),
        )
        k = keys(range="SheetRect | string", columns="readonly string[]")
        self.assertEqual(place(s, "source", k), ("reference", ("range",)))
        self.assertEqual(place(s, "column_names", k), ("array", ("columns",)))
        self.assertEqual(
            place(struct("argb:uint32_t", arrays=("argb",)), "argb", keys(colors="readonly ColorInput[]")),
            ("array", ("colors",)),
        )

    def test_flattened_prefix_descends_into_the_named_record(self) -> None:
        s = struct("gradient_stops:const fm_gradient_stop_t*", "gradient_stop_count:uint32_t")
        k = keys(gradient="GradientFillInput")
        inner = keys(stops="readonly GradientStopInput[]")
        self.assertEqual(
            place(s, "gradient_stops", k, lambda key: inner if key == "gradient" else {}),
            ("flattened", ("gradient", "stops")),
        )

    def test_flattened_rest_must_land_in_the_named_record(self) -> None:
        inner = keys(argb="number")
        sub = lambda key: inner if key == "fill" else {}  # noqa: E731
        k = keys(fill="ColorInput", start="number", today="DateInput")
        self.assertEqual(place(struct("fill_argb:uint32_t"), "fill_argb", k, sub), ("flattened", ("fill", "argb")))
        self.assertEqual(place(struct("fill_theme:int32_t"), "fill_theme", k, sub), (None, ()))
        self.assertEqual(place(struct("start_cp:uint32_t"), "start_cp", k, sub), ("encoded", ("start",)))
        dated = lambda key: keys(year="number") if key == "today" else {}  # noqa: E731
        self.assertEqual(place(struct("today_serial:double"), "today_serial", k, dated), ("date", ("today",)))
        self.assertEqual(place(struct("today_text:double"), "today_text", k, dated), (None, ()))

    def test_unplaced_field_is_unclassified(self) -> None:
        s = struct("token:uint64_t")
        self.assertEqual(place(s, "token", keys(name="string")), (None, ()))

    def test_binding_owned_state_has_no_key(self) -> None:
        s = struct(
            "callback:fm_host_function_cb",
            "user_data:void*",
            "free_user_data:fm_host_user_data_free_cb",
            "on_cancel:fm_host_cancel_cb",
        )
        k = keys(callback="HostCallback", onCancel="HostCancel")
        self.assertEqual(place(s, "user_data", k), ("binding-owned", ()))
        self.assertEqual(place(s, "free_user_data", k), ("binding-owned", ()))
        self.assertEqual(place(s, "callback", k), ("key", ("callback",)))
        self.assertEqual(place(s, "on_cancel", k), ("key", ("onCancel",)))
        self.assertEqual(place(s, "on_cancel", keys(name="string")), (None, ()))

    def test_binding_owned_fields_are_listed(self) -> None:
        note = rf.binding_owned_note(["fm_x_t.user_data", "fm_x_t.free_user_data"])
        self.assertEqual(note, "required-fields: binding-owned: fm_x_t.free_user_data, fm_x_t.user_data")
        self.assertIsNone(rf.binding_owned_note([]))

    def test_field_row_places_a_c_only_field(self) -> None:
        s = struct("user_data:void*")
        index = 0
        rows = {"user_data": {"c": "user_data", "surfaces": ["c"]}}
        self.assertEqual(rf.classify_c_field(s, index, keys(name="string"), lambda _k: {}, rows=rows), ("c-only", ()))

    def test_a_patch_record_parameter_is_listed_apart(self) -> None:
        header = """
typedef struct { int32_t x; } fm_box_t;
typedef struct { int32_t x; } fm_box_patch_t;
FM_API fm_status_t fm_whole(const fm_box_t* box);
FM_API fm_status_t fm_patched(const fm_box_patch_t* patch);
FM_API fm_status_t fm_both(const fm_box_t* box, const fm_box_patch_t* patch);
"""
        self.assertEqual(rf.c_records(header)[1], {"fm_whole": ("fm_box_t",), "fm_both": ("fm_box_t",)})
        self.assertEqual(rf.c_patch_takers(header), {"fm_patched"})


PYTHON = """
from dataclasses import dataclass, field
from typing import Optional


@dataclass(frozen=True)
class PointInput:
    x: int
    label: Optional[str]
    y: int = 0


@dataclass(frozen=True)
class Loose:
    x: int = 0
    label: Optional[str] = None
    y: int = 0


def _require_record(value, cls, path):
    return value


def _guard(value):
    return _require_record(value, PointInput, "p")


class Sheet:
    def add(self, p):
        return self._take(p)

    def _take(self, p):
        return _guard(p)

    def put(self, p):
        return p

    def lookalike(self, p):
        return self.helper._guard(p)
"""

ALIASED = """
from . import _c


class Book:
    def add(self, p):
        return _c._require_record(p, object, "p")

    def other(self, p):
        return elsewhere._require_record(p)
"""


KINDED_DTS = """
export interface RedInput {
  type: typeof Shade.Red;
  depth: number;
}
export interface BlueInput {
  type: typeof Shade.Blue;
}
export interface TagInput {
  kind: 'tag';
}
"""

KINDED_PYTHON = """
from dataclasses import dataclass, field
from typing import ClassVar


@dataclass(frozen=True)
class RedInput:
    depth: int
    type: Shade = field(default=Shade.RED, init=False)


@dataclass(frozen=True)
class WrongRed:
    depth: int
    type: ClassVar[Shade] = Shade.BLUE


@dataclass(frozen=True)
class BlueInput:
    type: ClassVar[Shade] = Shade.BLUE


@dataclass(frozen=True)
class TagInput:
    kind = 'tag'


@dataclass(frozen=True)
class WrongTag:
    kind = 'tog'
"""


class AgreementTest(unittest.TestCase):
    def test_python_defaults_follow_the_dts(self) -> None:
        dts = rf.Dts(DTS, LEDGER)
        python = rf.Python({"m.py": PYTHON})
        self.assertEqual(rf.check_agreement(LEDGER, dts, "", python, {("PointInput", "PointInput"): "A.b"}), [])
        problems = rf.check_agreement(LEDGER, dts, "", python, {("PointInput", "Loose"): "A.b"})
        self.assertEqual(len(problems), 2, problems)
        self.assertIn("PointInput.x / Loose.x (A.b): required in the d.ts, a default in Python", problems[0])
        self.assertIn("`T | null` in the d.ts needs `Optional[T]` with no default", problems[1])

    def test_a_fixed_discriminant_agrees_with_its_literal(self) -> None:
        dts = rf.Dts(KINDED_DTS, LEDGER)
        python = rf.Python({"m.py": KINDED_PYTHON})
        pairs = {("RedInput", "RedInput"): "A.b", ("BlueInput", "BlueInput"): "A.c", ("TagInput", "TagInput"): "A.d"}
        self.assertEqual(rf.check_agreement(LEDGER, dts, "", python, pairs), [])

    def test_a_fixed_discriminant_that_differs_fails(self) -> None:
        dts = rf.Dts(KINDED_DTS, LEDGER)
        python = rf.Python({"m.py": KINDED_PYTHON})
        problems = rf.check_agreement(LEDGER, dts, "", python, {("RedInput", "WrongRed"): "A.b"})
        self.assertEqual(len(problems), 1, problems)
        self.assertIn("Python fixes Shade.BLUE, JavaScript states typeof Shade.Red", problems[0])
        problems = rf.check_agreement(LEDGER, dts, "", python, {("TagInput", "WrongTag"): "A.d"})
        self.assertEqual(len(problems), 1, problems)
        self.assertIn("Python fixes 'tog', JavaScript states 'tag'", problems[0])

    def test_require_record_is_reached_through_self_calls(self) -> None:
        python = rf.Python({"m.py": PYTHON})
        self.assertTrue(python.reaches_require_record("Sheet.add"))
        self.assertFalse(python.reaches_require_record("Sheet.put"))

    def test_a_same_named_method_elsewhere_does_not_reach(self) -> None:
        python = rf.Python({"m.py": PYTHON})
        self.assertFalse(python.reaches_require_record("Sheet.lookalike"))

    def test_require_record_is_reached_through_a_package_module(self) -> None:
        python = rf.Python({"_c.py": PYTHON, "book.py": ALIASED})
        self.assertTrue(python.reaches_require_record("Book.add"))
        self.assertFalse(python.reaches_require_record("Book.other"))

    def test_python_record_from_an_annotation(self) -> None:
        dts = rf.Dts(DTS, LEDGER)
        python = rf.Python({"m.py": PYTHON})
        self.assertEqual(python.record("Optional[PointInput]", "PointInput", dts), "PointInput")
        self.assertIsNone(python.record("int", "PointInput", dts))


class ReaderCallsTest(unittest.TestCase):
    def test_names_the_enclosing_call(self) -> None:
        body = 'x = RequiredU32(spec, "size"); y = r.I32(spec, "kind"); z = obj["name"]; o.Set("size", 1);'

        def call(key: str, nth: int = 0) -> str:
            at = [m.start() for m in re.finditer(f'"{key}"', body)][nth]
            return rf._enclosing_call(body, at)[1]

        self.assertEqual([call("size"), call("size", 1)], ["RequiredU32", "Set"])
        self.assertEqual(call("kind"), "I32")
        self.assertEqual(call("name"), "[]")
        thrown = 'ThrowArgumentTypeError(env, "colors", "must be an array");'
        self.assertIn(rf._enclosing_call(thrown, thrown.index('"colors"'))[1], rf._WRITERS)
        label = 'if (!r.is_array(colors, "colors")) {}'
        self.assertIn(rf._enclosing_call(label, label.index('"colors"'))[1], rf._WRITERS)
        listed = 'js_set_cstr_fields(o, {{"personId", m.person_id}, {"mentionId", m.mention_id}});'
        self.assertEqual(rf._enclosing_call(listed, listed.index('"personId"'))[1], "js_set_cstr_fields")

    def test_a_refused_read(self) -> None:
        cases = [
            ('ReadRequiredCellRect(r, r.Get(in, "range"), "range", &out);', "native", True),
            ('const val v = r.value(o, "ranges", "p"); if (r.require_array(v, "p")) {}', "wasm", True),
            (
                'const val t = r.value(o, "target"); if (r.ok() && t.isUndefined()) { r.fail_required("t"); }',
                "wasm",
                True,
            ),
            (
                'const Napi::Value t = r.Get(in, "target"); if (r.ok() && t.IsUndefined()) { r.FailRequired("t"); }',
                "native",
                True,
            ),
            (
                'const Napi::Value b = r.Get(in, "bytes"); if (IsNullish(b)) { r.FailRequired("bytes"); }',
                "native",
                True,
            ),
            ('c.ref = js_pull_range(r.value(v, "range", "p"), &r, "p");', "wasm", True),
            (
                'const val b = r.value(o, "bytes", "p"); if (r.ok() && !js_value_present(b)) { r.fail_required("p"); }',
                "wasm",
                True,
            ),
            ('x.type = r.i32(v, "type", 0, "p");', "wasm", False),
            ('x.type = r.I32(v, "type", 0);', "native", False),
        ]
        for body, binding, refused in cases:
            key = re.search(r'"(\w+)"', body).group(1)
            with self.subTest(body=body):
                self.assertEqual(rf._refused_read(body, body.index(f'"{key}"'), binding), refused)


class CasesTest(unittest.TestCase):
    def case(self, py=None) -> rf.Case:
        return rf.Case(
            "A.b p.x", "op.b", "A.b", 0, ("x",), (((), "PointInput"),), "required", "A.b p.x is required", py
        )

    def test_stale_table_and_pending_rows(self) -> None:
        cases = [self.case()]
        text = rf.render_cases(cases)
        ceiling = rf.PENDING_CEILING
        try:
            rf.PENDING_CEILING = 1
            self.assertEqual(rf.check_cases(cases, [{"case": "A.b p.x", "binding": "wasm"}], text), [])
            problems: List[str] = rf.check_cases(
                cases, [{"case": "A.b p.y", "binding": "wasm"}, {"case": "A.b p.x", "binding": "py"}], "stale"
            )
        finally:
            rf.PENDING_CEILING = ceiling
        self.assertEqual(len(problems), 4, problems)
        self.assertIn("is stale", problems[0])
        self.assertIn("no case 'A.b p.y'", problems[1])
        self.assertIn("has no Python case", problems[2])
        self.assertIn("PENDING_CEILING", problems[3])

    def test_the_ceiling_does_not_rise(self) -> None:
        self.assertEqual(rf.check_ceiling(None), [])
        self.assertEqual(rf.check_ceiling(rf.PENDING_CEILING), [])
        self.assertEqual(rf.check_ceiling(rf.PENDING_CEILING + 1), [])
        problems = rf.check_ceiling(rf.PENDING_CEILING - 1)
        self.assertEqual(len(problems), 1, problems)
        self.assertIn("only goes down", problems[0])


def _load_generator():
    path = Path(__file__).resolve().parents[2] / "api" / "gen_required_field_cases.py"
    spec = importlib.util.spec_from_file_location("gen_required_field_cases", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class BaselinePathsTest(unittest.TestCase):
    """A call's `paths` section: its key, its keys, and the outcome its baseline states."""

    def setUp(self) -> None:
        self.gen = _load_generator()
        records = [{"at": [], "record": "BoxInput"}, {"at": ["corner"], "record": "PointInput"}]
        py = {"call": "A.b", "position": 0, "keys": ["corner", "x"], "records": records, "message": "m"}
        self.cases = [
            rf.Case(
                "A.b p.corner.x",
                "op.b",
                "A.b",
                0,
                ("corner", "x"),
                (((), "BoxInput"), (("corner",), "PointInput")),
                "required",
                "A.b p.corner.x is required",
                py,
            )
        ]
        self.base = {
            "records": {
                "BoxInput": {"js": {}, "py": {"$record": "BoxInput"}},
                "PointInput": {"js": {"x": 1}, "py": {"$record": "PointInput", "x": 1}},
            },
            "calls": {
                "A.b": {"target": "sheet", "args": [None], "py": {"target": "sheet", "call": "A.b", "args": [None]}}
            },
        }

    def problems(self, paths: object) -> List[str]:
        baselines = json.loads(json.dumps(self.base))
        baselines["calls"]["A.b"]["paths"] = paths
        return self.gen.check_baselines(self.cases, baselines)

    def test_the_key_is_the_innermost_record_path(self) -> None:
        self.assertEqual(self.gen.path_key(self.cases[0]), "corner")

    def test_a_well_formed_section_passes_and_is_counted(self) -> None:
        step = {"target": "sheet", "method": "m", "args": []}
        refused = {"type": "TypeError", "message": "no"}
        paths = {
            "corner": {
                "before": [step],
                "py": {"before": [step]},
                "records": {"BoxInput": {"js": {}, "py": {"$record": "BoxInput"}}},
                "outcome": {"js": refused, "py": refused},
            }
        }
        self.assertEqual(self.problems(paths), [])
        self.assertEqual(self.gen.refused_paths({"calls": {"A.b": {"paths": paths}}}), 1)
        self.assertEqual(self.gen.refused_paths(self.base), 0)

    def test_malformed_sections_are_named(self) -> None:
        step = {"target": "sheet", "method": "m", "args": []}
        for paths, fragment in (
            ({"": {"before": [step], "py": {"before": [step]}}}, "of no case"),
            ({"extra": {"before": [step], "py": {"before": [step]}}}, "of no case"),
            ({"corner": {"after": []}}, "is not a non-empty object"),
            ({"corner": {}}, "is not a non-empty object"),
            ({"corner": {"before": [step]}}, "JavaScript and Python only"),
            ({"corner": {"outcome": {"js": {"type": "TypeError", "message": "no"}}}}, "outcome is not {js, py}"),
            ({"corner": {"outcome": {"js": {"error": "E", "message": "no"}, "py": {}}}}, "is not {type, message}"),
            ({"corner": {"records": {"Other": {"js": {}}}}}, "no case of it uses"),
            ({"corner": {"records": {"PointInput": {"js": {}}}}}, "needs the Python baseline"),
        ):
            with self.subTest(paths=paths):
                problems = self.problems(paths)
                self.assertTrue(any(fragment in p for p in problems), problems)

    def test_a_path_baseline_may_name_another_python_class(self) -> None:
        other = json.loads(json.dumps(self.cases[0].py))
        other["records"][1]["record"] = "Point"
        self.cases.append(self.cases[0]._replace(id="A.b p.corner.x (Point)", py=other))
        self.assertTrue(any("is Python" in p for p in self.problems({})))
        own = {"js": {"x": 1}, "py": {"$record": "Point", "x": 1}}
        self.assertNotIn("is Python", " ".join(self.problems({"corner": {"records": {"PointInput": own}}})))


if __name__ == "__main__":
    unittest.main()
