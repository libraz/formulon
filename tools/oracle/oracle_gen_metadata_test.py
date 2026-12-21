#!/usr/bin/env python3
"""Focused regression tests for variant divergence metadata injection."""

from __future__ import annotations

import functools
import json
import tempfile
import unittest
from pathlib import Path

from tools.oracle import case_schema, oracle_gen

REPO_ROOT = Path(__file__).resolve().parents[2]
VARIANT_DIVERGENCE = REPO_ROOT / "tests/oracle/targets/win-365-ja_JP/divergence.yaml"


@functools.cache
def _source_suites() -> tuple[tuple[Path, case_schema.Suite], ...]:
    """The formula case suites, parsed once: every test reads them and none changes them."""
    return tuple(case_schema.discover_suites(REPO_ROOT / "tests/oracle/cases"))


SUITE_SKIP_REGISTRY = """\
entries:
  - suite: filterxml
    cause: excel-no-value
    applies_to: all
    reason: "Suite-selected skip fixture."
    prefer: formulon
    first_noted: 2026-01-01
    last_verified_excel_version: "16.113"
    mode: skip-oracle
"""


class OracleGeneratorMetadataTest(unittest.TestCase):
    def setUp(self) -> None:
        source_suites = _source_suites()
        self.suites = oracle_gen._apply_divergence_metadata(
            source_suites,
            oracle_gen._load_divergence_metadata(VARIANT_DIVERGENCE, "win-365-ja_JP"),
        )
        self.by_name = {suite.name: suite for _, suite in self.suites}

    def test_suite_compare_modes_cover_every_case(self) -> None:
        for name in ("financial", "financial_accrual"):
            self.assertTrue(self.by_name[name].cases)
            self.assertTrue(all(case.compare_mode == "numeric_text" for case in self.by_name[name].cases))
        self.assertTrue(self.by_name["complex"].cases)
        self.assertTrue(all(case.compare_mode == "complex_text" for case in self.by_name["complex"].cases))

    def test_specific_overrides_are_limited_to_documented_cases(self) -> None:
        probes = {case.id: case for case in self.by_name["ironcalc_drift_probes"].cases}
        expected = {
            "tan_neg_three_pi_over_two",
            "tan_neg_pi_over_two",
            "tan_pi_over_two",
            "tan_three_pi_over_two",
            "misc_cot_pi_minus_eps",
            "misc_csc_pi_minus_eps",
            "misc_sec_halfpi_minus_eps",
            "misc_sec_halfpi_plus_eps",
        }
        loosened = {
            case_id
            for case_id, case in probes.items()
            if case.tolerance is not None and (case.tolerance.abs, case.tolerance.rel) != (0, 0)
        }
        self.assertEqual(loosened, expected)
        self.assertTrue(all(probes[case_id].tolerance.rel == 0.001 for case_id in expected))

    def test_variant_goldens_match_generated_metadata(self) -> None:
        for name in ("financial", "financial_accrual", "complex", "datevalue_timevalue", "ironcalc_drift_probes"):
            expected = {
                case.id: {
                    "tolerance": case.tolerance.to_dict() if case.tolerance is not None else None,
                    "compare_mode": case.compare_mode,
                }
                for case in self.by_name[name].cases
            }
            golden_path = REPO_ROOT / "tests/oracle/targets/win-365-ja_JP/golden" / f"{name}.golden.json"
            golden = json.loads(golden_path.read_text(encoding="utf-8"))
            actual = {
                case["id"]: {
                    "tolerance": case.get("tolerance"),
                    "compare_mode": case.get("compare_mode"),
                }
                for case in golden["cases"]
            }
            # Cases added after the Windows capture are absent from it until the next one.
            self.assertEqual(actual, {k: v for k, v in expected.items() if k in actual}, name)

    def test_primary_suite_skip_expands_to_every_case(self) -> None:
        source_suites = _source_suites()
        with tempfile.TemporaryDirectory() as tmp:
            registry = Path(tmp) / "divergence.yaml"
            registry.write_text(SUITE_SKIP_REGISTRY, encoding="utf-8")
            skips = oracle_gen._load_divergence_skips(registry, "mac-365-ja_JP", suites=source_suites)
        filterxml = next(suite for _, suite in source_suites if suite.name == "filterxml")
        self.assertTrue(filterxml.cases)
        self.assertTrue(all(case.id in skips for case in filterxml.cases))

    def test_formula_case_merges_round_trip_to_golden(self) -> None:
        suite = self.by_name["spill_collision"]
        source_case = next(case for case in suite.cases if case.id == "spill_blocked_by_merged_anchor")
        self.assertEqual(source_case.merges, ["Z1:AA1"])

        golden = json.loads(
            (REPO_ROOT / "tests/oracle/targets/mac-365-ja_JP/golden/spill_collision.golden.json").read_text(
                encoding="utf-8"
            )
        )
        generated = next(record for record in golden["cases"] if record["id"] == source_case.id)
        self.assertEqual(generated.get("merges"), source_case.merges)


class FormulaCellSchemaTest(unittest.TestCase):
    """`formula_cell` validation and its path into the driver / golden."""

    def _load(self, body: str) -> case_schema.Suite:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "placement.yaml"
            path.write_text(body, encoding="utf-8")
            return case_schema.load_suite(path)

    def _suite_yaml(self, formula_cell: str) -> str:
        return f'suite: placement\ncases:\n  - id: c\n    formula: "=A:A"\n    formula_cell: {formula_cell}\n'

    def test_accepted_addresses_are_upper_cased(self) -> None:
        for raw, expected in (("aa5", "AA5"), ("Z1", "Z1"), ("XFD1048576", "XFD1048576")):
            with self.subTest(raw=raw):
                suite = self._load(self._suite_yaml(raw))
                self.assertEqual(suite.cases[0].formula_cell, expected)

    def test_rejected_addresses_name_the_case(self) -> None:
        for raw in ("'$Z$1'", "'Sheet2!Z1'", "'Z1:AA5'", "'Z'", "'1'", "XFE1", "Z1048577", '""'):
            with self.subTest(raw=raw), self.assertRaisesRegex(ValueError, "case 'c'"):
                self._load(self._suite_yaml(raw))

    def test_default_placement_is_absent_from_case_input_and_golden(self) -> None:
        case = case_schema.Case(id="c", formula="=1")
        self.assertNotIn("formula_cell", oracle_gen._case_input(case))

    def test_declared_placement_reaches_the_driver_input(self) -> None:
        case = case_schema.Case(id="c", formula="=A:A", formula_cell="AA5")
        self.assertEqual(oracle_gen._case_input(case)["formula_cell"], "AA5")

    def test_placement_round_trips_to_the_golden(self) -> None:
        suite = next(suite for _, suite in _source_suites() if suite.name == "whole_axis_spill")
        declared = {case.id: case.formula_cell for case in suite.cases}
        self.assertTrue(declared)
        self.assertTrue(all(cell for cell in declared.values()))

        golden = json.loads(
            (REPO_ROOT / "tests/oracle/targets/mac-365-ja_JP/golden/whole_axis_spill.golden.json").read_text(
                encoding="utf-8"
            )
        )
        self.assertEqual({record["id"]: record.get("formula_cell") for record in golden["cases"]}, declared)

    def test_shape_capture_requires_samples_and_rejects_stray_ones(self) -> None:
        with self.assertRaisesRegex(ValueError, "requires a non-empty samples list"):
            self._load('suite: p\ncases:\n  - id: c\n    formula: "=A:A"\n    capture: shape\n')
        with self.assertRaisesRegex(ValueError, "samples requires capture: shape"):
            self._load('suite: p\ncases:\n  - id: c\n    formula: "=A:A"\n    samples: [Z1]\n')
        with self.assertRaisesRegex(ValueError, "unknown capture mode"):
            self._load('suite: p\ncases:\n  - id: c\n    formula: "=A:A"\n    capture: everything\n')
        with self.assertRaisesRegex(ValueError, "duplicate sample address"):
            self._load('suite: p\ncases:\n  - id: c\n    formula: "=A:A"\n    capture: shape\n    samples: [Z1, z1]\n')
        with self.assertRaisesRegex(ValueError, "at most"):
            addresses = ", ".join(f"Z{index + 1}" for index in range(case_schema.MAX_SHAPE_SAMPLES + 1))
            self._load(
                f'suite: p\ncases:\n  - id: c\n    formula: "=A:A"\n    capture: shape\n    samples: [{addresses}]\n'
            )

    def test_shape_capture_reaches_the_driver_input(self) -> None:
        suite = self._load(
            'suite: p\ncases:\n  - id: c\n    formula: "=A:A"\n    capture: shape\n    samples: [z1, aa5]\n'
        )
        case = suite.cases[0]
        self.assertEqual((case.capture, case.samples), ("shape", ["Z1", "AA5"]))
        driver_input = oracle_gen._case_input(case)
        self.assertEqual(driver_input["capture"], "shape")
        self.assertEqual(driver_input["samples"], ["Z1", "AA5"])

    def test_shape_captured_goldens_carry_shape_and_samples(self) -> None:
        golden = json.loads(
            (REPO_ROOT / "tests/oracle/targets/mac-365-ja_JP/golden/whole_axis_spill.golden.json").read_text(
                encoding="utf-8"
            )
        )
        shaped = [record for record in golden["cases"] if record.get("capture") == "shape"]
        self.assertTrue(shaped)
        for record in shaped:
            expect = record.get("expect")
            self.assertIsNotNone(expect, record["id"])
            self.assertEqual(expect["kind"], "array_shape", record["id"])
            self.assertEqual(len(expect["shape"]), 2, record["id"])
            self.assertTrue(expect["samples"], record["id"])

    def test_suites_without_a_placement_keep_the_field_out_of_the_golden(self) -> None:
        golden = json.loads(
            (REPO_ROOT / "tests/oracle/targets/mac-365-ja_JP/golden/implicit_intersection.golden.json").read_text(
                encoding="utf-8"
            )
        )
        self.assertTrue(all("formula_cell" not in record for record in golden["cases"]))


SUITE_TOLERANCE_REGISTRY = """\
entries:
  - suite: probe_suite
    applies_to: [win-365-ja_JP]
    tolerance: suite
    reason: "Suite tolerance on Windows."
    prefer: formulon
    first_noted: 2026-01-01
    last_verified_excel_version: "16.0"
"""


class DefinedNamesSchemaTest(unittest.TestCase):
    """`names` validation and its path into the driver input, golden and workbook choice."""

    def _load(self, names: str) -> case_schema.Suite:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "names.yaml"
            path.write_text(
                f'suite: n\ncases:\n  - id: c\n    formula: "=SUM(u)"\n    names: {names}\n', encoding="utf-8"
            )
            return case_schema.load_suite(path)

    def test_names_reach_driver_input_and_golden_record(self) -> None:
        suite = self._load("{u: '=Sheet1!$A$1,Sheet1!$B$1'}")
        case = suite.cases[0]
        self.assertEqual(case.names, {"u": "=Sheet1!$A$1,Sheet1!$B$1"})
        self.assertEqual(oracle_gen._case_input(case)["names"], case.names)
        self.assertEqual(oracle_gen._case_record(case)["names"], case.names)
        self.assertNotIn("names", oracle_gen._case_input(case_schema.Case(id="d", formula="=1")))

    def test_rejected_names_name_the_case(self) -> None:
        for raw in ("[u]", "{u: 'Sheet1!$A$1'}", "{u: 1}", "{'': '=A1'}"):
            with self.subTest(raw=raw), self.assertRaisesRegex(ValueError, "case 'c'"):
                self._load(raw)

    def test_a_case_with_names_runs_in_its_own_workbook(self) -> None:
        from tools.oracle.drivers import case_sheet

        self.assertTrue(case_sheet.needs_own_workbook({"names": {"u": "=Sheet1!$A$1"}}))
        self.assertTrue(case_sheet.needs_own_workbook({"setup": {"Sheet2!A1": {}}}))
        self.assertFalse(case_sheet.needs_own_workbook({"setup": {"A1": {}}}))


def _probe_suite() -> case_schema.Suite:
    return case_schema.Suite(
        name="probe_suite",
        description="",
        locale="ja-JP",
        tolerance=case_schema.Tolerance(abs=1e-9, rel=1e-6),
        options={},
        cases=[
            case_schema.Case(id="exact", formula="=1", tolerance=case_schema.Tolerance()),
            case_schema.Case(id="display", formula="=2", tolerance=case_schema.Tolerance(abs=1e-4)),
            case_schema.Case(id="plain", formula="=3"),
        ],
    )


class SuiteToleranceOverlayTest(unittest.TestCase):
    def _overlaid(self, target: str) -> dict:
        with tempfile.TemporaryDirectory() as tmp:
            registry = Path(tmp) / "divergence.yaml"
            registry.write_text(SUITE_TOLERANCE_REGISTRY, encoding="utf-8")
            metadata = oracle_gen._load_divergence_metadata(registry, target)
        ((_, suite),) = oracle_gen._apply_divergence_metadata([(Path("probe.yaml"), _probe_suite())], metadata)
        return {case.id: case.tolerance for case in suite.cases}

    def test_suite_tolerance_widens_each_case_on_its_target_only(self) -> None:
        win = self._overlaid("win-365-ja_JP")
        self.assertIsNone(win["exact"])
        self.assertEqual(win["display"], case_schema.Tolerance(abs=1e-4, rel=1e-6))
        self.assertIsNone(win["plain"])
        mac = self._overlaid("mac-365-ja_JP")
        self.assertEqual(mac["exact"], case_schema.Tolerance())
        self.assertEqual(mac["display"], case_schema.Tolerance(abs=1e-4))

    def test_mac_targets_keep_exact_cases_exact(self) -> None:
        source_suites = _source_suites()
        mac = oracle_gen._apply_divergence_metadata(
            source_suites, oracle_gen._load_divergence_metadata(REPO_ROOT / "tests/divergence.yaml", "mac-365-ja_JP")
        )
        by_name = {suite.name: suite for _, suite in mac}
        for name in ("complex", "financial", "financial_accrual"):
            exact = [case for case in by_name[name].cases if case.tolerance == case_schema.Tolerance()]
            self.assertTrue(exact, name)

    def test_metadata_refresh_keeps_expectations_and_skips(self) -> None:
        suite = _probe_suite()
        golden = {
            "suite": "probe_suite",
            "environment": {"excel_version": "16.0"},
            "tolerance": {"abs": 1e-9, "rel": 1e-6},
            "cases": [
                {"id": "exact", "formula": "=1", "expect": {"kind": "number", "value": 1.0}},
                {
                    "id": "display",
                    "formula": "=2",
                    "expect": {"kind": "number", "value": 2.0},
                    "tolerance": {"abs": 9.0, "rel": 9.0},
                    "compare_mode": "numeric_text",
                },
                {"id": "plain", "formula": "=3", "skipped": "reason", "tolerance": {"abs": 0.0, "rel": 0.0}},
            ],
        }
        refreshed = oracle_gen._refresh_golden_metadata(golden, suite)
        cases = {case["id"]: case for case in refreshed["cases"]}
        self.assertEqual(cases["exact"]["tolerance"], {"abs": 0.0, "rel": 0.0})
        self.assertEqual(cases["display"]["tolerance"], {"abs": 1e-4, "rel": 0.0})
        self.assertNotIn("compare_mode", cases["display"])
        self.assertNotIn("tolerance", cases["plain"])
        self.assertEqual(cases["display"]["expect"], {"kind": "number", "value": 2.0})
        self.assertEqual(refreshed["environment"], golden["environment"])

    def test_recalc_option_stamps_the_environment_only_when_set(self) -> None:
        from tools.oracle.drivers.base import EnvironmentInfo

        env = EnvironmentInfo(excel_version="16.0", excel_locale="ja-JP", date1904=False, iterative=False)
        plain = oracle_gen._env_to_json(env, "T")
        self.assertNotIn("recalc", plain)
        stamped = oracle_gen._env_to_json(env, "T", recalc=True)
        self.assertEqual(
            list(stamped), ["excel_version", "excel_locale", "date1904", "iterative", "recalc", "generated_at"]
        )
        self.assertIs(stamped["recalc"], True)
        self.assertEqual(oracle_gen._with_recalc_stamp(plain, True), stamped)
        self.assertEqual(oracle_gen._with_recalc_stamp(stamped, False), plain)

    def test_metadata_refresh_follows_the_recalc_option(self) -> None:
        suite = _probe_suite()
        golden = {
            "suite": "probe_suite",
            "environment": {"excel_version": "16.0", "iterative": False, "generated_at": "T"},
            "tolerance": {"abs": 0.0, "rel": 0.0},
            "cases": [],
        }
        suite.options["recalc"] = True
        stamped = oracle_gen._refresh_golden_metadata(golden, suite)
        self.assertEqual(
            stamped["environment"], {"excel_version": "16.0", "iterative": False, "recalc": True, "generated_at": "T"}
        )
        suite.options["recalc"] = False
        self.assertEqual(oracle_gen._refresh_golden_metadata(stamped, suite)["environment"], golden["environment"])


if __name__ == "__main__":
    unittest.main()
