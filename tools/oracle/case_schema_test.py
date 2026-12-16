#!/usr/bin/env python3
"""Setup values Excel would not store as written: exponent strings that load as text, subnormals."""

from __future__ import annotations

import sys
import tempfile
import textwrap
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import case_schema as schema  # noqa: E402


def _load(setup_yaml: str):
    body = textwrap.dedent(
        f"""\
        suite: probe
        description: x
        cases:
          - id: c
            setup: {setup_yaml}
            formula: "=A1"
        """
    )
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "probe.yaml"
        path.write_text(body, encoding="utf-8")
        return schema.load_suite(path)


class ExponentStringTest(unittest.TestCase):
    def test_exponent_without_dot_is_refused(self):
        for literal in ("1E-160", "-1E+16", "2e308", "1.5E10", ".5E3"):
            with self.subTest(literal=literal), self.assertRaisesRegex(ValueError, "loads as text"):
                _load(f"{{ A1: {literal} }}")

    def test_quoted_exponent_string_is_refused(self):
        with self.assertRaisesRegex(ValueError, "loads as text"):
            _load('{ A1: "1E-160" }')

    def test_yaml_float_form_is_a_number(self):
        case = _load("{ A1: 1.0E-160, A2: -1.0E+16 }").cases[0]
        self.assertEqual(case.setup["A1"], {"kind": "number", "value": 1e-160})
        self.assertEqual(case.setup["A2"], {"kind": "number", "value": -1e16})

    def test_explicit_text_record_is_kept(self):
        case = _load('{ A1: { kind: text, value: "1E-160" } }').cases[0]
        self.assertEqual(case.setup["A1"], {"kind": "text", "value": "1E-160"})

    def test_other_text_is_unaffected(self):
        case = _load('{ A1: "E5", A2: "1E", A3: "12", A4: "1.5" }').cases[0]
        for addr in ("A1", "A2", "A3", "A4"):
            self.assertEqual(case.setup[addr]["kind"], "text")


class WrittenSubnormalTest(unittest.TestCase):
    def test_subnormal_setup_value_is_refused(self):
        for literal in ("1.0e-320", "-5.0e-309", "{ kind: number, value: 1.0e-310 }"):
            with self.subTest(literal=literal), self.assertRaisesRegex(ValueError, "is subnormal"):
                _load(f"{{ A1: {literal} }}")

    def test_dbl_min_and_formula_form_are_accepted(self):
        case = _load("{ A1: 2.2250738585072014e-308, A2: '=2.30000000000100E-308-2.3E-308' }").cases[0]
        self.assertEqual(case.setup["A1"]["kind"], "number")
        self.assertEqual(case.setup["A2"]["kind"], "formula")


if __name__ == "__main__":
    unittest.main()
