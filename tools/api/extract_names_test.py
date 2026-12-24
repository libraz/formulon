"""Unit tests for extract_names.py: the usage links between C types and binding types."""

from __future__ import annotations

import os
import subprocess
import sys
import unittest
from collections import Counter
from fractions import Fraction
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import extract_names  # noqa: E402

_SCRIPT = Path(__file__).resolve().parent / "extract_names.py"
_DTS = extract_names.REPO_ROOT / "src" / "wasm" / "formulon.d.ts"


class LinkByUsageTest(unittest.TestCase):
    def test_a_tied_vote_goes_to_the_closer_name(self) -> None:
        votes = Counter({"WidgetPartCallback": Fraction(2, 3), "WidgetPartInput": Fraction(2, 3)})
        request = (0, "fm_widget_part_spec_t", "WidgetPartSpec", votes)
        self.assertEqual(extract_names._link_by_usage([request], {}), {0: "WidgetPartInput"})

    def test_a_contested_type_goes_to_the_stronger_claim_whichever_is_asked_first(self) -> None:
        spec = (0, "fm_widget_spec_t", "WidgetSpec", Counter({"Widget": Fraction(2, 3), "WidgetInput": Fraction(2, 3)}))
        info = (1, "fm_widget_info_t", "WidgetInfo", Counter({"Widget": Fraction(4)}))
        for requests in ([spec, info], [info, spec]):
            with self.subTest(first=requests[0][1]):
                self.assertEqual(extract_names._link_by_usage(requests, {}), {0: "WidgetInput", 1: "Widget"})

    def test_an_equal_claim_on_one_name_goes_to_the_lower_c_name(self) -> None:
        a = (0, "fm_widget_a_t", "WidgetA", Counter({"Widget": 1}))
        b = (1, "fm_widget_b_t", "WidgetB", Counter({"Widget": 1}))
        for requests in ([a, b], [b, a]):
            with self.subTest(first=requests[0][1]):
                self.assertEqual(extract_names._link_by_usage(requests, {}), {0: "Widget"})

    def test_a_linked_or_unlike_name_is_never_chosen(self) -> None:
        votes = Counter({"Widget": 5, "Gadget": 9})
        self.assertEqual(extract_names._link_by_usage([(0, "fm_widget_t", "Widget", votes)], {"Widget": "x"}), {})


@unittest.skipUnless(_DTS.exists(), "needs the assembled src/wasm/formulon.d.ts")
class HashOrderTest(unittest.TestCase):
    def test_the_ledger_is_the_same_under_different_hash_seeds(self) -> None:
        outputs = []
        for seed in ("0", "2"):
            env = {**os.environ, "PYTHONHASHSEED": seed}
            done = subprocess.run(
                [sys.executable, str(_SCRIPT)], cwd=extract_names.REPO_ROOT, env=env, capture_output=True, text=True
            )
            self.assertEqual(done.returncode, 0, done.stderr)
            outputs.append(done.stdout)
        self.assertEqual(outputs[0], outputs[1])


if __name__ == "__main__":
    unittest.main()
