"""Tests for `gen_raw_patch_ops.py`.

Run: `python3 -m unittest tools/api/gen_raw_patch_ops_test.py`
"""

from __future__ import annotations

import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import gen_raw_patch_ops as gen  # noqa: E402


def _quiet(*args: str) -> int:
    with contextlib.redirect_stdout(io.StringIO()):
        return gen.main(list(args))


class RawPatchOpsTest(unittest.TestCase):
    def test_render_is_stable_and_parses(self) -> None:
        ops = gen.rows()
        text = gen.render(ops)
        self.assertEqual(text, gen.render(gen.rows()))
        self.assertEqual(json.loads(text)["ops"], ops)

    def test_check_passes_on_the_committed_file(self) -> None:
        self.assertEqual(_quiet("--check"), 0)

    def test_check_fails_on_a_stale_or_missing_copy(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "raw_patch_ops.json"
            self.assertEqual(_quiet("--check", "--output", str(out)), 1)
            self.assertEqual(_quiet("--write", "--output", str(out)), 0)
            self.assertEqual(_quiet("--check", "--output", str(out)), 0)
            out.write_text(out.read_text(encoding="utf-8").replace('"updateView"', '"updateGone"'), encoding="utf-8")
            self.assertEqual(_quiet("--check", "--output", str(out)), 1)

    def test_written_copy_equals_the_committed_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "raw_patch_ops.json"
            self.assertEqual(_quiet("--write", "--output", str(out)), 0)
            self.assertEqual(out.read_text(encoding="utf-8"), gen.OUTPUT.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
