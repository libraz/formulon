"""A refusal is led by the public class that owns the method (tools/api/label_owner_cases.json).

Each row with a ``py`` twin calls a snake_case method of the row's target with ``py.args`` and expects a
``TypeError`` whose message starts with ``py.label``, then a space or the ``(`` of a call-shape refusal.
"""

from __future__ import annotations

import json
import unittest
from pathlib import Path
from typing import Any

from formulon import Workbook

_CASES = json.loads(
    (Path(__file__).resolve().parents[3] / "tools" / "api" / "label_owner_cases.json").read_text(encoding="utf-8")
)


def _target(wb: Workbook, name: str) -> Any:
    ws = wb.sheet(0)
    return {"workbook": wb, "sheet": ws, "workbook.ooxml": wb.ooxml, "sheet.ooxml": ws.ooxml}[name]


class LabelOwnerTests(unittest.TestCase):
    def test_a_refusal_names_the_class_that_owns_the_method(self) -> None:
        twins = [c for c in _CASES["cases"] if c["py"] is not None]
        self.assertTrue(twins)
        for case in twins:
            twin = case["py"]
            with self.subTest(label=twin["label"]), Workbook.create_default() as wb:
                method = getattr(_target(wb, case["target"]), twin["call"])
                with self.assertRaises(TypeError) as raised:
                    method(*twin["args"])
                message = str(raised.exception)
                label = twin["label"]
                self.assertTrue(
                    message.startswith(label) and message[len(label) : len(label) + 1] in (" ", "("),
                    f'expected "{label} ..." but got: {message}',
                )


if __name__ == "__main__":
    unittest.main()
