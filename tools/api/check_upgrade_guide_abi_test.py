"""Unit tests for check_upgrade_guide_abi.py, plus the check over the repository."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_upgrade_guide_abi as check  # noqa: E402

LEDGER = """# header
#   removed    gone from the header.
removed fm_old_one :: renamed fm_new_one
signature fm_changed :: takes a record
removed fm_never_published :: existed only before the release was cut
"""


class LedgerTest(unittest.TestCase):
    def test_reads_field_two_and_skips_comments(self) -> None:
        self.assertEqual(check.ledger_names(LEDGER), ["fm_old_one", "fm_changed", "fm_never_published"])


class GuidePathTest(unittest.TestCase):
    def test_guide_follows_the_project_version(self) -> None:
        guide = check.project_guide("project(formulon VERSION 2.3.4 LANGUAGES CXX)")
        self.assertEqual(guide.name, "upgrading-2.3.md")

    def test_no_version_is_an_error(self) -> None:
        with self.assertRaises(ValueError):
            check.project_guide("project(formulon LANGUAGES CXX)")


class MissingNamesTest(unittest.TestCase):
    released = {"fm_old_one", "fm_changed"}

    def test_a_published_name_must_appear_as_a_whole_word(self) -> None:
        guide = "`fm_old_one` is `fm_new_one`; fm_changed_ex is unrelated."
        self.assertEqual(check.missing_names(check.ledger_names(LEDGER), self.released, guide), ["fm_changed"])

    def test_an_unpublished_name_is_not_owed(self) -> None:
        guide = "`fm_old_one` and `fm_changed`."
        self.assertEqual(check.missing_names(check.ledger_names(LEDGER), self.released, guide), [])


class EvaluateTest(unittest.TestCase):
    owed = ["fm_old_one", "fm_changed"]

    def test_between_releases_the_owed_names_are_listed_and_pass(self) -> None:
        code, lines = check.evaluate((2, 3, 0), (2, 3, 0), self.owed, "upgrading-2.3.md", "names nothing")
        self.assertEqual(code, 0)
        self.assertEqual(
            lines, ["owed to the next upgrade guide: fm_old_one", "owed to the next upgrade guide: fm_changed"]
        )

    def test_a_raised_version_without_its_guide_fails(self) -> None:
        code, lines = check.evaluate((2, 4, 0), (2, 3, 0), self.owed, "upgrading-2.4.md", None)
        self.assertEqual(code, 1)
        self.assertEqual(
            lines, ["upgrading-2.4.md: missing; it owes fm_old_one", "upgrading-2.4.md: missing; it owes fm_changed"]
        )

    def test_a_raised_version_checks_its_guide(self) -> None:
        code, lines = check.evaluate((2, 4, 0), (2, 3, 0), self.owed, "upgrading-2.4.md", "`fm_old_one` only")
        self.assertEqual(code, 1)
        self.assertEqual(lines, ["upgrading-2.4.md: no mention of fm_changed"])
        code, lines = check.evaluate((2, 4, 0), (2, 3, 0), self.owed, "upgrading-2.4.md", "`fm_old_one`, `fm_changed`")
        self.assertEqual((code, lines), (0, []))

    def test_a_raised_version_with_nothing_owed_needs_no_guide(self) -> None:
        self.assertEqual(check.evaluate((2, 4, 0), (2, 3, 0), [], "upgrading-2.4.md", None), (0, []))


class RepositoryTest(unittest.TestCase):
    def test_the_guide_names_every_published_break(self) -> None:
        self.assertEqual(check.main([]), 0)


if __name__ == "__main__":
    unittest.main()
