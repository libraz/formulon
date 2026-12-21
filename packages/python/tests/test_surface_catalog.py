"""Function catalog surface tests."""

from __future__ import annotations

import json
import unittest
from pathlib import Path

import formulon
from formulon import (
    InvalidArgumentError,
    NotFoundError,
    get_function_metadata,
    list_function_names,
)


class FunctionCatalogTests(unittest.TestCase):
    def test_catalog_metadata(self) -> None:
        self.assertGreater(len(list_function_names("win-365-en_US")), 0)
        meta = get_function_metadata("SUM", "win-365-en_US")
        self.assertIsNotNone(meta)
        self.assertEqual(meta.name, "SUM")
        self.assertGreaterEqual(meta.min_arity, 1)
        # SUM is an unbounded variadic; the sentinel is normalized to None.
        self.assertIsNone(meta.max_arity)
        # Lazy-dispatch forms (not in the eager registry) still resolve.
        xlookup = get_function_metadata("XLOOKUP", "win-365-en_US")
        self.assertIsNotNone(xlookup)
        self.assertEqual(xlookup.name, "XLOOKUP")
        self.assertIn("XLOOKUP", list_function_names("win-365-en_US"))
        self.assertIsNone(get_function_metadata("NOT_A_REAL_FUNCTION", "win-365-en_US"))

    def test_list_function_names(self) -> None:
        names = list_function_names("win-365-en_US")
        self.assertTrue(all(isinstance(name, str) and name for name in names))
        self.assertEqual(names, sorted(names))

    def test_merge_function_metadata(self) -> None:
        base = get_function_metadata("XLOOKUP", "win-365-en_US")
        self.assertIsNotNone(base)
        # The engine leaves display metadata empty.
        self.assertIsNone(base.signature)
        self.assertIsNone(base.description)

        entry = {
            "signature": "XLOOKUP(lookup_value, lookup_array, return_array)",
            "description": "Searches a range or an array.",
            "aliases": {"fr-FR": "RECHERCHEX"},
            "localized": {"fr-FR": {"signature": "RECHERCHEX(...)", "description": "Recherche."}},
        }

        # Localized override wins for the matching locale.
        fr = formulon.merge_function_metadata(base, entry, "fr-FR")
        self.assertEqual(fr.signature, "RECHERCHEX(...)")
        self.assertEqual(fr.description, "Recherche.")
        self.assertEqual(fr.localized_name, "RECHERCHEX")
        # Structural fields survive the merge.
        self.assertEqual(fr.name, "XLOOKUP")

        # A locale with no localized/alias entry falls back to the default
        # signature/description and the canonical display name.
        de = formulon.merge_function_metadata(base, entry, "de-DE")
        self.assertEqual(
            de.signature,
            "XLOOKUP(lookup_value, lookup_array, return_array)",
        )
        self.assertEqual(de.description, "Searches a range or an array.")
        self.assertEqual(de.localized_name, "XLOOKUP")

        # No provider entry -> the engine's fields carry over; display metadata NULL.
        none = formulon.merge_function_metadata(base, None, "fr-FR")
        self.assertIsInstance(none, formulon.MergedFunctionMetadata)
        self.assertEqual(
            (none.name, none.min_arity, none.max_arity, none.availability),
            (base.name, base.min_arity, base.max_arity, base.availability),
        )
        self.assertEqual(none.localized_name, base.name)
        self.assertIsNone(none.signature)
        self.assertIsNone(none.description)

    def test_shipped_example_document_conforms_to_the_engine(self) -> None:
        """The example provider document must stay usable against this engine.

        ``docs/examples/function-metadata.example.json`` is offered as a
        ready-to-use starting point, but nothing else loads it, so a
        function rename or a schema change would leave a broken example
        shipped in the docs. Checking it here also pins the two claims the
        schema doc makes about the keys -- canonical, uppercase, English --
        against the engine that decides what canonical means.
        """
        path = Path(__file__).resolve().parents[3] / "docs" / "examples" / "function-metadata.example.json"
        document = json.loads(path.read_text(encoding="utf-8"))
        self.assertEqual(document["version"], 1)
        functions = document["functions"]
        self.assertTrue(functions, "the example document declares no functions")

        for name, entry in functions.items():
            self.assertEqual(name, name.upper(), f"{name} is not an uppercase key")
            base = get_function_metadata(name, "win-365-en_US")
            self.assertIsNotNone(base, f"{name} is not a function this engine knows")
            self.assertEqual(base.name, name, f"{name} is not the canonical spelling")
            # Merging must actually reach the entry: an alias-only entry
            # (VLOOKUP here) still has to resolve its display name, which is
            # what distinguishes a real merge from returning `base` verbatim.
            for locale in sorted(set(entry.get("aliases", {})) | set(entry.get("localized", {}))):
                merged = formulon.merge_function_metadata(base, entry, locale)
                self.assertEqual(merged.name, name)
                alias = entry.get("aliases", {}).get(locale)
                self.assertEqual(merged.localized_name, alias if alias is not None else name)


if __name__ == "__main__":
    unittest.main()


class HostCatalogTests(unittest.TestCase):
    """The catalog answers for the host of the profile it is asked under."""

    # The built-ins Excel on a Mac does not have, with their entry arity.
    HOST_ABSENT = (("FILTERXML", 2, 2), ("WEBSERVICE", 1, 1), ("ENCODEURL", 1, 1), ("JIS", 1, 1))

    def test_host_absent_functions_are_missing_on_mac_and_present_on_windows(self) -> None:
        for profile_id in ("mac-365-en_US", "mac-365-ja_JP", "mac-365-de_DE"):
            for name, _min_arity, _max_arity in self.HOST_ABSENT:
                self.assertIsNone(get_function_metadata(name, profile_id), f"{profile_id} {name}")
        for profile_id in ("win-365-en_US", "win-365-ja_JP"):
            for name, min_arity, max_arity in self.HOST_ABSENT:
                meta = get_function_metadata(name, profile_id)
                self.assertIsNotNone(meta, f"{profile_id} {name}")
                self.assertEqual(meta.name, name)
                self.assertEqual((meta.min_arity, meta.max_arity), (min_arity, max_arity))

    def test_a_common_function_reads_the_same_on_both_hosts(self) -> None:
        self.assertEqual(
            get_function_metadata("ABS", "mac-365-en_US"),
            get_function_metadata("ABS", "win-365-en_US"),
        )

    def test_listing_is_per_host_sorted_and_agrees_with_the_keyed_read(self) -> None:
        mac = list_function_names("mac-365-en_US")
        win = list_function_names("win-365-en_US")
        self.assertEqual(len(mac) + len(self.HOST_ABSENT), len(win))
        self.assertEqual(list_function_names("mac-365-de_DE"), mac)
        self.assertEqual(list_function_names("win-365-ja_JP"), win)
        self.assertEqual(mac, sorted(mac))
        self.assertEqual(win, sorted(win))
        for name, _min_arity, _max_arity in self.HOST_ABSENT:
            self.assertNotIn(name, mac)
            self.assertIn(name, win)
        listed = set(mac)
        for name in mac:
            self.assertIsNotNone(get_function_metadata(name, "mac-365-en_US"), name)
        for name in win:
            self.assertEqual(get_function_metadata(name, "mac-365-en_US") is not None, name in listed, name)

    def test_an_unknown_profile_is_refused_and_a_missing_one_is_a_type_error(self) -> None:
        with self.assertRaises(InvalidArgumentError):
            get_function_metadata("SUM", "nope")
        with self.assertRaises(InvalidArgumentError):
            list_function_names("nope")
        with self.assertRaises(TypeError):
            get_function_metadata("SUM")  # type: ignore[call-arg]
        with self.assertRaises(TypeError):
            list_function_names()  # type: ignore[call-arg]
        with self.assertRaises(TypeError):
            get_function_metadata("SUM", None)  # type: ignore[arg-type]
        with self.assertRaises(TypeError):
            list_function_names(None)  # type: ignore[arg-type]

    def test_a_function_the_host_lacks_has_no_localized_or_canonical_name_there(self) -> None:
        for name, _min_arity, _max_arity in self.HOST_ABSENT:
            with self.assertRaises(NotFoundError):
                formulon.localize_function_name(name, "mac-365-en_US")
            with self.assertRaises(NotFoundError):
                formulon.canonicalize_function_name(name, "mac-365-de_DE")
            self.assertEqual(formulon.canonicalize_function_name(name, "win-365-de_DE"), name)
