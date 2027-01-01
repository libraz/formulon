#!/usr/bin/env python3
"""Generates golden JSON from YAML cases by driving Mac Excel via xlwings.

Usage:
    python3 tools/oracle/oracle_gen.py [--suite NAME ...] [--cases-dir P]
                                       [--golden-dir P]

Default paths match the repository layout:

    cases:  tests/oracle/cases/*.yaml
    golden: tests/oracle/targets/mac-365-ja_JP/golden/*.golden.json

Each YAML under `cases/` is evaluated independently; the corresponding
`<suite>.golden.json` is rewritten from scratch. Failures in one suite do
not abort the rest — unless `--strict` is passed, in which case the first
error is fatal.

macOS + Excel 365 only. The generator calls `driver.ExcelOracle`, which
refuses to start on any other platform.
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

# Local imports — accept both `python3 tools/oracle/oracle_gen.py` (no
# package) and `python3 -m tools.oracle.oracle_gen` (package-style).
try:  # pragma: no cover - trivial fallback
    from tools.oracle import case_schema
    from tools.oracle.divergence_check import is_pending_stamp
    from tools.oracle.drivers import select_driver
    from tools.oracle.drivers.base import CaseResult, EnvironmentInfo
    from tools.oracle.drivers.base import excel_version_tuple as _version_tuple
    from tools.oracle.targets_manifest import _load_targets, utc_timestamp
    from tools.yaml_load import load_yaml
except ImportError:  # pragma: no cover
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    sys.path.append(str(Path(__file__).resolve().parents[2]))  # tools.yaml_load
    import case_schema  # type: ignore
    from divergence_check import is_pending_stamp  # type: ignore
    from drivers import select_driver  # type: ignore
    from drivers.base import CaseResult, EnvironmentInfo  # type: ignore
    from drivers.base import excel_version_tuple as _version_tuple  # type: ignore
    from targets_manifest import _load_targets, utc_timestamp  # type: ignore

    from tools.yaml_load import load_yaml


REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_CASES_DIR = REPO_ROOT / "tests" / "oracle" / "cases"
DEFAULT_GOLDEN_DIR = REPO_ROOT / "tests" / "oracle" / "targets" / "mac-365-ja_JP" / "golden"
DEFAULT_ENV_FILE = REPO_ROOT / "tests" / "oracle" / "targets" / "mac-365-ja_JP" / "ENVIRONMENT.md"
DEFAULT_DIVERGENCE = REPO_ROOT / "tests" / "divergence.yaml"
DEFAULT_TARGETS_FILE = Path(__file__).resolve().parent / "targets.yaml"


class ProgressBar:
    """Small dependency-free progress reporter for long Excel runs."""

    def __init__(self, total: int, *, enabled: bool) -> None:
        self.total = max(total, 0)
        self.enabled = enabled
        self.done = 0
        self.started = time.monotonic()
        self.interactive = sys.stderr.isatty()

    def step(self, n: int, label: str = "") -> None:
        if not self.enabled:
            return
        self.done = min(self.total, self.done + max(n, 0))
        elapsed = time.monotonic() - self.started
        pct = 100.0 if self.total == 0 else (self.done / self.total) * 100.0
        width = 28
        filled = width if self.total == 0 else int(width * self.done / self.total)
        bar = "#" * filled + "-" * (width - filled)
        suffix = f" {label}" if label else ""
        line = f"  [{bar}] {self.done}/{self.total} {pct:5.1f}% elapsed={elapsed:5.1f}s{suffix}"
        if self.interactive:
            print("\r" + line, end="", file=sys.stderr, flush=True)
            if self.done >= self.total:
                print(file=sys.stderr, flush=True)
        else:
            print(line, file=sys.stderr, flush=True)


def _resolve_target(targets_doc: Dict[str, object], name: Optional[str]) -> Dict[str, object]:
    """Returns the target record for `name` (or the primary if None)."""

    targets = targets_doc.get("targets") or {}
    if name is None:
        name = targets_doc.get("primary")  # type: ignore[assignment]
        if not isinstance(name, str):
            raise RuntimeError("targets.yaml is missing a `primary:` entry")
    if name not in targets:  # type: ignore[operator]
        avail = ", ".join(sorted(targets.keys()))  # type: ignore[union-attr]
        raise RuntimeError(f"unknown oracle target: {name!r} (available: {avail})")
    record = targets[name]  # type: ignore[index]
    if not isinstance(record, dict):
        raise RuntimeError(f"target {name!r} must be a mapping")
    record = dict(record)
    record["_name"] = name
    return record


def _result_to_json(result: CaseResult) -> Dict[str, object]:
    """Shapes a `CaseResult` into the on-wire `expect` JSON object."""

    if result.kind == "blank":
        return {"kind": "blank"}
    if result.kind == "number":
        return {"kind": "number", "value": result.value}
    if result.kind == "bool":
        return {"kind": "bool", "value": result.value}
    if result.kind == "text":
        return {"kind": "text", "value": result.value}
    if result.kind == "error":
        return {"kind": "error", "code": result.error_code or "#UNKNOWN!"}
    if result.kind == "array":
        return {
            "kind": "array",
            "value": result.value,
            "shape": result.array_shape,
        }
    if result.kind == "array_shape":
        # A spill too large to materialise: the shape plus the cells the
        # case asked to sample, keyed by absolute A1 address.
        return {
            "kind": "array_shape",
            "shape": result.array_shape,
            "samples": result.value,
        }
    return {"kind": result.kind}


def _env_to_json(env: EnvironmentInfo, iso_now: str, recalc: bool = False) -> Dict[str, object]:
    out: Dict[str, object] = {
        "excel_version": env.excel_version,
        "excel_locale": env.excel_locale,
        "date1904": env.date1904,
        "iterative": env.iterative,
    }
    # Stamped only for a suite that asks for it (`options.recalc`), so every other golden keeps its environment.
    if recalc:
        out["recalc"] = True
    out["generated_at"] = iso_now
    return out


def _with_recalc_stamp(environment: Dict[str, Any], recalc: bool) -> Dict[str, Any]:
    """``environment`` with its ``recalc`` stamp set from the suite option, placed where `_env_to_json` puts it."""

    out: Dict[str, Any] = {}
    for key, value in environment.items():
        if key == "recalc":
            continue
        if key == "generated_at" and recalc:
            out["recalc"] = True
        out[key] = value
    if recalc and "recalc" not in out:
        out["recalc"] = True
    return out


def _case_input(case: case_schema.Case) -> Dict[str, object]:
    result: Dict[str, object] = {
        "id": case.id,
        "formula": case.formula,
        "setup": case.setup,
    }
    # Emitted only when the case overrides the default placement, so cases
    # that keep the historical `Z1` anchor reach the driver unchanged.
    if case.formula_cell:
        result["formula_cell"] = case.formula_cell
    if case.capture:
        result["capture"] = case.capture
        result["samples"] = list(case.samples)
    if case.merges:
        result["merges"] = list(case.merges)
    if case.names:
        result["names"] = dict(case.names)
    return result


def _case_record(case: case_schema.Case) -> Dict[str, object]:
    """The input fields a golden records for a case, in golden field order."""

    record: Dict[str, object] = {
        "id": case.id,
        "formula": case.formula,
        "setup": case.setup,
    }
    if case.formula_cell:
        record["formula_cell"] = case.formula_cell
    if case.capture:
        record["capture"] = case.capture
    if case.merges:
        record["merges"] = list(case.merges)
    if case.names:
        record["names"] = dict(case.names)
    return record


_REUSE_ENV_KEYS = ("excel_version", "excel_locale", "date1904", "iterative")


def _reusable_expectations(
    suite: case_schema.Suite,
    existing: Optional[Dict[str, Any]],
    env_json: Dict[str, object],
) -> Dict[str, Dict[str, object]]:
    """Expectations an incremental run may keep from the suite's existing golden.

    A case is kept when the golden captured it in the same year, under the same
    Excel version, locale and workbook options, and its recorded inputs equal
    the YAML's. A date text without a year takes the current one, and a golden
    states one capture time for all its cases.
    Shape-captured cases are always re-run, since their samples are not
    recorded in the golden.
    """

    if not existing:
        return {}
    old_env = existing.get("environment") or {}
    if any(old_env.get(key) != env_json.get(key) for key in _REUSE_ENV_KEYS):
        return {}
    if str(old_env.get("generated_at"))[:4] != str(env_json.get("generated_at"))[:4]:
        return {}
    old_cases = {c.get("id"): c for c in existing.get("cases", []) if isinstance(c, dict)}
    keep: Dict[str, Dict[str, object]] = {}
    for case in suite.cases:
        old = old_cases.get(case.id)
        if old is None or "expect" not in old or case.capture:
            continue
        record = _case_record(case)
        if json.loads(json.dumps(record)) == {key: old.get(key) for key in record} and not (
            set(old) - set(record) - {"expect", "tolerance", "compare_mode"}
        ):
            keep[case.id] = old["expect"]
    return keep


def _write_golden(
    out_path: Path,
    suite: case_schema.Suite,
    env_json: Dict[str, object],
    results: List[CaseResult],
    skipped: Optional[Dict[str, str]] = None,
    observed: Optional[Dict[str, CaseResult]] = None,
    reused: Optional[Dict[str, Dict[str, object]]] = None,
) -> None:
    skipped = skipped or {}
    observed = observed or {}
    reused = reused or {}
    cases_out: List[Dict[str, object]] = []
    by_id = {r.id: r for r in results}
    for c in suite.cases:
        record = _case_record(c)
        if c.id in skipped:
            record["skipped"] = skipped[c.id]
            # Evidence for a still-pending divergence, recorded beside the
            # skip rather than in place of it: the case stays skipped until
            # someone compares this against Formulon and retires or stamps
            # the entry. See `_load_divergence_reprobes`.
            if c.id in observed:
                record["observed"] = _result_to_json(observed[c.id])
            cases_out.append(record)
            continue
        r = by_id.get(c.id)
        if r is None and c.id not in reused:
            record["skipped"] = "no result captured"
            cases_out.append(record)
            continue
        record["expect"] = _result_to_json(r) if r is not None else reused[c.id]
        if c.tolerance is not None:
            record["tolerance"] = c.tolerance.to_dict()
        if c.compare_mode is not None and c.compare_mode != "exact":
            record["compare_mode"] = c.compare_mode
        cases_out.append(record)

    doc = {
        "suite": suite.name,
        "description": suite.description,
        "environment": env_json,
        "tolerance": suite.tolerance.to_dict(),
        "cases": cases_out,
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    # Python's json.dumps is deterministic under sort_keys=False; we keep
    # the declared field order so goldens diff cleanly on regeneration.
    out_path.write_text(
        json.dumps(doc, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )


def _load_divergence_entries(path: Path) -> List[Dict[str, Any]]:
    """Read one divergence file without making it a generator dependency."""

    if not path.exists():
        return []
    try:
        doc = load_yaml(path.read_text(encoding="utf-8")) or {}
    except Exception:
        return []
    entries = doc.get("entries") if isinstance(doc, dict) else None
    if not isinstance(entries, list):
        return []
    return [entry for entry in entries if isinstance(entry, dict)]


# The explicit every-target value of a divergence entry's `applies_to`.
APPLIES_TO_ALL = "all"
# Host tokens: `mac` selects every `mac-*` target (an observation that rests on
# the Mac host, not on one locale).
APPLIES_TO_HOSTS = ("mac",)


def applies_to_matches(applies: Sequence[str], target_name: str) -> bool:
    """Whether a list-valued `applies_to` selects `target_name`.

    An item is a target name or a host token naming every `<host>-*` target.
    """

    return any(
        item == target_name or (item in APPLIES_TO_HOSTS and target_name.startswith(f"{item}-")) for item in applies
    )


def _applies_to_target(entry: Dict[str, Any], path: Path, label: str, target_name: str) -> bool:
    """Validate and evaluate an optional target selector on one entry.

    ``applies_to: all`` names every target explicitly; an absent selector
    means the same (divergence_check.py requires skip entries to spell it).
    """

    if "applies_to" not in entry or entry["applies_to"] is None:
        return True
    applies = entry["applies_to"]
    if applies == APPLIES_TO_ALL:
        return True
    if not isinstance(applies, list) or not all(isinstance(item, str) for item in applies):
        raise RuntimeError(
            f"{path}: entry {label!r} has invalid `applies_to`: expected list of strings, got {applies!r}"
        )
    return applies_to_matches(applies, target_name)


def _iter_skip_entries(
    path: Path,
    target_name: str,
    *,
    suites: Optional[Sequence[tuple[Path, case_schema.Suite]]] = None,
):
    """Yields `(entry, case_ids)` for every in-scope `skip-oracle` entry.

    Shared by `_load_divergence_skips` and `_load_divergence_reprobes` so
    the two agree on exactly which cases an entry selects.
    """

    suite_cases = {suite.name: [case.id for case in suite.cases] for _, suite in suites or []}
    for entry in _load_divergence_entries(path):
        mode = entry.get("mode", "tolerance")
        if mode != "skip-oracle":
            continue
        if "id" in entry or "ids" in entry:
            raw_ids = entry.get("ids") if "ids" in entry else [entry.get("id")]
        elif "suite" in entry or "suites" in entry:
            raw_suites = entry.get("suites") if "suites" in entry else [entry.get("suite")]
            if (
                not isinstance(raw_suites, list)
                or not raw_suites
                or not all(isinstance(name, str) and name for name in raw_suites)
            ):
                continue
            raw_ids = [case_id for name in raw_suites for case_id in suite_cases.get(name, [])]
        else:
            continue
        if (
            not isinstance(raw_ids, list)
            or not raw_ids
            or not all(isinstance(case_id, str) and case_id for case_id in raw_ids)
        ):
            continue
        label = ", ".join(raw_ids)
        if not _applies_to_target(entry, path, label, target_name):
            continue
        yield entry, raw_ids


def _load_divergence_skips(
    path: Path,
    target_name: str,
    *,
    suites: Optional[Sequence[tuple[Path, case_schema.Suite]]] = None,
) -> Dict[str, str]:
    """Loads case-id -> reason from divergence YAML entries whose mode is
    `skip-oracle` AND whose `applies_to` either includes `target_name` or
    is absent (default = applies to all targets).

    File-level read / parse failures fall back to an empty dict so a
    completely missing or unreadable divergence file does not abort
    generation. Entry-level type errors (e.g. `applies_to` is not a list)
    are surfaced as `RuntimeError` so typos are caught by the caller
    rather than silently masking entries.
    """

    out: Dict[str, str] = {}
    for entry, raw_ids in _iter_skip_entries(path, target_name, suites=suites):
        reason = str(entry.get("reason", "divergence.yaml skip-oracle"))
        for case_id in raw_ids:
            out[case_id] = reason
    return out


def _load_divergence_reprobes(
    path: Path,
    target_name: str,
    *,
    suites: Optional[Sequence[tuple[Path, case_schema.Suite]]] = None,
) -> Dict[str, str]:
    """Loads case-id -> pending stamp for skips that still owe an observation.

    A `skip-oracle` entry excludes its cases from *verification*, which is
    a deliberate policy. It must not also exclude them from *capture*: an
    entry whose `last_verified_excel_version` is a pending stamp is, by
    definition, one asking for a fresh look at Excel, and skipping it at
    capture time is what makes that request unsatisfiable -- every run
    silently reproduces the same "still pending" state no matter which
    Excel it ran against.

    So the cases named here are still driven through Excel, and what Excel
    answers is recorded alongside the skip reason (never in its place, so
    the verifier keeps skipping until a human adjudicates). Entries with a
    verified stamp are settled and stay unprobed.
    """

    out: Dict[str, str] = {}
    for entry, raw_ids in _iter_skip_entries(path, target_name, suites=suites):
        stamp = entry.get("last_verified_excel_version")
        if not is_pending_stamp(stamp):
            continue
        for case_id in raw_ids:
            out[case_id] = str(stamp or "")
    return out


# A metadata entry's `tolerance: suite` widens each case's own tolerance to at
# least the suite default on that target, axis by axis.
SUITE_TOLERANCE = "suite"


@dataclass(frozen=True)
class DivergenceMetadata:
    """One target-scoped metadata overlay sourced from divergence.yaml."""

    ids: frozenset[str]
    suites: frozenset[str]
    tolerance: Optional[case_schema.Tolerance]
    compare_mode: Optional[str]
    has_tolerance: bool
    has_compare_mode: bool
    at_least_suite: bool = False


def _selector_values(entry: Dict[str, Any], path: Path, index: int) -> tuple[frozenset[str], frozenset[str]]:
    """Validate exactly one of id(s) or suite(s) and return its members."""

    selectors: list[tuple[str, frozenset[str]]] = []
    for singular, plural in (("id", "ids"), ("suite", "suites")):
        if singular in entry:
            value = entry[singular]
            if not isinstance(value, str) or not value:
                raise RuntimeError(f"{path}: entries[{index}] `{singular}` must be a non-empty string")
            selectors.append((singular, frozenset({value})))
        if plural in entry:
            value = entry[plural]
            if not isinstance(value, list) or not value or not all(isinstance(item, str) and item for item in value):
                raise RuntimeError(f"{path}: entries[{index}] `{plural}` must be a non-empty list of strings")
            selectors.append((plural, frozenset(value)))
    if len(selectors) != 1:
        raise RuntimeError(f"{path}: entries[{index}] metadata needs exactly one of id, ids, suite, or suites")
    name, values = selectors[0]
    return (values, frozenset()) if name in {"id", "ids"} else (frozenset(), values)


def _load_divergence_metadata(path: Path, target_name: str) -> List[DivergenceMetadata]:
    """Load tolerance / comparison metadata for a generation target.

    The divergence registry remains the reviewable source of every oracle
    exception. Metadata may target individual case IDs or entire suites;
    later entries (and the target-specific file) override earlier fields.
    `tolerance: suite` widens a case's own tolerance to at least the suite
    default on the target, axis by axis, while other targets keep the case's
    value.
    """

    out: List[DivergenceMetadata] = []
    for index, entry in enumerate(_load_divergence_entries(path)):
        if entry.get("mode", "tolerance") == "skip-oracle":
            continue
        has_tolerance = "tolerance" in entry
        has_compare_mode = "compare_mode" in entry
        if not has_tolerance and not has_compare_mode:
            continue
        label = str(entry.get("id") or entry.get("suite") or f"entries[{index}]")
        if not _applies_to_target(entry, path, label, target_name):
            continue
        ids, suites = _selector_values(entry, path, index)
        tolerance: Optional[case_schema.Tolerance] = None
        if has_tolerance and entry["tolerance"] != SUITE_TOLERANCE:
            try:
                tolerance = case_schema._load_tolerance(entry["tolerance"], where=f"{path}: {label}")
            except (TypeError, ValueError) as exc:
                raise RuntimeError(str(exc)) from exc
        compare_mode: Optional[str] = None
        if has_compare_mode:
            raw_mode = entry["compare_mode"]
            if not isinstance(raw_mode, str) or raw_mode not in case_schema.COMPARE_MODES:
                raise RuntimeError(
                    f"{path}: {label}: invalid compare_mode {raw_mode!r}; "
                    f"expected one of {sorted(case_schema.COMPARE_MODES)}"
                )
            compare_mode = None if raw_mode == "exact" else raw_mode
        out.append(
            DivergenceMetadata(
                ids=ids,
                suites=suites,
                tolerance=tolerance,
                compare_mode=compare_mode,
                has_tolerance=has_tolerance,
                has_compare_mode=has_compare_mode,
                at_least_suite=has_tolerance and entry["tolerance"] == SUITE_TOLERANCE,
            )
        )
    return out


def _at_least_suite(case_tolerance: Optional[case_schema.Tolerance], suite_tolerance: case_schema.Tolerance):
    """The case tolerance widened to the suite's on each axis; None when that is the suite's."""

    if case_tolerance is None:
        return None
    widened = case_schema.Tolerance(
        abs=max(case_tolerance.abs, suite_tolerance.abs), rel=max(case_tolerance.rel, suite_tolerance.rel)
    )
    return None if widened == suite_tolerance else widened


def _apply_divergence_metadata(
    suites: Sequence[tuple[Path, case_schema.Suite]], metadata: Sequence[DivergenceMetadata]
) -> List[tuple[Path, case_schema.Suite]]:
    """Return suites with reviewed divergence metadata overlaid on cases."""

    out: List[tuple[Path, case_schema.Suite]] = []
    for path, suite in suites:
        cases: List[case_schema.Case] = []
        for case in suite.cases:
            tolerance = case.tolerance
            compare_mode = case.compare_mode
            changed = False
            for overlay in metadata:
                if case.id not in overlay.ids and suite.name not in overlay.suites:
                    continue
                if overlay.at_least_suite:
                    tolerance = _at_least_suite(tolerance, suite.tolerance)
                    changed = True
                elif overlay.has_tolerance:
                    tolerance = overlay.tolerance
                    changed = True
                if overlay.has_compare_mode:
                    compare_mode = overlay.compare_mode
                    changed = True
            cases.append(replace(case, tolerance=tolerance, compare_mode=compare_mode) if changed else case)
        out.append((path, replace(suite, cases=cases)))
    return out


def _refresh_golden_metadata(golden: Dict[str, Any], suite: case_schema.Suite) -> Dict[str, Any]:
    """Return ``golden`` with each case's tolerance / compare_mode taken from ``suite``.

    Only the comparison metadata changes: expectations, skips and the
    environment stay as captured, except the environment's ``recalc`` stamp,
    which says how the engine is compared rather than what Excel reported.
    A case the golden records with an
    expectation carries the fields as `_write_golden` would emit them; a
    skipped case carries neither.
    """

    by_id = {case.id: case for case in suite.cases}
    cases_out: List[Dict[str, Any]] = []
    for old in golden.get("cases", []):
        record = {key: value for key, value in old.items() if key not in ("tolerance", "compare_mode")}
        case = by_id.get(old.get("id"))
        if case is not None and "expect" in record:
            if case.tolerance is not None:
                record["tolerance"] = case.tolerance.to_dict()
            if case.compare_mode is not None and case.compare_mode != "exact":
                record["compare_mode"] = case.compare_mode
        cases_out.append(record)
    out = dict(golden)
    if "environment" in golden:
        out["environment"] = _with_recalc_stamp(golden["environment"], bool(suite.options.get("recalc", False)))
    out["tolerance"] = suite.tolerance.to_dict()
    out["cases"] = cases_out
    return out


def _tree_wide_excel_version(golden_dir: Path, fallback: str) -> str:
    """Returns the oldest ``environment.excel_version`` among every
    committed golden in ``golden_dir``.

    `ENVIRONMENT.md` documents itself as covering *all* of the selected
    target's `golden/` directory, not just the suite(s) a given `oracle-gen`
    invocation happened to touch. A per-suite `--suite` regeneration
    only advances that one suite's stamp; the tree-level file must
    keep following whichever committed suite is oldest, or
    `make oracle-contribute` will tell a contributor whose Excel
    matches that oldest suite that nothing needs regenerating.
    """

    versions: List[Tuple[Tuple[int, ...], str]] = []
    for path in sorted(golden_dir.glob("*.golden.json")):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        version = data.get("environment", {}).get("excel_version")
        if not isinstance(version, str) or not version:
            continue
        parsed = _version_tuple(version)
        if parsed == (0,):
            # Not a parseable Microsoft 365 build (e.g. a hand-seeded
            # placeholder) -- exclude it rather than let it collapse
            # the tree-wide stamp down to "0".
            continue
        versions.append((parsed, version))
    if not versions:
        return fallback
    return min(versions, key=lambda pair: pair[0])[1]


def _display_path(path: Path) -> str:
    """Repo-relative POSIX path when `path` is inside the repo, else absolute."""
    try:
        return path.relative_to(REPO_ROOT).as_posix()
    except ValueError:
        return path.as_posix()


def _write_environment_md(
    path: Path, env: EnvironmentInfo, iso_now: str, *, excel_version: str, golden_dir: Path
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    # Name the directory this file actually documents: each target keeps its
    # own ENVIRONMENT.md next to its own goldens.
    documented_dir = _display_path(golden_dir)
    body = (
        "# Oracle Environment\n\n"
        "This file records the oldest Excel version any committed suite\n"
        f"in `{documented_dir}/` was generated against. Reviewers\n"
        "should watch this file on oracle-gen PRs to catch\n"
        "version-driven divergences early.\n\n"
        f"- **Excel version**: `{excel_version}`\n"
        f"- **Excel locale**: `{env.excel_locale}`\n"
        f"- **date1904**: `{env.date1904}`\n"
        f"- **iterative**: `{env.iterative}`\n"
        f"- **generated_at**: `{iso_now}`\n"
    )
    path.write_text(body, encoding="utf-8")


# Cases per workbook. Mac Excel has died mid-suite on a book of ~800 case
# sheets, so a suite runs in books of this many cases unless asked otherwise.
DEFAULT_BATCH_SIZE = 250


def build_parser() -> argparse.ArgumentParser:
    """The command-line parser of `main`."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--suite",
        action="append",
        default=None,
        metavar="NAME",
        help="Run only the named suite(s); defaults to all YAML files.",
    )
    parser.add_argument(
        "--case",
        action="append",
        default=None,
        metavar="ID",
        help="Run only the named case id(s) within the selected suite(s).",
    )
    parser.add_argument(
        "--target",
        default=None,
        metavar="NAME",
        help=(
            "Oracle target from tools/oracle/targets.yaml; defaults to the "
            "`primary:` entry (mac-365-ja_JP). The target supplies "
            "`output_dir` (-> --golden-dir) and `environment_md` unless "
            "those are explicitly overridden on the command line."
        ),
    )
    parser.add_argument(
        "--targets-file",
        type=Path,
        default=DEFAULT_TARGETS_FILE,
        help="Path to targets.yaml (rarely needs overriding).",
    )
    parser.add_argument(
        "--cases-dir",
        type=Path,
        default=DEFAULT_CASES_DIR,
        help="Directory of *.yaml case files.",
    )
    parser.add_argument(
        "--golden-dir",
        type=Path,
        default=None,
        help=("Directory to write *.golden.json files to. Overrides the selected target's `output_dir`."),
    )
    parser.add_argument(
        "--divergence",
        type=Path,
        default=DEFAULT_DIVERGENCE,
        help="YAML listing cases to skip / widen; see tests/divergence.yaml.",
    )
    parser.add_argument(
        "--incremental",
        action="store_true",
        help=(
            "Drive only the cases the suite's existing golden lacks or recorded "
            "with different inputs, and keep the rest. A suite whose golden was "
            "captured in another year, or under another Excel version, locale or "
            "workbook option, is captured in full."
        ),
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Abort on first suite failure instead of continuing.",
    )
    parser.add_argument(
        "--no-reprobe",
        action="store_true",
        help=(
            "Do not drive skipped cases whose last_verified_excel_version is still "
            "pending through Excel. They are probed by default because a skip that "
            "also suppresses capture can never produce the observation it asks for."
        ),
    )
    parser.add_argument(
        "--visible",
        action="store_true",
        help="Show the Excel window during generation (debug aid).",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Print per-suite progress around driver calls.",
    )
    parser.add_argument(
        "--progress",
        action="store_true",
        help="Show a progress bar while batches complete.",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=DEFAULT_BATCH_SIZE,
        metavar="N",
        help=(
            f"Run each suite through the driver in chunks of N cases, each in a fresh workbook "
            f"(default {DEFAULT_BATCH_SIZE}); 0 runs a whole suite in one workbook."
        ),
    )
    parser.add_argument(
        "--metadata-only",
        action="store_true",
        help=(
            "Rewrite only the tolerance / compare_mode of the target's existing goldens from the "
            "cases and divergence metadata; Excel is not driven and expectations are kept."
        ),
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    args = build_parser().parse_args(argv)

    # Resolve target metadata. Errors here are fatal — we'd rather refuse
    # to start than write goldens to a stale path on a typo.
    try:
        targets_doc = _load_targets(args.targets_file)
        target = _resolve_target(targets_doc, args.target)
    except RuntimeError as exc:
        print(f"oracle-gen: {exc}", file=sys.stderr)
        return 2

    # Per-target paths, but always honour explicit CLI overrides.
    target_output = target.get("output_dir")
    if args.golden_dir is not None:
        golden_dir = args.golden_dir
    elif isinstance(target_output, str) and target_output:
        golden_dir = REPO_ROOT / target_output
    else:
        golden_dir = DEFAULT_GOLDEN_DIR

    target_env_md = target.get("environment_md")
    if isinstance(target_env_md, str) and target_env_md:
        env_md_path = REPO_ROOT / target_env_md
    else:
        env_md_path = DEFAULT_ENV_FILE

    suites = case_schema.discover_suites(args.cases_dir)
    if args.suite:
        wanted = set(args.suite)
        suites = [(p, s) for (p, s) in suites if s.name in wanted]
    if args.case:
        if args.golden_dir is None:
            print(
                "oracle-gen: --case is diagnostic-only; pass --golden-dir "
                "to avoid overwriting committed suite goldens with a subset.",
                file=sys.stderr,
            )
            return 2
        wanted_cases = set(args.case)
        filtered_suites = []
        for path, suite in suites:
            suite = case_schema.Suite(
                name=suite.name,
                description=suite.description,
                locale=suite.locale,
                tolerance=suite.tolerance,
                options=suite.options,
                cases=[c for c in suite.cases if c.id in wanted_cases],
            )
            if suite.cases:
                filtered_suites.append((path, suite))
        suites = filtered_suites
    if not suites:
        print(f"oracle-gen: no YAML suites found in {args.cases_dir}")
        return 0

    try:
        skips = _load_divergence_skips(args.divergence, target["_name"], suites=suites)
        reprobes = {} if args.no_reprobe else _load_divergence_reprobes(args.divergence, target["_name"], suites=suites)
        metadata = _load_divergence_metadata(args.divergence, target["_name"])

        # Variants may declare an extra `divergence:` path in targets.yaml,
        # interpreted relative to the repo root. Entries there override the
        # primary file on key collision because they're more specific.
        target_div = target.get("divergence")
        if isinstance(target_div, str) and target_div:
            variant_div_path = REPO_ROOT / target_div
            if variant_div_path.exists():
                variant_skips = _load_divergence_skips(variant_div_path, target["_name"], suites=suites)
                skips.update(variant_skips)
                if not args.no_reprobe:
                    reprobes.update(_load_divergence_reprobes(variant_div_path, target["_name"], suites=suites))
                metadata.extend(_load_divergence_metadata(variant_div_path, target["_name"]))
    except RuntimeError as exc:
        print(f"oracle-gen: {exc}", file=sys.stderr)
        return 2

    suites = _apply_divergence_metadata(suites, metadata)

    if args.metadata_only:
        for _, suite in suites:
            golden_path = golden_dir / f"{suite.name}.golden.json"
            if not golden_path.exists():
                continue
            golden = json.loads(golden_path.read_text(encoding="utf-8"))
            refreshed = _refresh_golden_metadata(golden, suite)
            if refreshed != golden:
                golden_path.write_text(json.dumps(refreshed, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
                print(f"oracle-gen: refreshed metadata in {golden_path}")
        return 0

    iso_now = utc_timestamp()

    # Driver factory errors (wrong host OS, missing config) are fatal --
    # we'd rather refuse to start than dump a confusing traceback halfway
    # through. The factory's RuntimeError already carries an actionable
    # message; just forward it as a regular CLI error.
    try:
        oracle_cm = select_driver(target, visible=args.visible)
    except RuntimeError as exc:
        print(f"oracle-gen: {exc}", file=sys.stderr)
        return 2

    with oracle_cm as oracle:
        # Sentinel: refuse to start when Excel is pre-M365 (Office 2019
        # or earlier). Without this check the generator silently bakes
        # #NAME? into the golden for every post-2019 function -- the
        # exact failure mode that produced the now-deleted win-2019
        # archive. See OracleDriver.assert_m365_or_abort.
        try:
            oracle.assert_m365_or_abort()
        except RuntimeError as exc:
            print(f"oracle-gen: {exc}", file=sys.stderr)
            return 2

        env = oracle.probe_environment()

        # Reconcile detected vs declared locale:
        #   detected != "" and == declared  -> happy path, use detected
        #   detected != "" and != declared  -> warn + use detected (the
        #       Excel install really is in a different language; the
        #       goldens should reflect that, not the target's wishful
        #       thinking)
        #   detected == "" and declared set -> probe failed (unknown
        #       country code, attached to a non-localised build, etc.);
        #       silently fall back to declared so contributors aren't
        #       blocked while we wait to extend the country-code map.
        target_locale = target.get("locale")
        if isinstance(target_locale, str) and target_locale and env.excel_locale and env.excel_locale != target_locale:
            print(
                f"oracle-gen: warning: target {target['_name']!r} declares "
                f"locale={target_locale!r} but Excel reports "
                f"{env.excel_locale!r}; goldens will record the detected "
                "locale. Re-run with the matching --target if this is "
                "unexpected.",
                file=sys.stderr,
            )
        if not env.excel_locale and isinstance(target_locale, str) and target_locale:
            env = EnvironmentInfo(
                excel_version=env.excel_version,
                excel_locale=target_locale,
                date1904=env.date1904,
                iterative=env.iterative,
            )

        exit_code = 0
        for path, suite in suites:
            print(f"[oracle-gen] {suite.name}  ({len(suite.cases)} cases)")
            try:
                # Carry divergence.yaml skips into the per-run map. The
                # driver still gets the full case list so row numbering
                # stays aligned; we'll drop the skipped ids on write.
                # A skipped case whose stamp is still pending stays in the
                # run -- its result is written as `observed`, not `expect`.
                runnable = [c for c in suite.cases if c.id not in skips or c.id in reprobes]
                env_copy = EnvironmentInfo(
                    excel_version=env.excel_version,
                    excel_locale=env.excel_locale,
                    date1904=suite.options.get("date1904", False),
                    iterative=suite.options.get("iterative", False),
                )
                this_env_json = _env_to_json(env_copy, iso_now, recalc=bool(suite.options.get("recalc", False)))
                out_path = golden_dir / f"{suite.name}.golden.json"
                reused: Dict[str, Dict[str, object]] = {}
                if args.incremental and out_path.exists():
                    existing = json.loads(out_path.read_text(encoding="utf-8"))
                    reused = _reusable_expectations(suite, existing, this_env_json)
                    runnable = [c for c in runnable if c.id not in reused or c.id in reprobes]
                    if not runnable:
                        this_env_json = existing["environment"]
                    print(f"  incremental: {len(reused)} kept, {len(runnable)} to capture")
                case_inputs = [_case_input(c) for c in runnable]
                results: List[CaseResult] = []
                if args.batch_size and args.batch_size < 1:
                    raise ValueError("--batch-size must be >= 1")
                batch_size = args.batch_size or len(case_inputs) or 1
                progress = ProgressBar(
                    len(case_inputs),
                    enabled=args.progress or args.verbose,
                )
                for start in range(0, len(case_inputs), batch_size):
                    batch = case_inputs[start : start + batch_size]
                    if args.verbose:
                        first = batch[0]["id"] if batch else ""
                        last = batch[-1]["id"] if batch else ""
                        if not progress.interactive:
                            print(
                                f"  running cases {start + 1}-{start + len(batch)}"
                                f"/{len(case_inputs)} ({first}..{last})...",
                                flush=True,
                            )
                    else:
                        first = ""
                        last = ""
                    results.extend(
                        oracle.run_suite(
                            suite.name,
                            batch,
                            date1904=env_copy.date1904,
                            iterative=env_copy.iterative,
                        )
                    )
                    label = f"{first}..{last}" if first and last else ""
                    progress.step(len(batch), label=label)
                if args.verbose:
                    print(f"  captured {len(results)} result(s)", flush=True)
                # Drivers may report per-case runtime skips (e.g. a
                # formula that the COM bridge refused on this build);
                # merge those into the divergence-derived skip set so
                # the golden carries the actual reason rather than a
                # generic "no result captured".
                merged_skips: Dict[str, str] = {c.id: skips[c.id] for c in suite.cases if c.id in skips}
                runtime_results: List[CaseResult] = []
                observed: Dict[str, CaseResult] = {}
                runtime_skipped = 0
                for r in results:
                    if r.kind == "skipped":
                        merged_skips.setdefault(
                            r.id,
                            f"driver skip: {r.value or 'unknown reason'}",
                        )
                        runtime_skipped += 1
                    elif r.id in merged_skips:
                        # A reprobe: Excel answered, but the entry is still
                        # skipped, so this is evidence rather than a golden.
                        observed[r.id] = r
                    else:
                        runtime_results.append(r)
                if runtime_skipped:
                    print(f"  ! {runtime_skipped} case(s) skipped by driver (see golden 'skipped' fields)")
                if observed:
                    print(
                        f"  * {len(observed)} skipped case(s) still owed an observation and were probed "
                        "anyway (see golden 'observed' fields)"
                    )
                _write_golden(
                    out_path,
                    suite,
                    this_env_json,
                    runtime_results,
                    skipped=merged_skips,
                    observed=observed,
                    reused=reused,
                )
                print(f"  -> {_display_path(out_path)}")
            except Exception as exc:
                exit_code = 1
                print(f"  ! failed: {exc}")
                if args.strict:
                    return exit_code

        # Only advance the tree-level stamp on a genuine full-corpus,
        # fully-successful run against the target's own committed golden
        # directory. A `--suite`/`--case` filtered run, or one redirected
        # to a scratch `--golden-dir`, only tells us about a slice of the
        # tree and must not overwrite the file that documents the whole
        # thing.
        if not args.suite and not args.case and args.golden_dir is None and exit_code == 0:
            excel_version = _tree_wide_excel_version(golden_dir, env.excel_version)
            _write_environment_md(env_md_path, env, iso_now, excel_version=excel_version, golden_dir=golden_dir)
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
