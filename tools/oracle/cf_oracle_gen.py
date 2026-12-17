#!/usr/bin/env python3
"""Generates conditional-formatting golden JSON from CF cases by driving
Mac Excel via xlwings + openpyxl.

Usage:
    python3 tools/oracle/cf_oracle_gen.py [--suite NAME ...]
                                          [--cases-dir PATH]
                                          [--golden-dir PATH]

For each `<cases-dir>/<suite>.case.json`, the generator builds one xlsx
per case via openpyxl (cell data + CF rules), opens it under a hidden
Excel.app instance, recalculates, then captures
``DisplayFormat.Interior`` per cell in the case range. The captured fill
colours are matched back to the rule descriptors to produce a
``<suite>.golden.json`` file shaped like the hand-authored
self-baselines under the primary target's ``golden_cf/`` directory.

Supported rule types (matches the smoke suite):

  - ``CellIs``, ``Top10``, ``AboveAverage``, ``ContainsText``,
    ``BeginsWith``, ``EndsWith``, ``NotContainsText``,
    ``ContainsBlanks``, ``NotContainsBlanks``, ``ContainsErrors``,
    ``NotContainsErrors``, ``DuplicateValues``, ``UniqueValues``,
    ``Expression`` -> ``DifferentialFormat`` match. The rule's ``dxf``
    fill is set to a deterministic fingerprint colour so the generator
    can map the captured ``DisplayFormat`` colour back to the
    originating rule's declared ``dxf_id``. Adding another
    DifferentialFormat-bearing rule type only requires extending
    ``_build_workbook`` to emit it via openpyxl; the capture path is
    shared.
  - ``ColorScale`` -> ``ColorScale`` match. The captured fill is the
    colour Excel resolved by interpolating between stops.

Visual rules (``DataBar``, ``IconSet``) are computed independently:

  - Excel does not surface per-cell rendered bar length or icon
    bucket through ``DisplayFormat``. The generator instead reads the
    rule's metadata (thresholds, colours, icon set name) back from
    ``format_conditions(i)`` after Excel has loaded the workbook,
    falls back to descriptor values when an appscript attribute does
    not resolve, then computes per-cell results in Python using the
    documented Microsoft VBA semantics:
      DataBar  -> https://learn.microsoft.com/en-us/office/vba/api/excel.databar
      IconSet  -> https://learn.microsoft.com/en-us/office/vba/api/excel.iconsetcondition
    This is a "documented-semantics pin" — Formulon's evaluator is
    locked against an independent Python implementation of the spec
    rather than against Excel's render path. Excel still validates
    that the rule is loadable and the workbook recalculates without
    error; that's where the generator's value-add is.

  - ``TimePeriod``: Excel's ``timePeriod`` rules read live ``TODAY()``
    at evaluation time, which makes a deterministic golden hard to
    pin. The smoke suite sidesteps this by rewriting each TimePeriod
    case as an ``Expression`` rule that references a baked-in serial
    (e.g. today=46144 for 2026-05-03). The generator's existing
    ``Expression`` branch handles those cases via the same dxf-
    fingerprint trick as ``CellIs``. The four week-boundary buckets
    (Last7Days, ThisWeek, LastWeek, NextWeek) need a frozen-clock
    capture path (libfaketime or similar) and are deferred.

macOS + Excel 365 only. The generator refuses to start on any other
platform.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import platform
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as _xml_escape

try:  # pragma: no cover - trivial fallback
    from tools.oracle.cf_visual_semantics import (
        _ICON_SET_FORMULON_TO_OOXML,
        _X14_ONLY_ICON_SETS,
        _cell_in_block,
        _compute_visual_matches,
    )
    from tools.oracle.provenance import _M365_SENTINEL
    from tools.oracle.targets_manifest import target_root, track_primary, track_variants, utc_timestamp
except ImportError:  # pragma: no cover
    from cf_visual_semantics import (  # type: ignore
        _ICON_SET_FORMULON_TO_OOXML,
        _X14_ONLY_ICON_SETS,
        _cell_in_block,
        _compute_visual_matches,
    )
    from provenance import _M365_SENTINEL  # type: ignore
    from targets_manifest import target_root, track_primary, track_variants, utc_timestamp  # type: ignore

try:
    from tools.yaml_load import load_yaml
except ImportError:  # run as a script: the repository root holds tools/yaml_load.py
    sys.path.append(str(Path(__file__).resolve().parents[2]))
    from tools.yaml_load import load_yaml

REPO_ROOT = Path(__file__).resolve().parents[2]
# Workbooks Excel opens live inside its own container: a path outside it raises a sandbox file-access panel that an
# unattended capture would wait on.
CONTAINER_DIR = Path.home() / "Library/Containers/com.microsoft.Excel/Data/formulon_cf_oracle"
DEFAULT_CASES_DIR = REPO_ROOT / "tests" / "oracle" / "cases_cf"
DEFAULT_GOLDEN_DIR = REPO_ROOT / "tests" / "oracle" / "targets" / "mac-365-ja_JP" / "golden_cf"
DEFAULT_TARGETS_FILE = REPO_ROOT / "tools" / "oracle" / "targets.yaml"


def _load_targets(path: Path) -> Dict[str, Any]:
    """Load the target manifest and fail closed on a malformed document."""

    if not path.exists():
        raise RuntimeError(f"oracle targets file not found: {path}")
    try:
        doc = load_yaml(path.read_text(encoding="utf-8")) or {}
    except ImportError as exc:  # pragma: no cover - setup failure
        raise RuntimeError("PyYAML is required to inspect oracle targets") from exc
    except Exception as exc:  # pragma: no cover - parser-specific
        raise RuntimeError(f"failed to parse {path}: {exc}") from exc
    if not isinstance(doc, dict) or not isinstance(doc.get("targets"), dict):
        raise RuntimeError(f"{path}: missing `targets:` mapping")
    return doc


def _cf_primary(targets_doc: Dict[str, Any]) -> str:
    """Return the manifest-declared CF primary, failing closed."""

    primary = track_primary(targets_doc, "cf")
    if primary is None:
        raise RuntimeError("targets.yaml: tracks.cf.primary is required")
    return primary


def _resolve_cf_target(targets_doc: Dict[str, Any], requested: Optional[str]) -> Dict[str, Any]:
    """Resolve and validate one CF target from the manifest."""

    primary = _cf_primary(targets_doc)
    names = [primary, *track_variants(targets_doc, "cf")]
    name = requested or primary
    if name not in names:
        raise RuntimeError(f"target {name!r} is not listed in tracks.cf")
    targets = targets_doc.get("targets") or {}
    record = targets.get(name)
    if not isinstance(record, dict):
        raise RuntimeError(f"target {name!r} is missing from targets.yaml")
    status = record.get("status")
    if status not in {"primary", "scaffolded"}:
        raise RuntimeError(f"CF target {name!r} has non-generating status {status!r}")
    if record.get("driver") != "macos_excel":
        raise RuntimeError(f"CF target {name!r} must use the macos_excel driver")
    if platform.system() not in (record.get("runs_on") or []):
        raise RuntimeError(f"CF target {name!r} cannot run on {platform.system()} (runs_on={record.get('runs_on')!r})")
    locale = record.get("locale")
    if not isinstance(locale, str) or not locale:
        raise RuntimeError(f"CF target {name!r} is missing a locale")
    return {"_name": name, **record}


def _cf_golden_dir(target: Dict[str, Any]) -> Path:
    """Return the CF output directory for a target."""

    return target_root(REPO_ROOT, target["_name"], target) / "golden_cf"


def _ensure_darwin() -> None:
    if platform.system() != "Darwin":
        raise RuntimeError(
            "cf_oracle_gen is macOS-only (xlwings drives Excel.app). Current platform: " + platform.system()
        )


def _excel_app():
    """The running Excel, attached, or a new one when none runs. Returns ``(app, owned)``: only an owned instance is
    quit afterwards, and a second instance beside a running one is never started (it would be sandbox-blocked)."""
    import xlwings as xw  # type: ignore

    if xw.apps:
        return xw.apps.active, False
    return xw.App(visible=False, add_book=False), True


def _release_excel(app, owned: bool) -> None:
    if not owned:
        return
    try:
        app.quit()
    except Exception:
        pass


def _assert_m365_or_abort() -> Dict[str, str]:
    """Aborts when the attached Excel install is not Microsoft 365.

    cf_oracle_gen does not go through the OracleDriver abstraction (it
    uses xlwings directly), so the M365 sentinel is open-coded here.
    Mirrors :meth:`OracleDriver.assert_m365_or_abort` in
    ``tools/oracle/drivers/base.py`` -- see that method for the full
    rationale (win-2019 archive incident).

    Raises:
        RuntimeError: when Excel returns ``#NAME?`` for ARRAYTOTEXT.
    """

    try:
        from tools.oracle.drivers._locale import detect_locale_from_app
        from tools.oracle.drivers.excel_alerts import alerts_off
    except ImportError:  # direct `python tools/oracle/cf_oracle_gen.py`
        from drivers._locale import detect_locale_from_app  # type: ignore
        from drivers.excel_alerts import alerts_off  # type: ignore

    app, owned = _excel_app()
    try:
        with alerts_off(app):
            _sentinel_wb = app.books.add()
            try:
                _sht = _sentinel_wb.sheets[0]
                try:
                    _sht.range("A1").formula2 = "=ARRAYTOTEXT(1)"
                except Exception:
                    _sht.range("A1").formula = "=ARRAYTOTEXT(1)"
                app.calculate()
                _v = _sht.range("A1").value
                if isinstance(_v, str) and _v == "#NAME?":
                    raise RuntimeError(
                        "Excel does not recognise ARRAYTOTEXT — this Excel "
                        "install is pre-M365 (Office 2019 or earlier). "
                        "Formulon's oracle requires Microsoft 365. "
                        "See CONTRIBUTING.md."
                    )
                if _v != "1":
                    raise RuntimeError(
                        "Microsoft 365 sentinel ARRAYTOTEXT(1) returned an unexpected "
                        f"value: {_v!r}; refusing an unverified CF capture."
                    )
                version = ""
                try:
                    version = str(app.version).strip() if app.version else ""
                except Exception:
                    pass
                if not version:
                    try:
                        api = app.api
                        raw_version = api.version() if callable(api.version) else api.version
                        raw_build = api.build() if callable(api.build) else api.build
                        version = str(raw_version).strip()
                        if raw_build and str(raw_build) not in version:
                            version = f"{version} (Build {raw_build})"
                    except Exception:
                        pass
                if not version:
                    raise RuntimeError("could not read the Excel version; refusing an unproven CF capture")
                locale = detect_locale_from_app(app) or ""
                return {"excel_version": f"Microsoft Excel for Mac {version}", "excel_locale": locale}
            finally:
                try:
                    _sentinel_wb.close()
                except Exception:
                    pass
    finally:
        _release_excel(app, owned)


def _addr(row: int, col: int) -> str:
    """Returns A1-style address from 0-based row/col."""
    name = ""
    c = col + 1
    while c > 0:
        c, r = divmod(c - 1, 26)
        name = chr(ord("A") + r) + name
    return f"{name}{row + 1}"


def _hex_for_dxf_id(idx: int) -> Tuple[int, int, int]:
    """Deterministic RGB fingerprint for ``dxf_id``.

    The three channels are derived via prime multipliers so that adjacent
    ids occupy distant points in colour space and the inverse mapping
    (captured colour -> dxf_id) stays unambiguous within +/- 2 channel
    tolerance.
    """
    r = (idx * 53 + 17) & 0xFF
    g = (idx * 89 + 41) & 0xFF
    b = (idx * 137 + 67) & 0xFF
    return (r, g, b)


def _hex6(rgb: Tuple[int, int, int]) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _same_color(actual: List[int], expected: Tuple[int, int, int]) -> bool:
    return len(actual) >= 3 and all(int(actual[i]) == expected[i] for i in range(3))


_X14_CF_EXT_URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
_X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
_X14_CFVO_TYPES = {"Number": "num", "Percent": "percent", "Percentile": "percentile", "Formula": "formula"}


def _x14_icon_set_xml(rule: Dict[str, Any]) -> str:
    """One `<x14:conditionalFormatting>` for an icon-set rule, in the shape Excel saves an x14-only set: the
    floor cfvo (percent 0) first, every cfvo value as an `xm:f` formula, gte="0" only where it is off."""
    attrs = f' iconSet="{rule["name"]}"'
    if not rule["show_value"]:
        attrs += ' showValue="0"'
    if not rule["percent"]:
        attrs += ' percent="0"'
    if rule["reverse"]:
        attrs += ' reverse="1"'
    cfvos = '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>'
    for t in rule["thresholds"]:
        gte = "" if t.get("gte", True) else ' gte="0"'
        value = _xml_escape(str(t["value"]))
        cfvos += f'<x14:cfvo type="{_X14_CFVO_TYPES[t["type"]]}"{gte}><xm:f>{value}</xm:f></x14:cfvo>'
    rule_id = "{00000000-0000-4000-8000-%012d}" % rule["priority"]
    return (
        f'<x14:conditionalFormatting xmlns:xm="{_XM_NS}">'
        f'<x14:cfRule type="iconSet" priority="{rule["priority"]}" id="{rule_id}">'
        f"<x14:iconSet{attrs}>{cfvos}</x14:iconSet></x14:cfRule>"
        f"<xm:sqref>{rule['sqref']}</xm:sqref></x14:conditionalFormatting>"
    )


def _inject_x14_rules(path: Path, rules: List[Dict[str, Any]]) -> None:
    """Appends the x14 conditional-format extension holding `rules` to the saved workbook's only sheet."""
    sheet_part = "xl/worksheets/sheet1.xml"
    with zipfile.ZipFile(path) as src:
        entries = [(info, src.read(info.filename)) for info in src.infolist()]
    ext = (
        f'<extLst><ext uri="{_X14_CF_EXT_URI}" xmlns:x14="{_X14_NS}"><x14:conditionalFormattings>'
        + "".join(_x14_icon_set_xml(r) for r in rules)
        + "</x14:conditionalFormattings></ext></extLst>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for info, data in entries:
            if info.filename == sheet_part:
                xml = data.decode("utf-8")
                if "<extLst>" in xml or xml.count("</worksheet>") != 1:
                    raise RuntimeError(f"unexpected {sheet_part} shape; cannot add the x14 extension")
                data = xml.replace("</worksheet>", ext + "</worksheet>").encode("utf-8")
            dst.writestr(info, data)


def _x14_icon_set_names_saved(xlsx: Path) -> List[str]:
    """Icon-set names in the x14 extension of the workbook Excel saved."""
    import re

    with zipfile.ZipFile(xlsx) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    return re.findall(r'<x14:iconSet[^>]*\siconSet="([^"]+)"', xml)


def _build_workbook(case: Dict[str, Any], path: Path) -> List[Dict[str, Any]]:
    """Builds the .xlsx for a single case and returns rule descriptors.

    A descriptor records the inputs the capture stage needs to match a
    cell's resolved fill against an originating rule. Each descriptor
    carries the originating rule's ``priority`` and ``type``; for
    ``CellIs`` rules it also carries the deterministic dxf fingerprint
    colour (so the captured fill can be reverse-mapped to the rule's
    declared ``dxf_id``).
    """
    import openpyxl
    from openpyxl.formatting.rule import (
        CellIsRule,
        ColorScaleRule,
        DataBarRule,
        IconSetRule,
        Rule,
    )
    from openpyxl.styles import PatternFill
    from openpyxl.styles.differential import DifferentialStyle

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    for entry in case["sheet"]:
        addr = _addr(entry["row"], entry["col"])
        kind = entry["kind"]
        v = entry.get("value")
        if kind == "number":
            ws[addr] = float(v)
        elif kind == "bool":
            ws[addr] = bool(v)
        elif kind == "text":
            ws[addr] = str(v)
        elif kind == "blank":
            pass
        elif kind == "error":
            triggers = {
                "#DIV/0!": "=1/0",
                "#NAME?": "=NONEXISTENT_FUNC()",
                "#VALUE!": '=VALUE("x")',
                "#NUM!": "=SQRT(-1)",
                "#N/A": "=NA()",
                "#REF!": "=OFFSET(A1,-1,-1)",
            }
            ws[addr] = triggers.get(v or "#VALUE!", '=VALUE("x")')
        else:
            raise NotImplementedError(f"sheet cell kind not supported: {kind}")

    descriptors: List[Dict[str, Any]] = []
    x14_rules: List[Dict[str, Any]] = []
    for block in case["cf_blocks"]:
        sqref_str = " ".join(
            f"{_addr(r['first_row'], r['first_col'])}:{_addr(r['last_row'], r['last_col'])}" for r in block["sqref"]
        )
        sqref_blocks = [
            {
                "first_row": int(r["first_row"]),
                "first_col": int(r["first_col"]),
                "last_row": int(r["last_row"]),
                "last_col": int(r["last_col"]),
            }
            for r in block["sqref"]
        ]
        for rule_idx, rule in enumerate(block["rules"]):
            rtype = rule["type"]
            priority = int(rule["priority"])
            if rtype == "CellIs":
                op_map = {
                    "LessThan": "lessThan",
                    "LessThanOrEqual": "lessThanOrEqual",
                    "Equal": "equal",
                    "NotEqual": "notEqual",
                    "GreaterThan": "greaterThan",
                    "GreaterThanOrEqual": "greaterThanOrEqual",
                    "Between": "between",
                    "NotBetween": "notBetween",
                }
                op = op_map[rule["operator"]]
                dxf_id = int(rule.get("dxf_id", rule_idx))
                fingerprint = _hex_for_dxf_id(dxf_id)
                fill_hex = "FF" + _hex6(fingerprint)
                fill = PatternFill(
                    start_color=fill_hex,
                    end_color=fill_hex,
                    fill_type="solid",
                )
                dxf = DifferentialStyle(fill=fill)
                formulas = [rule["formula1"]]
                if "formula2" in rule:
                    formulas.append(rule["formula2"])
                cir = CellIsRule(operator=op, formula=formulas, stopIfTrue=False)
                cir.dxf = dxf
                cir.priority = priority
                ws.conditional_formatting.add(sqref_str, cir)
                descriptors.append(
                    {
                        "type": rtype,
                        "priority": priority,
                        "sqref": sqref_blocks,
                        "dxf_id": dxf_id,
                        "dxf_fingerprint": fingerprint,
                    }
                )
            elif rtype in (
                "Top10",
                "AboveAverage",
                "ContainsText",
                "BeginsWith",
                "EndsWith",
                "NotContainsText",
                "ContainsBlanks",
                "NotContainsBlanks",
                "ContainsErrors",
                "NotContainsErrors",
                "DuplicateValues",
                "UniqueValues",
                "Expression",
            ):
                # All of these are DifferentialFormat-bearing rules;
                # the capture path uses the same dxf-fingerprint reverse
                # mapping as `CellIs`. Only the openpyxl `Rule` payload
                # differs across families (ranking, text-match, predicate,
                # set-cardinality, free-form expression).
                dxf_id = int(rule.get("dxf_id", rule_idx))
                fingerprint = _hex_for_dxf_id(dxf_id)
                fill_hex = "FF" + _hex6(fingerprint)
                fill = PatternFill(
                    start_color=fill_hex,
                    end_color=fill_hex,
                    fill_type="solid",
                )
                dxf = DifferentialStyle(fill=fill)
                if rtype == "Top10":
                    rank = int(rule.get("rank", 10))
                    percent = bool(rule.get("percent", False))
                    bottom = bool(rule.get("bottom", False))
                    opx_rule = Rule(
                        type="top10",
                        rank=rank,
                        percent=percent,
                        bottom=bottom,
                        dxf=dxf,
                        priority=priority,
                        stopIfTrue=False,
                    )
                elif rtype == "AboveAverage":
                    above_average = bool(rule.get("above_average", True))
                    equal_average = bool(rule.get("equal_average", False))
                    std_dev = rule.get("std_dev")
                    rule_kwargs: Dict[str, Any] = {
                        "type": "aboveAverage",
                        "aboveAverage": above_average,
                        "equalAverage": equal_average,
                        "dxf": dxf,
                        "priority": priority,
                        "stopIfTrue": False,
                    }
                    if std_dev is not None:
                        rule_kwargs["stdDev"] = int(std_dev)
                    opx_rule = Rule(**rule_kwargs)
                elif rtype in (
                    "ContainsText",
                    "BeginsWith",
                    "EndsWith",
                    "NotContainsText",
                ):
                    # Text-rule family. Excel formats by the stored formula; `text` is only the
                    # dialog operand. A stated `formula1` is written verbatim; otherwise the
                    # formula Excel would write for `text` is synthesised, since openpyxl will
                    # not supply one. The `text` attribute is written only when stated ("" too).
                    has_text = "text" in rule
                    text = rule.get("text")
                    formula1 = rule.get("formula1")
                    if formula1 is None and not text:
                        raise ValueError(f"{rtype} rule requires a non-empty `text` or a `formula1`")
                    first_sqref = block["sqref"][0]
                    anchor = _addr(first_sqref["first_row"], first_sqref["first_col"])
                    text_escaped = (text or "").replace('"', '""')
                    if rtype == "ContainsText":
                        op_str = "containsText"
                        type_str = "containsText"
                        formula = [f'NOT(ISERROR(SEARCH("{text_escaped}",{anchor})))']
                    elif rtype == "BeginsWith":
                        op_str = "beginsWith"
                        type_str = "beginsWith"
                        formula = [f'LEFT({anchor},{len(text or "")})="{text_escaped}"']
                    elif rtype == "EndsWith":
                        op_str = "endsWith"
                        type_str = "endsWith"
                        formula = [f'RIGHT({anchor},{len(text or "")})="{text_escaped}"']
                    else:  # NotContainsText
                        op_str = "notContains"
                        type_str = "notContainsText"
                        formula = [f'ISERROR(SEARCH("{text_escaped}",{anchor}))']
                    if formula1 is not None:
                        formula = [formula1]
                    text_kwargs: Dict[str, Any] = {"text": text} if has_text else {}
                    opx_rule = Rule(
                        type=type_str,
                        operator=op_str,
                        formula=formula,
                        dxf=dxf,
                        priority=priority,
                        stopIfTrue=False,
                        **text_kwargs,
                    )
                elif rtype in (
                    "ContainsBlanks",
                    "NotContainsBlanks",
                    "ContainsErrors",
                    "NotContainsErrors",
                ):
                    # Blanks/Errors predicates. Excel emits a synthesised
                    # formula at write time; openpyxl wants one too.
                    first_sqref = block["sqref"][0]
                    anchor = _addr(first_sqref["first_row"], first_sqref["first_col"])
                    if rtype == "ContainsBlanks":
                        type_str = "containsBlanks"
                        formula = [f"LEN(TRIM({anchor}))=0"]
                    elif rtype == "NotContainsBlanks":
                        type_str = "notContainsBlanks"
                        formula = [f"LEN(TRIM({anchor}))>0"]
                    elif rtype == "ContainsErrors":
                        type_str = "containsErrors"
                        formula = [f"ISERROR({anchor})"]
                    else:  # NotContainsErrors
                        type_str = "notContainsErrors"
                        formula = [f"NOT(ISERROR({anchor}))"]
                    opx_rule = Rule(
                        type=type_str,
                        formula=formula,
                        dxf=dxf,
                        priority=priority,
                        stopIfTrue=False,
                    )
                elif rtype in ("DuplicateValues", "UniqueValues"):
                    type_str = "duplicateValues" if rtype == "DuplicateValues" else "uniqueValues"
                    opx_rule = Rule(
                        type=type_str,
                        dxf=dxf,
                        priority=priority,
                        stopIfTrue=False,
                    )
                else:  # Expression
                    formula1 = rule.get("formula1")
                    if not formula1:
                        raise ValueError("Expression rule requires `formula1`")
                    opx_rule = Rule(
                        type="expression",
                        formula=[formula1],
                        dxf=dxf,
                        priority=priority,
                        stopIfTrue=False,
                    )
                ws.conditional_formatting.add(sqref_str, opx_rule)
                descriptors.append(
                    {
                        "type": rtype,
                        "priority": priority,
                        "sqref": sqref_blocks,
                        "dxf_id": dxf_id,
                        "dxf_fingerprint": fingerprint,
                    }
                )
            elif rtype == "ColorScale":
                spec = rule["color_scale"]
                thresholds = spec["thresholds"]
                colors = spec["colors"]
                type_map = {
                    "Min": "min",
                    "Max": "max",
                    "Number": "num",
                    "Percent": "percent",
                    "Percentile": "percentile",
                    "Formula": "formula",
                }
                ths_types = [type_map[t["type"]] for t in thresholds]
                ths_vals: List[Optional[Any]] = [t.get("value") for t in thresholds]
                colors_hex = [f"FF{c['r']:02X}{c['g']:02X}{c['b']:02X}" for c in colors]
                if len(thresholds) == 3:
                    csr = ColorScaleRule(
                        start_type=ths_types[0],
                        start_value=ths_vals[0],
                        start_color=colors_hex[0],
                        mid_type=ths_types[1],
                        mid_value=ths_vals[1],
                        mid_color=colors_hex[1],
                        end_type=ths_types[2],
                        end_value=ths_vals[2],
                        end_color=colors_hex[2],
                    )
                elif len(thresholds) == 2:
                    csr = ColorScaleRule(
                        start_type=ths_types[0],
                        start_value=ths_vals[0],
                        start_color=colors_hex[0],
                        end_type=ths_types[1],
                        end_value=ths_vals[1],
                        end_color=colors_hex[1],
                    )
                else:
                    raise NotImplementedError(f"ColorScale with {len(thresholds)} stops not supported")
                csr.priority = priority
                ws.conditional_formatting.add(sqref_str, csr)
                descriptors.append(
                    {
                        "type": rtype,
                        "priority": priority,
                        "sqref": sqref_blocks,
                    }
                )
            elif rtype == "DataBar":
                # DataBar metadata: explicit num/min/max thresholds plus
                # a bar fill colour. Excel does not surface the rendered
                # bar length; the generator computes per-cell results
                # below from the documented Microsoft VBA semantics
                # (see module docstring).
                spec = rule["data_bar"]
                min_t = spec["min"]
                max_t = spec["max"]
                fill_color = spec["fill"]
                show_value = bool(spec.get("show_value", True))
                min_length_pct = int(spec.get("min_length_pct", 0))
                max_length_pct = int(spec.get("max_length_pct", 100))
                type_map = {
                    "Min": "min",
                    "Max": "max",
                    "Number": "num",
                    "Percent": "percent",
                    "Percentile": "percentile",
                    "Formula": "formula",
                }
                fill_hex = f"FF{fill_color['r']:02X}{fill_color['g']:02X}{fill_color['b']:02X}"
                dbr = DataBarRule(
                    start_type=type_map[min_t["type"]],
                    start_value=min_t.get("value"),
                    end_type=type_map[max_t["type"]],
                    end_value=max_t.get("value"),
                    color=fill_hex,
                    showValue=show_value,
                    minLength=min_length_pct,
                    maxLength=max_length_pct,
                )
                dbr.priority = priority
                ws.conditional_formatting.add(sqref_str, dbr)
                descriptors.append(
                    {
                        "type": rtype,
                        "priority": priority,
                        "sqref": sqref_blocks,
                        "data_bar": {
                            "min_type": min_t["type"],
                            "min_value": min_t.get("value"),
                            "max_type": max_t["type"],
                            "max_value": max_t.get("value"),
                            "fill": dict(fill_color),
                            "min_length_pct": min_length_pct,
                            "max_length_pct": max_length_pct,
                        },
                    }
                )
            elif rtype == "IconSet":
                # IconSet metadata: N-1 thresholds for an N-icon set,
                # an icon-set name (Formulon enum, mapped to OOXML on
                # write), an optional `reverse` flag. Per-cell icon
                # bucket is computed below from the documented VBA
                # semantics (Excel does not expose the bucket).
                spec = rule["icon_set"]
                set_name_formulon = spec["name"]
                ooxml_name = _ICON_SET_FORMULON_TO_OOXML.get(set_name_formulon)
                if ooxml_name is None:
                    raise ValueError(
                        f"unknown IconSet name {set_name_formulon!r}; "
                        f"expected one of {sorted(_ICON_SET_FORMULON_TO_OOXML)}"
                    )
                threshold_specs = spec["thresholds"]
                reverse = bool(spec.get("reverse", False))
                show_value = bool(spec.get("show_value", True))
                percent_attr = bool(spec.get("percent", True))
                x14_only = ooxml_name in _X14_ONLY_ICON_SETS
                if x14_only:
                    # Authored as Excel saves these sets: x14 only, no legacy twin.
                    x14_rules.append(
                        {
                            "name": ooxml_name,
                            "priority": priority,
                            "sqref": sqref_str,
                            "thresholds": threshold_specs,
                            "reverse": reverse,
                            "show_value": show_value,
                            "percent": percent_attr,
                        }
                    )
                else:
                    # IconSetRule's `values` parameter only allows one type
                    # for all CFVOs; the smoke cases use uniform-type
                    # thresholds (all `Percent` or all `Number`), which is
                    # the common Excel-emitted shape.
                    threshold_types = {t["type"] for t in threshold_specs}
                    if len(threshold_types) != 1:
                        raise ValueError(
                            f"IconSet rule requires uniform threshold types (got {sorted(threshold_types)})"
                        )
                    type_str_map = {
                        "Number": "num",
                        "Percent": "percent",
                        "Percentile": "percentile",
                        "Formula": "formula",
                    }
                    pyx_type = type_str_map[threshold_specs[0]["type"]]
                    pyx_values = [float(t["value"]) for t in threshold_specs]
                    isr = IconSetRule(
                        icon_style=ooxml_name,
                        type=pyx_type,
                        values=pyx_values,
                        showValue=show_value,
                        percent=percent_attr,
                        reverse=reverse,
                    )
                    isr.priority = priority
                    ws.conditional_formatting.add(sqref_str, isr)
                descriptors.append(
                    {
                        "type": rtype,
                        "priority": priority,
                        "sqref": sqref_blocks,
                        "x14_only": x14_only,
                        "icon_set": {
                            "name_formulon": set_name_formulon,
                            "name_ooxml": ooxml_name,
                            "thresholds": [
                                {
                                    "type": t["type"],
                                    "value": t["value"],
                                    "gte": bool(t.get("gte", True)),
                                }
                                for t in threshold_specs
                            ],
                            "reverse": reverse,
                            "percent": percent_attr,
                        },
                    }
                )
            else:
                raise NotImplementedError(f"CF rule type not yet supported by oracle gen: {rtype}")

    wb.save(path)
    if x14_rules:
        _inject_x14_rules(path, x14_rules)
    return descriptors


def _resolve_color_list(value: Any) -> Optional[List[int]]:
    """Resolves an appscript-color reference to ``[r, g, b]`` or returns
    ``None`` if the reference cannot be coerced.
    """
    if value is None:
        return None
    if callable(value):
        try:
            value = value()
        except Exception:
            return None
    if isinstance(value, list) and len(value) >= 3:
        try:
            return [int(value[0]), int(value[1]), int(value[2])]
        except (TypeError, ValueError):
            return None
    return None


def _resolve_pattern(value: Any) -> Optional[str]:
    if value is None:
        return None
    if callable(value):
        try:
            value = value()
        except Exception:
            return None
    return str(value)


def _classify_cell(cell, row: int, col: int, descriptors: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Reads ``DisplayFormat.Interior`` for ``cell`` and emits one or
    more ``CFMatch``-shaped dicts.

    Logic:
      1. If pattern is ``pattern_none`` -> no CF rule fired -> return [].
      2. Walk descriptors in priority order. A ``CellIs`` descriptor whose
         declared sqref covers ``(row, col)`` and whose dxf fingerprint
         matches the captured colour exactly emits
         a ``DifferentialFormat`` match and short-circuits — the dxf
         path is exclusive.
      3. Otherwise, the first ``ColorScale`` descriptor whose sqref
         covers the cell emits a ``ColorScale`` match with the captured
         colour. Multiple overlapping ColorScale rules are not handled;
         this matches the smoke suite's authoring rule.
    """
    try:
        interior = cell.api.display_format.interior_object
    except Exception:
        return []

    pattern = _resolve_pattern(interior.pattern)
    if pattern is None or pattern.endswith("pattern_none"):
        return []

    color_list = _resolve_color_list(interior.color)
    if color_list is None:
        return []

    sorted_descriptors = sorted(descriptors, key=lambda d: d["priority"])
    for desc in sorted_descriptors:
        if not _cell_in_block(row, col, desc["sqref"]):
            continue
        if "dxf_fingerprint" in desc:
            # All DifferentialFormat-bearing rule types share the same
            # capture: if the cell's resolved fill matches the rule's
            # dxf fingerprint, the rule fired and we emit a single
            # DifferentialFormat match referencing the declared dxf_id.
            if _same_color(color_list, desc["dxf_fingerprint"]):
                return [
                    {
                        "kind": "DifferentialFormat",
                        "priority": desc["priority"],
                        "dxf_id": desc["dxf_id"],
                    }
                ]
        elif desc["type"] == "ColorScale":
            return [
                {
                    "kind": "ColorScale",
                    "priority": desc["priority"],
                    "color": {
                        "r": int(color_list[0]),
                        "g": int(color_list[1]),
                        "b": int(color_list[2]),
                        "a": 255,
                    },
                }
            ]
    return []


def _capture_via_excel(xlsx: Path, case: Dict[str, Any], descriptors: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Opens ``xlsx`` in a hidden Excel.app, recalculates, then walks
    every cell in ``case['range']`` and decodes the resolved
    ``DisplayFormat`` against ``descriptors``.
    """
    try:
        from tools.oracle.drivers.excel_alerts import alerts_off
    except ImportError:  # direct `python tools/oracle/cf_oracle_gen.py`
        from drivers.excel_alerts import alerts_off  # type: ignore

    rng_spec = case["range"]
    r1 = int(rng_spec["first_row"])
    c1 = int(rng_spec["first_col"])
    r2 = int(rng_spec["last_row"])
    c2 = int(rng_spec["last_col"])

    # DataBar / IconSet matches are computed independently because
    # Excel does not surface bar length or icon bucket through
    # DisplayFormat. Compute them up front so the per-cell merge below
    # can fold them in alongside whatever Excel renders for the
    # DifferentialFormat / ColorScale rules in the same sqref.
    visual_matches = _compute_visual_matches(case, descriptors)

    app, owned = _excel_app()
    try:
        with alerts_off(app):
            wb = app.books.open(str(xlsx))
            # The calculation mode reads as missing while no workbook is open, so it is saved once this one is.
            calculation = app.calculation
            screen_updating = app.screen_updating
            app.calculation = "manual"
            app.screen_updating = False
            try:
                app.calculate()
                x14_names = sorted({d["icon_set"]["name_ooxml"] for d in descriptors if d.get("x14_only")})
                if x14_names:
                    # Excel reads an x14 set it does not take as a legacy default; its own save must keep the name.
                    resaved = xlsx.with_name(f"{xlsx.stem}_excel.xlsx")
                    wb.save(str(resaved))
                    kept = _x14_icon_set_names_saved(resaved)
                    missing = [name for name in x14_names if name not in kept]
                    if missing:
                        raise RuntimeError(f"{case['id']}: Excel's save dropped x14 icon set(s) {missing}")
                sht = wb.sheets[0]
                cells: List[Dict[str, Any]] = []
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        addr = _addr(r, c)
                        cell = sht.range(addr)
                        matches = _classify_cell(cell, r, c, descriptors)
                        matches.extend(visual_matches.get((r, c), []))
                        if matches:
                            # Sort priority-ascending so the on-disk order is
                            # stable across regenerations and matches the
                            # priority-ordered list the C++ evaluator emits.
                            matches.sort(key=lambda m: int(m["priority"]))
                            cells.append({"row": r, "col": c, "matches": matches})
                return cells
            finally:
                try:
                    app.calculation = calculation
                    app.screen_updating = screen_updating
                except Exception:
                    pass
                try:
                    wb.close()
                except Exception:
                    pass
    finally:
        _release_excel(app, owned)


def _process_suite(case_path: Path, golden_path: Path) -> int:
    doc = json.loads(case_path.read_text(encoding="utf-8"))
    out_cases: List[Dict[str, Any]] = []
    CONTAINER_DIR.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="formulon-cf-oracle-", dir=CONTAINER_DIR) as tmp:
        tmpdir = Path(tmp)
        for case in doc["cases"]:
            xlsx = tmpdir / f"{case['id']}.xlsx"
            descriptors = _build_workbook(case, xlsx)
            cells = _capture_via_excel(xlsx, case, descriptors)
            out_cases.append({"id": case["id"], "cells": cells})

    out_doc = {
        "name": doc["name"],
        "description": ("Excel-actual golden captured by tools/oracle/cf_oracle_gen.py (macOS + Excel 365, ja-JP)."),
        "cases": out_cases,
    }
    golden_path.parent.mkdir(parents=True, exist_ok=True)
    golden_path.write_text(
        json.dumps(out_doc, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return len(out_cases)


def _write_provenance(
    golden_dir: Path,
    *,
    target: Dict[str, Any],
    product: str,
    locale: str,
    capture_id: str,
    generated_at: str,
    required_suites: List[str],
    captured_suites: List[str],
    suite_counts: Dict[str, int],
) -> None:
    """Write the capture manifest beside the CF goldens.

    A CF golden has no workbook environment block of its own, so this marker
    is the evidence boundary for product, locale, suite completeness, and
    content identity.  It is written only by a run that captured every
    required suite: a partial ``--suite`` run leaves the marker as it is.
    """

    inventory = []
    for suite in sorted(captured_suites):
        golden = golden_dir / f"{suite}.golden.json"
        inventory.append(
            {
                "suite": suite,
                "case_count": suite_counts[suite],
                "sha256": hashlib.sha256(golden.read_bytes()).hexdigest(),
                "capture_id": capture_id,
            }
        )
    complete = sorted(required_suites) == sorted(captured_suites)
    provenance = {
        "track": "cf",
        "target": target["_name"],
        "status": target["status"],
        "classification": "active" if complete else "scaffolded",
        "verified": complete,
        "active_ctest": complete,
        "locale": locale,
        "product": product,
        "m365_sentinel": _M365_SENTINEL,
        "capture_id": capture_id,
        "generated_at": generated_at,
        "required_suites": sorted(required_suites),
        "captured_suites": sorted(captured_suites),
        "case_count": sum(item["case_count"] for item in inventory),
        "all_suites_same_capture": True,
        "suite_inventory": inventory,
        "model_derived": _MODEL_DERIVED,
        "reason": "CF goldens captured by the manifest-selected Mac Excel 365 target.",
        "source": "tools/oracle/cf_oracle_gen.py",
    }
    golden_dir.mkdir(parents=True, exist_ok=True)
    (golden_dir / "PROVENANCE.json").write_text(
        json.dumps(provenance, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )


# Golden fields computed by cf_visual_semantics rather than read from Excel.
_MODEL_DERIVED = {
    "fields": ["bar_length_pct", "bar_axis_position_pct"],
    "check": "model-derived, cross-checked against PDF bar widths at 1-pt resolution",
}


def main() -> int:
    try:
        _ensure_darwin()
    except RuntimeError as exc:
        print(f"cf-oracle-gen: {exc}", file=sys.stderr)
        return 2

    try:
        import openpyxl  # noqa: F401
        import xlwings  # noqa: F401
    except ImportError as exc:
        print(
            f"[cf-oracle-gen] missing dependency: {exc}; run `make oracle-setup`",
            file=sys.stderr,
        )
        return 2

    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--target",
        default=None,
        metavar="NAME",
        help="CF target from tools/oracle/targets.yaml (defaults to tracks.cf.primary).",
    )
    parser.add_argument(
        "--targets-file",
        type=Path,
        default=DEFAULT_TARGETS_FILE,
        help=f"target manifest (default: {DEFAULT_TARGETS_FILE})",
    )
    parser.add_argument(
        "--suite",
        action="append",
        default=None,
        help="suite name (without `.case.json` suffix); repeat for several",
    )
    parser.add_argument(
        "--cases-dir",
        type=Path,
        default=DEFAULT_CASES_DIR,
        help=f"directory of CF case JSON files (default: {DEFAULT_CASES_DIR})",
    )
    parser.add_argument(
        "--golden-dir",
        type=Path,
        default=None,
        help="directory to write golden JSON and PROVENANCE.json (defaults to the target output)",
    )
    args = parser.parse_args()

    try:
        targets_doc = _load_targets(args.targets_file)
        target = _resolve_cf_target(targets_doc, args.target)
    except RuntimeError as exc:
        print(f"cf-oracle-gen: {exc}", file=sys.stderr)
        return 2

    # M365 sentinel: refuse to run on Office 2019 / pre-M365. The two
    # OracleDriver-based gens enforce this via assert_m365_or_abort();
    # cf_oracle_gen uses xlwings directly so the check is open-coded.
    try:
        environment = _assert_m365_or_abort()
    except RuntimeError as exc:
        print(f"cf-oracle-gen: {exc}", file=sys.stderr)
        return 2

    declared_locale = target.get("locale")
    captured_locale = environment.get("excel_locale")
    if captured_locale and captured_locale != declared_locale:
        print(
            "cf-oracle-gen: target locale does not match Excel locale: "
            f"target={declared_locale!r}, Excel={captured_locale!r}",
            file=sys.stderr,
        )
        return 2

    cases_dir: Path = args.cases_dir
    golden_dir: Path = args.golden_dir or _cf_golden_dir(target)

    files = sorted(cases_dir.glob("*.case.json"))
    if args.suite:
        wanted = set(args.suite)
        files = [f for f in files if f.name.removesuffix(".case.json") in wanted]
    if not files:
        print(f"[cf-oracle-gen] no .case.json files under {cases_dir}", file=sys.stderr)
        return 0

    required_suites = sorted(path.name.removesuffix(".case.json") for path in cases_dir.glob("*.case.json"))
    captured_suites: List[str] = []
    suite_counts: Dict[str, int] = {}
    generated_at = utc_timestamp()
    capture_id = f"{target['_name']}:{environment['excel_version']}:{declared_locale}:{generated_at}"
    for case_path in files:
        suite = case_path.name.removesuffix(".case.json")
        golden_path = golden_dir / f"{suite}.golden.json"
        print(f"[cf-oracle-gen] {case_path.name} -> {golden_path.name}")
        suite_counts[suite] = _process_suite(case_path, golden_path)
        captured_suites.append(suite)
        print(f"[cf-oracle-gen]   wrote {golden_path}")

    # The manifest describes one capture of every suite; a partial run leaves it as it is (so a verified directory
    # is never rewritten as unverified) and the provenance check reports the suites it no longer describes.
    if sorted(captured_suites) != sorted(required_suites):
        missing = sorted(set(required_suites) - set(captured_suites))
        print(
            f"[cf-oracle-gen]   partial capture: {golden_dir / 'PROVENANCE.json'} left unchanged; "
            f"capture every suite in one run to refresh it (not captured: {', '.join(missing)})",
            file=sys.stderr,
        )
        return 0
    _write_provenance(
        golden_dir,
        target=target,
        product=environment["excel_version"],
        locale=captured_locale or str(declared_locale),
        capture_id=capture_id,
        generated_at=generated_at,
        required_suites=required_suites,
        captured_suites=captured_suites,
        suite_counts=suite_counts,
    )
    print(f"[cf-oracle-gen]   wrote {golden_dir / 'PROVENANCE.json'}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
