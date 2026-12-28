"""Localization: profile ids, the function catalog, name and formula localization, locale facts and text collation.

These are process-wide: each takes a profile id rather than a workbook. ``_workbook`` re-exports each name, so
``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass
from typing import Dict, List, Literal, Optional, Sequence, cast

from . import _structs as S
from ._c import LIB, _argument_message, _require_bool, _sint, _uint, fm_value_t_size
from ._enums import CollationStrength, FunctionAvailability, LocaleDateOrder, _enum
from ._locking import _lock_workbook_method
from ._marshal import _ArgScope, _check, _read_count, _read_cstr_out, _tristate_default
from ._scalar_inputs import value_input
from ._value_codec import _write_value_input
from ._value_records import Value

#: Excel profile id accepted by ``Workbook.set_profile_id``.
ProfileId = Literal[
    "mac-365-ja_JP",
    "win-365-ja_JP",
    "mac-365-en_US",
    "win-365-en_US",
    "mac-365-de_DE",
    "win-365-de_DE",
    "mac-365-fr_FR",
    "win-365-fr_FR",
    "mac-365-zh_CN",
    "win-365-zh_CN",
    "mac-365-ko_KR",
    "win-365-ko_KR",
    "mac-365-th_TH",
    "win-365-th_TH",
    "mac-365-es_ES",
    "win-365-es_ES",
    "mac-365-es_MX",
    "win-365-es_MX",
    "mac-365-pt_BR",
    "win-365-pt_BR",
    "mac-365-ru_RU",
    "win-365-ru_RU",
    "mac-365-zh_TW",
    "win-365-zh_TW",
    "mac-365-it_IT",
    "win-365-it_IT",
    "mac-365-nl_NL",
    "win-365-nl_NL",
]


@dataclass(frozen=True)
class CollationClasses:
    """Result of :func:`get_collation_classes`."""

    #: One class id per input value, dense from 0 in ascending sort order.
    class_ids: List[int]
    #: The number of distinct classes.
    class_count: int


@dataclass(frozen=True)
class FunctionMetadata:
    """Catalog metadata for a single Formulon function."""

    #: The canonical function name.
    name: str
    #: The minimum number of arguments written at entry.
    min_arity: int
    #: The maximum number of arguments written at entry; ``None`` for an open argument list.
    max_arity: Optional[int]
    #: How far the engine implements the function: a real implementation, host-bound, or an intentionally unavailable
    #: fixed-error stub.
    availability: FunctionAvailability
    #: The signature template; ``None`` until a host metadata document fills it in.
    signature: Optional[str]
    #: The human-readable description; ``None`` until a host metadata document fills it in.
    description: Optional[str]


@dataclass(frozen=True)
class LocaleErrorName:
    """One error value's spelling under a profile."""

    #: The canonical (en-invariant) error text.
    canonical: str
    #: The profile's Excel spelling of the error.
    localized: str
    #: ``False`` when the localized spelling is assumed rather than captured from Excel.
    measured: bool


@dataclass(frozen=True)
class LocaleFacts:
    """Scalar locale facts of one :data:`ProfileId`.

    Every scalar field is captured in each Mac locale, so ``measured`` covers them all; only ``error_names``
    carries per-entry flags.
    """

    #: The decimal separator.
    decimal_separator: str
    #: The digit group (thousands) separator.
    group_separator: str
    #: The separator between function arguments in formulas.
    list_separator: str
    #: The separator between columns in an array constant.
    array_column_separator: str
    #: The separator between rows in an array constant.
    array_row_separator: str
    #: The spelling of the logical value TRUE.
    true_name: str
    #: The spelling of the logical value FALSE.
    false_name: str
    #: The order of year, month and day in short dates, a ``LocaleDateOrder`` value.
    date_order: LocaleDateOrder
    #: The currency symbol.
    currency_symbol: str
    #: ``True`` when the currency symbol follows the number.
    currency_suffix: bool
    #: ``True`` when one space separates the currency symbol and the number.
    currency_space: bool
    #: The number of decimal places the currency format shows by default.
    currency_default_decimals: int
    #: ``True`` for an Excel-backed profile (every mac profile and win-365-ja_JP); ``False`` for an estimated one.
    measured: bool
    #: ``True`` when the text collation of the profile was captured from Excel (every mac profile); ``False`` for the
    #: estimated win profiles, including win-365-ja_JP, whose ``measured`` is ``True`` for the other facts.
    collation_measured: bool
    #: The spelling of each error value under the profile, indexed by error-code ordinal.
    error_names: List[LocaleErrorName]


# -- Function catalog and locale (process-wide) -----------------------------
@_lock_workbook_method
def get_function_metadata(name: str, profile_id: ProfileId) -> Optional[FunctionMetadata]:
    """Return metadata for ``name`` as the host of ``profile_id`` offers it, or ``None``.

    The metadata depends on the profile's host (Mac or Windows) and not on its
    locale: ``FILTERXML``, ``WEBSERVICE`` and ``ENCODEURL`` are absent for a
    ``mac-365-*`` profile.

    Args:
      name: canonical function name, matched case-insensitively.
      profile_id: the profile whose host is asked.

    Returns:
      The metadata, or ``None`` when ``name`` matches no function the host
      offers.

    Raises:
      InvalidArgumentError: when ``profile_id`` is not a documented profile.
    """
    with _ArgScope() as scope:
        name_ptr = scope.cstr(name, path="name")
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        present = scope.out_ptr()
        ptr = scope.struct(S.FUNCTION_METADATA)
        _check(LIB.fm_get_function_metadata(name_ptr, pid_ptr, present, ptr))
        if not LIB.read_u32(present):
            return None
        d = S.FUNCTION_METADATA.unpack(LIB, ptr)
        sig = LIB.read_optional_cstr(d["signature_template"])
        desc = LIB.read_optional_cstr(d["description"])
        # An unbounded variadic has no upper bound: expose it as None.
        max_arity = d["max_arity"] if d["has_max_arity"] else None
        return FunctionMetadata(
            name=LIB.read_cstr(d["canonical_name"]),
            min_arity=d["min_arity"],
            max_arity=max_arity,
            availability=_enum(FunctionAvailability, d["availability"]),
            signature=sig,
            description=desc,
        )


def _map_profile_text(fn_name: str, text: str, profile_id: str, *, text_path: str) -> str:
    """Call a ``(text, profile_id) -> text`` catalog entry point."""
    with _ArgScope() as scope:
        text_ptr = scope.cstr(text, path=text_path)
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        return _read_cstr_out(getattr(LIB, fn_name), text_ptr, pid_ptr)


def _notation_fields(*, r1c1: bool, base_row: Optional[int], base_col: Optional[int]) -> Dict[str, int]:
    """The fields of an ``fm_reference_notation_spec_t`` from the keyword arguments.

    Raises:
      TypeError: when ``r1c1`` is not a boolean, or only one of ``base_row`` and ``base_col`` is given.
    """
    if (base_row is None) != (base_col is None):
        raise TypeError(_argument_message("base_row and base_col", "must be given together"))
    return {
        "r1c1": _tristate_default(_require_bool(r1c1, "r1c1"), "r1c1"),
        "has_base": 0 if base_row is None else 1,
        "base_row": _uint(0 if base_row is None else base_row, "base_row", role="coordinate"),
        "base_col": _uint(0 if base_col is None else base_col, "base_col", role="coordinate"),
    }


def _map_formula_text(
    fn_name: str, formula: str, profile_id: str, *, r1c1: bool, base_row: Optional[int], base_col: Optional[int]
) -> str:
    """Call ``fm_localize_formula`` / ``fm_canonicalize_formula`` with the notation keyword arguments."""
    fields = _notation_fields(r1c1=r1c1, base_row=base_row, base_col=base_col)
    with _ArgScope() as scope:
        text_ptr = scope.cstr(formula, path="formula")
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        spec = scope.struct(S.REFERENCE_NOTATION_SPEC)
        S.REFERENCE_NOTATION_SPEC.pack(LIB, spec, fields)
        return _read_cstr_out(getattr(LIB, fn_name), text_ptr, pid_ptr, spec)


@_lock_workbook_method
def list_function_names(profile_id: ProfileId) -> List[str]:
    """Return the canonical names of every function the host of ``profile_id`` offers, sorted.

    Raises:
      InvalidArgumentError: when ``profile_id`` is not a documented profile.
    """
    with _ArgScope() as scope:
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        return [
            _read_cstr_out(LIB.fm_get_function_name_at, pid_ptr, _uint(index, "idx", role="position"))
            for index in range(_read_count(LIB.fm_get_function_count, pid_ptr))
        ]


@_lock_workbook_method
def localize_function_name(canonical_name: str, profile_id: ProfileId) -> str:
    """Return the display name of ``canonical_name`` under ``profile_id``.

    A function the profile's host lacks is an unknown name: it has no localized or canonical form.

    Raises:
      NotFoundError: when ``canonical_name`` is not a function the profile's host offers.
      InvalidArgumentError: when ``profile_id`` is not a documented profile.
    """
    return _map_profile_text("fm_localize_function_name", canonical_name, profile_id, text_path="canonical_name")


@_lock_workbook_method
def canonicalize_function_name(localized_name: str, profile_id: ProfileId) -> str:
    """Return the canonical English name for ``localized_name`` under ``profile_id``.

    A function the profile's host lacks is an unknown name: it has no localized or canonical form.

    Raises:
      NotFoundError: when ``localized_name`` matches no function under the profile.
      InvalidArgumentError: when ``profile_id`` is not a documented profile.
    """
    return _map_profile_text("fm_canonicalize_function_name", localized_name, profile_id, text_path="localized_name")


@_lock_workbook_method
def localize_defined_name(name: str, profile_id: ProfileId) -> str:
    """Return the spelling Excel's Name Manager shows for the stored defined name ``name`` under ``profile_id``.

    A known built-in drops ``_xlnm.`` and takes the locale spelling (``_xlnm.Print_Area`` is de
    ``Druckbereich``); a locale without its own spelling keeps the stored letters (en-US
    ``_xlnm.print_area`` is ``print_area``), and any other name is returned unchanged. The sheet
    qualifier is not included.

    Raises:
      InvalidArgumentError: when ``name`` is empty or ``profile_id`` is not a documented profile.
    """
    return _map_profile_text("fm_localize_defined_name", name, profile_id, text_path="name")


@_lock_workbook_method
def canonicalize_defined_name(localized_name: str, profile_id: ProfileId) -> str:
    """Return the spelling :meth:`Workbook.set_defined_name` stores for ``localized_name`` typed under ``profile_id``.

    Inverse of :func:`localize_defined_name` (de ``druckbereich`` is ``_xlnm.Print_Area``; en-US
    keeps the letter case typed). Any other name is returned unchanged.

    Raises:
      InvalidArgumentError: when ``localized_name`` is empty or ``profile_id`` is not a documented profile.
    """
    return _map_profile_text("fm_canonicalize_defined_name", localized_name, profile_id, text_path="localized_name")


@_lock_workbook_method
def localize_formula(
    formula: str,
    profile_id: ProfileId,
    *,
    r1c1: bool = False,
    base_row: Optional[int] = None,
    base_col: Optional[int] = None,
) -> str:
    """Rewrite stored (en-invariant) formula text into ``profile_id``'s spelling.

    Function names, list / array separators, decimal points, booleans,
    error names and built-in defined names (``_xlnm.Print_Area`` is de
    ``Druckbereich``) take the locale form; sheet qualifiers are requoted by
    the profile's display rule; strings, external qualifiers and
    structured-reference brackets are kept verbatim.

    With ``r1c1=True`` every reference is written in R1C1 with the profile's
    row / column letters and brackets (de ``Z(-1)S(1)``), relative references
    measured from ``base_row`` / ``base_col``, which are given together or not
    at all.

    Raises:
      FormulaSyntaxError: when ``formula`` does not parse, or with
        ``StatusCode.PARSER_INVALID_REFERENCE`` when an R1C1 relative reference has no base;
        ``parse_error`` locates the failure as code-point offsets into ``formula``.
      InvalidArgumentError: when ``profile_id`` is not a documented profile, or the base is outside the grid.
      TypeError: when ``r1c1`` is not a boolean, or only one of ``base_row`` and ``base_col`` is given.
    """
    return _map_formula_text(
        "fm_localize_formula", formula, profile_id, r1c1=r1c1, base_row=base_row, base_col=base_col
    )


@_lock_workbook_method
def canonicalize_formula(
    formula: str,
    profile_id: ProfileId,
    *,
    r1c1: bool = False,
    base_row: Optional[int] = None,
    base_col: Optional[int] = None,
) -> str:
    """Rewrite ``profile_id``-spelled formula text into the en-invariant form.

    With ``r1c1=True`` the profile's R1C1 references are read back into A1,
    relative references measured from ``base_row`` / ``base_col``.

    Raises:
      FormulaSyntaxError: when ``formula`` does not parse under the profile, or with
        ``StatusCode.PARSER_INVALID_REFERENCE`` when an R1C1 reference is malformed or relative with no
        base; ``parse_error`` locates the failure as code-point offsets into ``formula``, the text as passed.
      InvalidArgumentError: when ``profile_id`` is not a documented profile, or the base is outside the grid.
      TypeError: when ``r1c1`` is not a boolean, or only one of ``base_row`` and ``base_col`` is given.
    """
    return _map_formula_text(
        "fm_canonicalize_formula", formula, profile_id, r1c1=r1c1, base_row=base_row, base_col=base_col
    )


def _read_locale_error_names(scope: _ArgScope, pid_ptr: int) -> List[LocaleErrorName]:
    canonical_out = scope.out_ptr()
    localized_out = scope.out_ptr()
    measured_out = scope.out_ptr()
    errors = []
    for index in range(_read_count(LIB.fm_get_locale_error_name_count)):
        _check(
            LIB.fm_get_locale_error_name_at(
                pid_ptr, _uint(index, "error_index", role="position"), canonical_out, localized_out, measured_out
            )
        )
        errors.append(
            LocaleErrorName(
                canonical=LIB.read_cstr(LIB.read_u32(canonical_out)),
                localized=LIB.read_cstr(LIB.read_u32(localized_out)),
                measured=LIB.read_u32(measured_out) != 0,
            )
        )
    return errors


@_lock_workbook_method
def list_profile_ids() -> List[ProfileId]:
    """Return every supported Excel profile id (28), in the engine's order."""
    count = _read_count(LIB.fm_get_profile_id_count)
    return [
        cast(ProfileId, _read_cstr_out(LIB.fm_get_profile_id_at, _uint(index, "idx", role="position")))
        for index in range(count)
    ]


@_lock_workbook_method
def get_locale_facts(profile_id: ProfileId) -> LocaleFacts:
    """Return the locale facts (separators, names, currency, error names) of ``profile_id``.

    Raises:
      FormulonError: when ``profile_id`` is not a documented profile.
    """
    with _ArgScope() as scope:
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        ptr = scope.struct(S.LOCALE_FACTS)
        _check(LIB.fm_get_locale_facts(pid_ptr, ptr))
        d = S.LOCALE_FACTS.unpack(LIB, ptr)
        errors = _read_locale_error_names(scope, pid_ptr)
        return LocaleFacts(
            decimal_separator=LIB.read_cstr(d["decimal_separator"]),
            group_separator=LIB.read_cstr(d["group_separator"]),
            list_separator=LIB.read_cstr(d["list_separator"]),
            array_column_separator=LIB.read_cstr(d["array_column_separator"]),
            array_row_separator=LIB.read_cstr(d["array_row_separator"]),
            true_name=LIB.read_cstr(d["true_name"]),
            false_name=LIB.read_cstr(d["false_name"]),
            date_order=_enum(LocaleDateOrder, d["date_order"]),
            currency_symbol=LIB.read_cstr(d["currency_symbol"]),
            currency_suffix=d["currency_suffix"] != 0,
            currency_space=d["currency_space"] != 0,
            currency_default_decimals=d["currency_default_decimals"],
            measured=d["measured"] != 0,
            collation_measured=d["collation_measured"] != 0,
            error_names=errors,
        )


@_lock_workbook_method
def compare_text(a: str, b: str, strength: CollationStrength, profile_id: ProfileId) -> int:
    """Compare two texts under the collation of ``profile_id``.

    Returns -1, 0 or 1. This is the text fold only, not ``=`` on two
    cells. ``strength`` selects which fold applies.

    Raises:
      FormulonError: on an unknown ``profile_id`` or an out-of-range ``strength``.
    """
    with _ArgScope() as scope:
        a_ptr = scope.cstr(a, path="a")
        b_ptr = scope.cstr(b, path="b")
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        out = scope.out_ptr()
        _check(LIB.fm_compare_text(a_ptr, b_ptr, _sint(strength, "strength"), pid_ptr, out))
        return struct.unpack("<i", LIB.read_bytes(out, 4))[0]


@_lock_workbook_method
def get_collation_classes(
    values: Sequence[Value], strength: CollationStrength, profile_id: ProfileId
) -> CollationClasses:
    """Classify ``values`` into collation-ordered equivalence classes.

    Two values share an id only when they have the same kind and compare
    equal under the ``strength`` text fold (``-0`` equals ``0``; blanks
    are always equal). Ids are dense from 0 in ascending SORT order:
    numbers < text < booleans < errors < blanks. ``strength`` selects the
    text fold only; type boundaries never depend on it.

    Ids are valid only within one call. Usage:

    * Dedup or checklist order: take the first position of each id and
      order by id.
    * Sort: stable-sort by id; reverse for descending, keeping blanks last.
    * Re-applying a saved selection: classify the saved values plus the
      column values in one call and select the matching ids.
    * Feed it kind-preserving values (:meth:`Sheet.get_typed_values`), which
      keep a blank distinct from 0.

    Raises:
      TypeError: when ``values`` is not a sequence or an element is not a
        :class:`Value`.
      FormulonError: on an unknown ``profile_id``, an out-of-range
        ``strength``, a non-finite number or an out-of-range error code.

    Example::

        column = [v for row in ws.get_typed_values("A2:A100") for v in row]
        ids = formulon.get_collation_classes(column, formulon.CollationStrength.DYNAMIC, "win-365-en_US").class_ids
        seen = set()
        distinct = [v for v, i in zip(column, ids) if i not in seen and not seen.add(i)]
    """
    if isinstance(values, (str, bytes)) or not isinstance(values, Sequence):
        raise TypeError(_argument_message("values", "must be an array"))
    values = [value_input(v, f"values[{i}]") for i, v in enumerate(values)]
    n = len(values)
    with _ArgScope() as scope:
        pid_ptr = scope.cstr(profile_id, path="profile_id")
        count_out = scope.alloc(4)
        base = scope.value_array(n)
        for i, v in enumerate(values):
            _write_value_input(v, base + i * fm_value_t_size, scope, path=f"values[{i}]")
        ids = 0
        if n:
            ids = scope.alloc(4 * n)
        _check(
            LIB.fm_get_collation_classes(base, _uint(n, "count"), _sint(strength, "strength"), pid_ptr, ids, count_out)
        )
        class_ids = list(struct.unpack(f"<{n}I", LIB.read_bytes(ids, 4 * n))) if n else []
        return CollationClasses(class_ids=class_ids, class_count=LIB.read_u32(count_out))
