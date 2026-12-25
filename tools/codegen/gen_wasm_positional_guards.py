#!/usr/bin/env python3
"""Generate the embind positional-argument guard pre-js.

The N-API binding is the canonical declaration of the primitive positional
types. The masks of its GuardedInstanceMethod, GuardedStaticMethod and
SetGuardedModuleFunction registrations are parsed here instead of being
copied into a second hand-maintained table. The parser is deliberately
strict: a malformed registration, duplicate name, mask overlap, or binding
surface drift stops generation before an artifact can be built.

The generated file is passed to emscripten as --pre-js. It contains no
native code, so the guard lives in the JS glue and does not change the wasm
module. The same wrapper throws what the native code records during the call:
a nested-field rejection as TypeError/RangeError, a callback's own exception
as itself, and a failed status as `FormulonError`, as on the Node surface.
Every Workbook method, every Workbook static function and every free function
is wrapped; installation fails if one is left unwrapped.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

REPO_ROOT = Path(__file__).resolve().parents[2]

# The sheet-scope method list, handle-method table and parameter names gen_facade_tables.py writes for
# positional refusals; reading the generated copies keeps the WASM build
# free of a YAML parser.
FACADE_SCOPE_INC = REPO_ROOT / "src/node_addon/generated/facade_scope.inc"
PARAM_NAMES_INC = REPO_ROOT / "src/c_api/generated/binding_param_names.inc"
DEFAULT_NODE_SOURCE = REPO_ROOT / "src/node_addon/parts/workbook_class.cc"
DEFAULT_WASM_SOURCE = REPO_ROOT / "src/wasm/parts/bindings_register.cpp"
EXPECTED_NODE_REGISTRATIONS = 457
EXPECTED_NODE_STATICS = 4
EXPECTED_NODE_MODULE_FUNCTIONS = 19

MASK_NAMES = (
    "u32",
    "i32",
    "u64",
    "double",
    "string",
    "optionalU32",
    "optionalU64",
    "optionalNull",
    "object",
    "required",
    "array",
    "bytes",
)
MASK_TOKEN = re.compile(r"0x([0-9a-fA-F]+)ULL\Z")
METHOD_MARKER = "GuardedInstanceMethod"
STATIC_MARKER = "GuardedStaticMethod"
FREE_MARKER = "SetGuardedModuleFunction"
# The registration's C++ callee, and what follows its template argument list up to the quoted JS name.
METHOD_PREFIX = "&Workbook::"
FREE_PREFIX = "&"
METHOD_TAIL = re.compile(r"\s*\(\s*\"([A-Za-z0-9_]+)\"\s*\)")
FREE_TAIL = re.compile(r"\s*\(\s*env\s*,\s*exports\s*,\s*\"([A-Za-z0-9_]+)\"\s*\)")
WASM_METHOD = re.compile(r"\.function\(\s*\"([A-Za-z0-9_]+)\"")
WASM_FREE_FUNCTION = re.compile(r"(?<![.\w])function\(\s*\"([A-Za-z0-9_]+)\"")
WASM_STATIC_FUNCTION = re.compile(r"\.class_function\(\s*\"([A-Za-z0-9_]+)\"")

# Node methods intentionally not exposed by the embind class; today there are
# none. Every method both surfaces share takes its spec from the Node
# registration. Keeping the set explicit makes a future binding drift fail at
# generation time instead of silently losing validation.
NODE_ONLY_METHODS: frozenset[str] = frozenset()


class GuardGenerationError(ValueError):
    """An input binding source is inconsistent or could not be parsed."""


@dataclass(frozen=True)
class Registration:
    cpp_name: str
    js_name: str
    masks: tuple[int, ...]

    def as_js_spec(self) -> dict[str, int]:
        return {name: value for name, value in zip(MASK_NAMES, self.masks) if value}


def _parse_template_inner(
    inner: str, source: Path, marker_offset: int, prefix: str = METHOD_PREFIX
) -> tuple[str, tuple[int, ...]]:
    parts = [part.strip() for part in inner.split(",")]
    if not parts or not parts[0].startswith(prefix):
        raise GuardGenerationError(f"{source}:{marker_offset}: expected {prefix}Name registration")
    cpp_name = parts[0][len(prefix) :]
    if not re.fullmatch(r"[A-Za-z0-9_]+", cpp_name):
        raise GuardGenerationError(f"{source}:{marker_offset}: invalid C++ name {cpp_name!r}")
    if len(parts) > len(MASK_NAMES) + 1:
        raise GuardGenerationError(
            f"{source}:{marker_offset}: {cpp_name} has {len(parts) - 1} masks; at most {len(MASK_NAMES)} are allowed"
        )

    masks = [0] * len(MASK_NAMES)
    for index, token in enumerate(parts[1:]):
        match = MASK_TOKEN.fullmatch(token)
        if match is None:
            raise GuardGenerationError(f"{source}:{marker_offset}: invalid positional mask {token!r}")
        masks[index] = int(match.group(1), 16)
    return cpp_name, tuple(masks)


def _find_closing_angle(text: str, opening: int, source: Path, marker: str = METHOD_MARKER) -> int:
    # The template argument list is intentionally simple today, but balancing
    # here makes the parser fail closed if a future registration introduces a
    # nested template rather than silently truncating at its first angle.
    depth = 0
    for index in range(opening, len(text)):
        char = text[index]
        if char == "<":
            depth += 1
        elif char == ">":
            depth -= 1
            if depth == 0:
                return index
            if depth < 0:
                break
    raise GuardGenerationError(f"{source}:{opening}: unterminated {marker} template")


def _read_node_source(source: Path) -> str:
    """The text of `source` with C++ comments blanked out, offsets kept, so a commented-out registration is ignored."""
    text = source.read_text(encoding="utf-8")
    out: list[str] = []
    index = 0
    while index < len(text):
        char = text[index]
        pair = text[index : index + 2]
        if pair in ("//", "/*"):
            end = text.find("\n" if pair == "//" else "*/", index)
            end = len(text) if end < 0 else end + (0 if pair == "//" else 2)
            out.append("".join(c if c == "\n" else " " for c in text[index:end]))
            index = end
        elif char in "\"'":
            end = index + 1
            while end < len(text) and text[end] != char:
                end += 2 if text[end] == "\\" else 1
            out.append(text[index : end + 1])
            index = end + 1
        else:
            out.append(char)
            index += 1
    return "".join(out)


def _parse_marked_registrations(
    text: str, source: Path, marker: str, prefix: str, tail: re.Pattern[str]
) -> list[Registration]:
    """Every `marker<&Callee, masks...>` registration of `text`, in source order."""
    registrations: list[Registration] = []
    seen_cpp: set[str] = set()
    seen_js: set[str] = set()
    marker_count = 0
    for match in re.finditer(rf"\b{marker}(?=\s*<)", text):
        marker_count += 1
        opening = text.find("<", match.start(), match.end() + 1)
        if opening < 0:
            raise GuardGenerationError(f"{source}:{match.start()}: missing angle after {marker}")
        closing = _find_closing_angle(text, opening, source, marker)
        name_match = tail.match(text, closing + 1)
        if name_match is None:
            raise GuardGenerationError(f"{source}:{closing}: {marker} must end with a quoted JS name")
        cpp_name, masks = _parse_template_inner(text[opening + 1 : closing], source, match.start(), prefix)
        js_name = name_match.group(1)
        if cpp_name in seen_cpp:
            raise GuardGenerationError(f"{source}:{match.start()}: duplicate C++ name {cpp_name}")
        if js_name in seen_js:
            raise GuardGenerationError(f"{source}:{match.start()}: duplicate JS name {js_name}")
        seen_cpp.add(cpp_name)
        seen_js.add(js_name)
        _validate_masks(js_name, masks, source, match.start())
        registrations.append(Registration(cpp_name, js_name, masks))

    if marker_count != len(registrations):
        raise GuardGenerationError(
            f"{source}: parsed {len(registrations)} {marker} registrations out of {marker_count} markers"
        )
    return registrations


def _parse_node_registrations(source: Path) -> list[Registration]:
    text = _read_node_source(source)
    try:
        registration_start = text.index("Napi::Function constructor = DefineClass")
        registration_end = text.index("});", registration_start)
    except ValueError as exc:
        raise GuardGenerationError(f"{source}: cannot locate DefineClass registration block") from exc
    registration_block = text[registration_start:registration_end]
    # Every registration of the class goes through a guarded wrapper.
    unguarded = re.search(r"(?<![A-Za-z0-9_])(?:StaticMethod|InstanceMethod)\s*<", registration_block)
    if unguarded is not None:
        raise GuardGenerationError(
            f"{source}:{registration_start + unguarded.start()}: unguarded {unguarded.group().rstrip(' <')} in DefineClass"
        )
    for marker in re.finditer(rf"\b(?:{METHOD_MARKER}|{STATIC_MARKER})\b", registration_block):
        if not re.match(r"\s*<", registration_block[marker.end() :]):
            raise GuardGenerationError(
                f"{source}:{registration_start + marker.start()}: unparsed {marker.group()} in DefineClass"
            )

    registrations = _parse_marked_registrations(text, source, METHOD_MARKER, METHOD_PREFIX, METHOD_TAIL)
    if len(registrations) != EXPECTED_NODE_REGISTRATIONS:
        raise GuardGenerationError(
            f"{source}: expected {EXPECTED_NODE_REGISTRATIONS} {METHOD_MARKER} registrations, found {len(registrations)}"
        )
    return registrations


def native_function_specs(
    source: Path = DEFAULT_NODE_SOURCE,
) -> tuple[dict[str, dict[str, int]], dict[str, dict[str, int]]]:
    """`(static, free)`: the positional spec of every natively guarded Workbook static and module function, by JS name."""
    text = _read_node_source(source)
    start = text.find("void RegisterModuleFunctions(")
    end = text.find("\n}\n", start)
    if start < 0 or end < 0:
        raise GuardGenerationError(f"{source}: cannot locate RegisterModuleFunctions")
    plain = text.find("exports.Set(", start, end)
    if plain >= 0:
        raise GuardGenerationError(f"{source}:{plain}: unguarded exports.Set in RegisterModuleFunctions")
    static = _parse_marked_registrations(text, source, STATIC_MARKER, METHOD_PREFIX, METHOD_TAIL)
    free = _parse_marked_registrations(text, source, FREE_MARKER, FREE_PREFIX, FREE_TAIL)
    for kind, found, expected in (
        (STATIC_MARKER, static, EXPECTED_NODE_STATICS),
        (FREE_MARKER, free, EXPECTED_NODE_MODULE_FUNCTIONS),
    ):
        if len(found) != expected:
            raise GuardGenerationError(f"{source}: expected {expected} {kind} registrations, found {len(found)}")
    return (
        {entry.js_name: entry.as_js_spec() for entry in static},
        {entry.js_name: entry.as_js_spec() for entry in free},
    )


def _parse_works_disposed(header: Path, node: list[Registration]) -> list[str]:
    """JS names of the methods `Workbook::WorksDisposed` lets run on a disposed workbook."""
    text = header.read_text(encoding="utf-8")
    match = re.search(r"static bool WorksDisposed\(InstanceMethod method\) \{(.*?)\n  \}", text, re.S)
    if match is None:
        raise GuardGenerationError(f"{header}: cannot locate Workbook::WorksDisposed")
    by_cpp = {registration.cpp_name: registration.js_name for registration in node}
    names = re.findall(r"&Workbook::(\w+)", match.group(1))
    if not names:
        raise GuardGenerationError(f"{header}: Workbook::WorksDisposed names no method")
    missing = [name for name in names if name not in by_cpp]
    if missing:
        raise GuardGenerationError(f"{header}: WorksDisposed names unregistered methods {missing}")
    return sorted(by_cpp[name] for name in names)


def _validate_masks(js_name: str, masks: tuple[int, ...], source: Path, offset: int) -> None:
    optional_null_index = MASK_NAMES.index("optionalNull")
    optional = masks[MASK_NAMES.index("optionalU32")] | masks[MASK_NAMES.index("optionalU64")]
    for index, mask in enumerate(masks):
        if mask >= (1 << 32):
            raise GuardGenerationError(
                f"{source}:{offset}: {js_name} mask {MASK_NAMES[index]} uses a positional bit >= 32"
            )
    if masks[optional_null_index] & ~optional:
        raise GuardGenerationError(f"{source}:{offset}: {js_name} optional-null mask is not optional")
    # Every mask but optionalNull states a position's whole rule, so a
    # position may carry at most one of them.
    for index, mask in enumerate(masks):
        if index == optional_null_index:
            continue
        for other_index in range(index + 1, len(masks)):
            if other_index != optional_null_index and mask & masks[other_index]:
                raise GuardGenerationError(
                    f"{source}:{offset}: {js_name} mask {MASK_NAMES[index]} overlaps {MASK_NAMES[other_index]}"
                )


def _parse_wasm_methods(source: Path) -> set[str]:
    text = source.read_text(encoding="utf-8")
    methods = set(WASM_METHOD.findall(text))
    if not methods:
        raise GuardGenerationError(f"{source}: no embind methods found")
    return methods


def _parse_free_functions(source: Path) -> set[str]:
    return set(WASM_FREE_FUNCTION.findall(source.read_text(encoding="utf-8")))


def _parse_static_functions(source: Path) -> set[str]:
    return set(WASM_STATIC_FUNCTION.findall(source.read_text(encoding="utf-8")))


def _check_functions(kind: str, wasm: set[str], native: dict[str, dict[str, int]]) -> None:
    """Every WASM `kind` function must be guarded natively, and the other way round."""
    if wasm != set(native):
        missing = sorted(set(native) - wasm)
        extra = sorted(wasm - set(native))
        raise GuardGenerationError(f"{kind} function registration drift: missing={missing}, extra={extra}")


def _workbook_specs(node: Iterable[Registration]) -> dict[str, dict[str, int]]:
    """The positional spec of every WASM `Workbook` method: the Node mask."""
    return {entry.js_name: entry.as_js_spec() for entry in node if entry.js_name not in NODE_ONLY_METHODS}


def _check_surface(specs: dict[str, dict[str, int]], wasm_methods: set[str]) -> None:
    expected_wasm = set(specs)
    if wasm_methods != expected_wasm:
        missing = sorted(expected_wasm - wasm_methods)
        extra = sorted(wasm_methods - expected_wasm)
        raise GuardGenerationError(f"WASM/Node binding surface drift: missing={missing}, extra={extra}")


_INC_ARRAY = r"\b%s\[\]\s*=\s*\{(.*?)\n\};"
_HANDLE_ROW = re.compile(r'^\s*\{"([A-Za-z0-9_]+)",\s*"([A-Za-z0-9_.]+)",\s*(\d+)\},$', re.MULTILINE)
_OOXML_ROW = re.compile(r'^\s*\{"([A-Za-z0-9_]+)",\s*"([A-Za-z0-9_]+)"\},$', re.MULTILINE)
_PARAM_NAMES_ROW = re.compile(r'^\s*\{"([A-Za-z0-9_.]+)",\s*"([A-Za-z0-9_ ]*)"\},$', re.MULTILINE)


def _inc_block(name: str, text: str, path: Path = FACADE_SCOPE_INC) -> str:
    found = re.search(_INC_ARRAY % name, text, re.S)
    if found is None:
        raise GuardGenerationError(f"{path}: no `{name}` table")
    return found.group(1)


def _sheet_methods(wasm_methods: set[str], text: str | None = None) -> list[str]:
    """Raw methods whose first argument is the sheet index the `Sheet` facade supplies."""
    text = FACADE_SCOPE_INC.read_text(encoding="utf-8") if text is None else text
    names = re.findall(r'^\s*"([A-Za-z0-9_]+)",$', _inc_block("kSheetMethods", text), re.MULTILINE)
    return sorted(set(names) & wasm_methods)


def _handle_methods(wasm_methods: set[str], text: str | None = None) -> dict[str, list[object]]:
    """`{raw: [label, supplied]}` of the raw methods a handle class calls: the `Class.method` its argument
    errors carry and the count of leading raw arguments the handle supplies."""
    text = FACADE_SCOPE_INC.read_text(encoding="utf-8") if text is None else text
    rows = _HANDLE_ROW.findall(_inc_block("kHandleMethods", text))
    return {raw: [label, int(supplied)] for raw, label, supplied in sorted(rows) if raw in wasm_methods}


def _ooxml_methods(wasm_methods: set[str], text: str | None = None) -> dict[str, str]:
    """`{raw: class}` of the raw methods an `ooxml` class publishes (`WorkbookOoxml` / `SheetOoxml`)."""
    text = FACADE_SCOPE_INC.read_text(encoding="utf-8") if text is None else text
    rows = _OOXML_ROW.findall(_inc_block("kOoxmlMethods", text))
    return {raw: owner for raw, owner in sorted(rows) if raw in wasm_methods}


def _param_names(text: str | None = None) -> dict[str, list[str]]:
    """`{call: [name, ...]}`: the generated positional parameter names of each call (`kParamNames`)."""
    text = PARAM_NAMES_INC.read_text(encoding="utf-8") if text is None else text
    rows = _PARAM_NAMES_ROW.findall(_inc_block("kParamNames", text, PARAM_NAMES_INC))
    return {call: names.split() for call, names in rows}


def _call(label: str, supplied: int, names: dict[str, list[str]]) -> list[object]:
    """`[label, [name per raw argument]]` of one registered function, as the Node addon's `PublicArgumentName`
    resolves it: the arguments the facade supplies have no name. Internal methods without a declared signature
    get their parameter names from the ledger."""
    return [label, [""] * supplied + names.get(label, [])]


def _calls(
    specs: dict[str, dict[str, int]],
    sheet: list[str],
    handle: dict[str, list[object]],
    ooxml: dict[str, str],
    static: Iterable[str],
    free: Iterable[str],
    names: dict[str, list[str]],
) -> dict[str, dict[str, list[object]]]:
    """The call label and argument names of every wrapped function, per `workbook` / `static` / `free` table."""
    sheet_set = set(sheet)
    workbook = {}
    for name in sorted(specs):
        if name in handle:
            label, supplied = handle[name]
        elif name in sheet_set:
            label, supplied = f"{ooxml.get(name, 'Sheet')}.{name}", 1
        else:
            label, supplied = f"{ooxml.get(name, 'Workbook')}.{name}", 0
        workbook[name] = _call(str(label), int(supplied), names)
    return {
        "workbook": workbook,
        "static": {name: _call(f"Workbook.{name}", 0, names) for name in sorted(static)},
        "free": {name: _call(f"Formulon.{name}", 0, names) for name in sorted(free)},
    }


def _build_metadata(
    node: list[Registration],
    specs: dict[str, dict[str, int]],
    sheet: list[str],
    free: dict[str, dict[str, int]],
    static: dict[str, dict[str, int]],
    handle: dict[str, list[object]] | None = None,
    names: dict[str, list[str]] | None = None,
    works_disposed: list[str] | None = None,
    ooxml: dict[str, str] | None = None,
) -> dict[str, object]:
    return {
        "nodeRegistrationCount": len(node),
        "workbook": dict(sorted(specs.items())),
        "calls": _calls(specs, sheet, handle or {}, ooxml or {}, static, free, names or {}),
        "static": {name: dict(static[name]) for name in sorted(static)},
        "free": {name: dict(free[name]) for name in sorted(free)},
        "wasmExcluded": sorted(NODE_ONLY_METHODS),
        "worksDisposed": list(works_disposed or []),
    }


def _render(metadata: dict[str, object]) -> str:
    data = json.dumps(metadata, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return f"""// AUTO-GENERATED by tools/codegen/gen_wasm_positional_guards.py.
// Do not edit by hand; regenerate from the Node and WASM binding sources.
(function (module) {{
  'use strict';

  const metadata = Object.freeze({data});
  const installKey = Symbol.for('formulon.checkedPositionalArguments');
  const activeWorkbookCalls = new WeakMap();
  const countedEditAppliedKey = Symbol.for('formulon.countedEditApplied');
  const countedEditOutcomes = new WeakMap();
  // Native addresses of the workbooks whose iterative progress callback is
  // running, kept by the native trampoline. The callback runs inside the
  // recalc, so every method of such a workbook is refused, as on Node.
  const progressCallbackKey = Symbol.for('formulon.progressCallbackWorkbooks');
  // The host callback state is shared across module instances on this JS thread.
  const hostCallbackKey = Symbol.for('formulon.hostFunctionCallbackActive');
  const hostCallbackMembers = new Set([
    'Workbook.hasPendingHostCalls', 'Workbook.postHostResult', 'Workbook.postHostFailure',
  ]);
  const hostCallbackMessage = 'cannot call a Workbook method from a host function callback';
  const UINT32_MAX = 0xffffffff;
  const INT32_MIN = -0x80000000;
  const INT32_MAX = 0x7fffffff;
  const UINT64_MAX_EXACT = Number.MAX_SAFE_INTEGER;
  // The native code records the call's failure here while a wrapped call is
  // active: kind 0 / 1 a nested-field TypeError / RangeError, 2 an exception a
  // getter or callback threw, 3 a failed status. The wrapper throws it after
  // the method returns, so native frames unwind normally and both surfaces
  // raise the same error.
  const argumentErrors = {{ depth: 0, pending: undefined, thrown: undefined, rawCalls: [] }};
  module[Symbol.for('formulon.argumentErrors')] = argumentErrors;

  function pendingError(pending) {{
    if (pending.kind === 3) {{
      const FormulonError = module.FormulonError;
      if (typeof FormulonError !== 'function') {{
        return new TypeError('FormulonError was not provided to the module factory');
      }}
      return new FormulonError(pending.code, pending.message, pending.context, pending.parseError);
    }}
    if (pending.kind === 1) return new RangeError(pending.message);
    if (pending.kind === 2 && pending.thrown !== undefined) return pending.thrown.value;
    return new TypeError(pending.message);
  }}

  // `call` is `[label, names]`: the `Class.method` a refusal names and the d.ts name of each raw argument, '' for
  // one without (an argument the facade supplies). The message is binding_message.h's `argument_message`.
  function argumentMessage(call, index, constraint) {{
    const name = call[1][index] ?? '';
    return call[0] + (name === '' ? '' : ' ' + name) + ' ' + constraint;
  }}

  function argumentType(call, index, expected) {{
    throw new TypeError(argumentMessage(call, index, 'must be ' + expected));
  }}

  function argumentRequired(call, index) {{
    throw new TypeError(argumentMessage(call, index, 'is required'));
  }}

  // A non-integral number is a RangeError, a negative one for an unsigned
  // kind an InvalidArgument FormulonError, any other out-of-range one a
  // RangeError, as the Node addon's `ThrowIntegerRefusal` words them.
  function argumentInteger(call, index, value, kind) {{
    if (!Number.isInteger(value)) throw new RangeError(argumentMessage(call, index, 'must be an integer'));
    if (value < 0 && kind !== 'int32') {{
      // Code 2 is InvalidArgument.
      throw pendingError({{ kind: 3, code: 2, context: '',
        message: argumentMessage(call, index, 'must not be negative') }});
    }}
    throw new RangeError(argumentMessage(call, index, 'is too large'));
  }}

  function validateNumber(value, call, index, kind) {{
    if (typeof value !== 'number') {{
      argumentType(call, index, 'a number');
    }}
    if (!Number.isInteger(value) ||
        (kind === 'uint32' && (value < 0 || value > UINT32_MAX)) ||
        (kind === 'int32' && (value < INT32_MIN || value > INT32_MAX)) ||
        (kind === 'uint64' && (value < 0 || value > UINT64_MAX_EXACT))) {{
      argumentInteger(call, index, value, kind);
    }}
  }}

  function validateArguments(call, args, spec) {{
    const masks = [
      ['u32', spec.u32 ?? 0, 'uint32'],
      ['i32', spec.i32 ?? 0, 'int32'],
      ['u64', spec.u64 ?? 0, 'uint64'],
      ['double', spec.double ?? 0, 'double'],
      ['string', spec.string ?? 0, 'string'],
      ['optionalU32', spec.optionalU32 ?? 0, 'uint32'],
      ['optionalU64', spec.optionalU64 ?? 0, 'uint64'],
    ];
    const optionalNull = spec.optionalNull ?? 0;
    const objectMask = spec.object ?? 0;
    const requiredMask = spec.required ?? 0;
    const arrayMask = spec.array ?? 0;
    const bytesMask = spec.bytes ?? 0;
    // Positions every mask but the optional ones treat as present, so an
    // omitted trailing argument fails its own check instead of being skipped.
    const presentMask = ((spec.u32 ?? 0) | (spec.i32 ?? 0) | (spec.u64 ?? 0) | (spec.double ?? 0) |
                         (spec.string ?? 0) | objectMask | requiredMask | arrayMask | bytesMask) >>> 0;
    const checked = Math.max(args.length, 32 - Math.clz32(presentMask));
    for (let index = 0; index < checked; index += 1) {{
      const bit = 2 ** index;
      const value = args[index];
      if ((objectMask & bit) !== 0 && (value === undefined || value === null)) {{
        argumentRequired(call, index);
      }} else if ((objectMask & bit) !== 0 && typeof value !== 'object') {{
        argumentType(call, index, 'an object');
      }}
      if ((arrayMask & bit) !== 0 && !Array.isArray(value)) {{
        if (value === undefined || value === null) argumentRequired(call, index);
        argumentType(call, index, 'an array');
      }}
      // `isView` is false for a Proxy, which the Node binding refuses as well.
      if ((bytesMask & bit) !== 0 && !(ArrayBuffer.isView(value) && value instanceof Uint8Array)) {{
        if (value === undefined || value === null) argumentRequired(call, index);
        argumentType(call, index, 'a Uint8Array');
      }}
      if ((requiredMask & bit) !== 0 && value === undefined) argumentRequired(call, index);
      for (const [kind, mask, numericKind] of masks) {{
        if ((mask & bit) === 0) continue;
        if (kind === 'double') {{
          if (typeof value !== 'number') argumentType(call, index, 'a number');
        }} else if (kind === 'string') {{
          if (value === undefined || value === null) argumentRequired(call, index);
          else if (typeof value !== 'string') argumentType(call, index, 'a string');
        }} else if (kind === 'optionalU32' || kind === 'optionalU64') {{
          if (value === undefined || (value === null && (optionalNull & bit) !== 0)) continue;
          if (value === null) argumentType(call, index, 'a number');
          validateNumber(value, call, index, numericKind);
        }} else {{
          validateNumber(value, call, index, numericKind);
        }}
      }}
    }}
  }}

  function receiverStateKey(receiver) {{
    if (receiver === null || receiver === undefined ||
        (typeof receiver !== 'object' && typeof receiver !== 'function')) return null;
    // Embind proxies expose the same own `$$` data property as the original
    // handle. Reading its descriptor avoids invoking a user accessor while
    // giving every wrapper for the same native state one WeakMap key.
    const descriptor = Object.getOwnPropertyDescriptor(receiver, '$$');
    if (descriptor && Object.prototype.hasOwnProperty.call(descriptor, 'value')) {{
      const value = descriptor.value;
      if (value !== null && (typeof value === 'object' || typeof value === 'function')) return value;
    }}
    return receiver;
  }}

  // As the Node dispatcher: a disposed workbook is refused before its arguments are read, except by the methods
  // `Workbook::WorksDisposed` names.
  const worksDisposed = new Set(metadata.worksDisposed);

  function receiverDisposed(receiver) {{
    try {{
      return receiver !== null && typeof receiver === 'object' && receiver.disposed === true;
    }} catch (error) {{
      // A deleted embind object: the native call reports it as before.
      return false;
    }}
  }}

  function makeCallableWrapper(
    call, original, spec, trackWorkbookCall, overloadLeaf = false, refuseDisposed = false,
  ) {{
    const wrapped = function (...args) {{
      const receiverKey = trackWorkbookCall ? receiverStateKey(this) : null;
      const receiverTracked = receiverKey !== null;
      const rawCall = {{ applied: false }};
      if (receiverTracked) countedEditOutcomes.set(receiverKey, false);
      argumentErrors.rawCalls.push(rawCall);
      let pending;
      let result;
      try {{
        const hostCallback = globalThis[hostCallbackKey];
        if (hostCallback && (trackWorkbookCall || call[0].startsWith('Workbook.')) &&
            (hostCallback !== true || !hostCallbackMembers.has(call[0]))) {{
          throw pendingError({{ kind: 3, code: 4005, context: '', message: hostCallbackMessage }});
        }}
        if (refuseDisposed && receiverDisposed(this)) {{
          throw pendingError({{ kind: 3, code: 7000, context: '', message: 'the workbook is disposed' }});
        }}
        validateArguments(call, args, spec);
        const busy = module[progressCallbackKey];
        if (busy !== undefined && busy.size > 0 && receiverKey !== null && busy.has(receiverKey.ptr)) {{
          throw pendingError({{ kind: 3, code: 4005, context: '',
            message: 'cannot call a Workbook method from its iterative progress callback' }});
        }}
        if (receiverTracked) activeWorkbookCalls.set(receiverKey, (activeWorkbookCalls.get(receiverKey) ?? 0) + 1);
        // A getter or callback may re-enter another wrapped method mid-call;
        // each call owns only the failure recorded during its own native frame.
        const outerPending = argumentErrors.pending;
        argumentErrors.pending = undefined;
        argumentErrors.depth += 1;
        try {{
          result = Reflect.apply(original, this, args);
        }} finally {{
          argumentErrors.depth -= 1;
          pending = argumentErrors.pending;
          argumentErrors.pending = outerPending;
          if (receiverTracked) {{
            const depth = activeWorkbookCalls.get(receiverKey) ?? 1;
            if (depth <= 1) activeWorkbookCalls.delete(receiverKey);
            else activeWorkbookCalls.set(receiverKey, depth - 1);
          }}
        }}
        if (pending !== undefined) throw pendingError(pending);
        return result;
      }} finally {{
        argumentErrors.rawCalls.pop();
        // The dispatcher's frame encloses this leaf's; hand it the leaf's outcome to publish.
        const rawCallCount = argumentErrors.rawCalls.length;
        if (overloadLeaf && rawCallCount > 0) argumentErrors.rawCalls[rawCallCount - 1].applied = rawCall.applied;
        if (receiverTracked) countedEditOutcomes.set(receiverKey, rawCall.applied);
      }}
    }};
    Object.defineProperty(wrapped, 'name', {{ value: original.name, configurable: true }});
    const argCountDescriptor = Object.getOwnPropertyDescriptor(original, 'argCount');
    if (argCountDescriptor) Object.defineProperty(wrapped, 'argCount', argCountDescriptor);
    return wrapped;
  }}

  function guardOverloadTable(call, name, original, table, spec, trackWorkbookCall, refuseDisposed) {{
    if (!Array.isArray(table)) {{
      throw new TypeError('cannot guard non-array overload table ' + name);
    }}
    const guarded = new Array(table.length);
    for (let index = 0; index < table.length; index += 1) {{
      if (!(index in table)) continue;
      const entry = table[index];
      if (typeof entry !== 'function') {{
        throw new TypeError('cannot guard non-function overload entry ' + name + '[' + index + ']');
      }}
      if (entry === original) {{
        throw new Error('overload table recursively references dispatcher ' + name);
      }}
      // Leaf wrappers intentionally do not copy or inspect another
      // overloadTable. Current embind leaves are terminal functions; keeping
      // this non-recursive makes cycles fail closed at the dispatcher edge.
      guarded[index] = makeCallableWrapper(call, entry, spec, trackWorkbookCall, true, refuseDisposed);
    }}
    return guarded;
  }}

  function wrap(call, target, name, spec, trackWorkbookCall = false) {{
    const descriptor = Object.getOwnPropertyDescriptor(target, name);
    if (!descriptor) return false;
    if (typeof descriptor.value !== 'function') {{
      throw new TypeError('cannot guard non-function binding ' + name);
    }}
    const original = descriptor.value;
    const refuseDisposed = trackWorkbookCall && !worksDisposed.has(name);
    const wrapped = makeCallableWrapper(call, original, spec, trackWorkbookCall, false, refuseDisposed);
    const overloadDescriptor = Object.getOwnPropertyDescriptor(original, 'overloadTable');
    if (overloadDescriptor) {{
      if (!Object.prototype.hasOwnProperty.call(overloadDescriptor, 'value')) {{
        throw new TypeError('cannot guard accessor overload table ' + name);
      }}
      const guardedTable =
        guardOverloadTable(call, name, original, overloadDescriptor.value, spec, trackWorkbookCall, refuseDisposed);
      Object.defineProperty(wrapped, 'overloadTable', {{ ...overloadDescriptor, value: guardedTable }});
    }}
    Object.defineProperty(target, name, {{ ...descriptor, value: wrapped }});
    return true;
  }}

  // Fails closed: an own function of `target` that `wrapped` does not name
  // would return its default value on failure instead of throwing.
  function requireWrapped(target, wrapped, what) {{
    for (const name of Object.getOwnPropertyNames(target)) {{
      if (name === 'constructor' || wrapped.has(name)) continue;
      const descriptor = Object.getOwnPropertyDescriptor(target, name);
      if (descriptor && typeof descriptor.value === 'function') {{
        throw new Error('unwrapped ' + what + ' ' + name);
      }}
    }}
  }}

  function install() {{
    if (module[installKey]) return;
    const workbook = module.Workbook;
    if (!workbook || !workbook.prototype) return;
    const wrappedMethods = new Set();
    for (const [name, spec] of Object.entries(metadata.workbook)) {{
      if (wrap(metadata.calls.workbook[name], workbook.prototype, name, spec, true)) wrappedMethods.add(name);
      else if (!metadata.wasmExcluded.includes(name)) throw new Error('missing positional binding ' + name);
    }}
    requireWrapped(workbook.prototype, wrappedMethods, 'Workbook method');
    Object.defineProperty(workbook.prototype, countedEditAppliedKey, {{
      configurable: true,
      value: function () {{
        const receiverKey = receiverStateKey(this);
        if (receiverKey === null) return false;
        const applied = countedEditOutcomes.get(receiverKey) === true;
        countedEditOutcomes.delete(receiverKey);
        return applied;
      }},
    }});
    for (const [name, spec] of Object.entries(metadata.static)) {{
      if (!wrap(metadata.calls.static[name], workbook, name, spec)) {{
        throw new Error('missing Workbook static function ' + name);
      }}
    }}
    requireWrapped(workbook, new Set(Object.keys(metadata.static)), 'Workbook static function');
    for (const [name, spec] of Object.entries(metadata.free)) {{
      if (!wrap(metadata.calls.free[name], module, name, spec)) {{
        throw new Error('missing positional free function ' + name);
      }}
    }}
    const lifecycleKeys = ['dispose', 'delete', 'deleteLater'];
    if (typeof Symbol.dispose === 'symbol') lifecycleKeys.push(Symbol.dispose);
    for (const key of lifecycleKeys) {{
      let owner = workbook.prototype;
      let descriptor;
      while (owner !== null && descriptor === undefined) {{
        descriptor = Object.getOwnPropertyDescriptor(owner, key);
        if (descriptor === undefined) owner = Object.getPrototypeOf(owner);
      }}
      if (!descriptor || typeof descriptor.value !== 'function') {{
        throw new Error('missing Workbook lifecycle binding ' + String(key));
      }}
      const original = descriptor.value;
      const guarded = function (...args) {{
        if (globalThis[hostCallbackKey]) {{
          throw pendingError({{ kind: 3, code: 4005, context: '', message: hostCallbackMessage }});
        }}
        const receiverKey = receiverStateKey(this);
        if (receiverKey !== null && activeWorkbookCalls.get(receiverKey) > 0) {{
          throw pendingError({{ kind: 3, code: 4005, context: '',
            message: 'cannot dispose Workbook during an active method call' }});
        }}
        return Reflect.apply(original, this, args);
      }};
      Object.defineProperty(guarded, 'name', {{ value: original.name, configurable: true }});
      for (const property of ['argCount', 'overloadTable']) {{
        const propertyDescriptor = Object.getOwnPropertyDescriptor(original, property);
        if (propertyDescriptor) Object.defineProperty(guarded, property, propertyDescriptor);
      }}
      // Keep the guard on the descriptor's actual owner as well as on the
      // Workbook shadow. A caller can retain an inherited descriptor and
      // invoke it with Function#call, bypassing a Workbook-only shadow.
      Object.defineProperty(owner, key, {{ ...descriptor, value: guarded }});
      if (owner !== workbook.prototype) {{
        Object.defineProperty(workbook.prototype, key, {{ ...descriptor, value: guarded }});
      }}
    }}
    // `using` calls dispose(); embind's own [Symbol.dispose] detaches the
    // wrapper instead, so the Workbook rebinds the symbol to the guarded
    // dispose(). The inherited embind method stays guarded above.
    if (typeof Symbol.dispose === 'symbol') {{
      Object.defineProperty(workbook.prototype, Symbol.dispose, {{
        value: workbook.prototype.dispose,
        writable: true,
        configurable: true,
      }});
    }}
    module[installKey] = true;
  }}

  // Emscripten invokes onRuntimeInitialized before postRun. The caller can
  // replace either hook from preRun, so armInstall is appended after all
  // existing preRun callbacks and re-wraps the final hooks at that point.
  const runtimeWrapperKey = Symbol('formulon.positionalRuntimeWrapper');
  function armRuntimeHook() {{
    const runtimeHook = module.onRuntimeInitialized;
    if (runtimeHook && runtimeHook[runtimeWrapperKey]) return;
    const wrapped = function (...args) {{
      install();
      if (runtimeHook === undefined || runtimeHook === null) return undefined;
      return Reflect.apply(runtimeHook, this, args);
    }};
    Object.defineProperty(wrapped, runtimeWrapperKey, {{ value: true }});
    module.onRuntimeInitialized = wrapped;
  }}

  function armPostRun() {{
    const postRun = module.postRun;
    if (postRun === undefined) {{
      module.postRun = [install];
    }} else if (Array.isArray(postRun)) {{
      module.postRun = [install, ...postRun.filter((callback) => callback !== install)];
    }} else {{
      module.postRun = [install, postRun];
    }}
  }}

  function armInstall() {{
    armRuntimeHook();
    armPostRun();
  }}

  function appendPreRunArm() {{
    const preRun = module.preRun;
    if (preRun === undefined) module.preRun = [armInstall];
    else if (Array.isArray(preRun)) {{
      module.preRun = [...preRun.filter((callback) => callback !== armInstall), armInstall];
    }} else module.preRun = [preRun, armInstall];
  }}

  armInstall();
  appendPreRunArm();
  const preInit = module.preInit;
  if (preInit === undefined) module.preInit = [appendPreRunArm];
  else if (Array.isArray(preInit)) module.preInit = [...preInit, appendPreRunArm];
  else module.preInit = [preInit, appendPreRunArm];
}})(Module);
"""


def generate(node_source: Path, wasm_source: Path, output: Path) -> None:
    node = _parse_node_registrations(node_source)
    wasm = _parse_wasm_methods(wasm_source)
    specs = _workbook_specs(node)
    _check_surface(specs, wasm)
    static, free = native_function_specs(node_source)
    _check_functions("static", _parse_static_functions(wasm_source), static)
    _check_functions("free", _parse_free_functions(wasm_source), free)
    works_disposed = _parse_works_disposed(node_source.parent / "workbook_class.h", node)
    metadata = _build_metadata(
        node,
        specs,
        _sheet_methods(wasm),
        free,
        static,
        _handle_methods(wasm),
        _param_names(),
        works_disposed,
        _ooxml_methods(wasm),
    )
    rendered = _render(metadata)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(rendered, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--node-source", type=Path, default=DEFAULT_NODE_SOURCE)
    parser.add_argument("--wasm-source", type=Path, default=DEFAULT_WASM_SOURCE)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        generate(args.node_source, args.wasm_source, args.output)
    except (OSError, GuardGenerationError) as exc:
        print(f"gen_wasm_positional_guards: {exc}", file=sys.stderr)
        return 1
    print(f"generated {args.output} from {EXPECTED_NODE_REGISTRATIONS} Node registrations")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
