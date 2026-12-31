"""Every C refusal text names the failing member by its C path, rooted at a parameter of the entry point.

A refusal field is the field argument of a `check_*` / `null_field` / `empty_field` style helper (any function with
a `path`, `at` or `field` parameter, a `k...[]` name table passed there included), an entry of a `check_patch_ops` /
`check_no_empty_text` list, the leading token of an `invalid_argument` / `set_binding_error` sentence, or the root
handed to a `PatchReader`. Its first segment, when written as a literal:

- inside an `extern "C"` entry point is one of that entry's parameter names in formulon_c.h;
- inside a function taking an `fm_*_patch_t` is a member of that patch (the member it is nested under, for a nested
  patch), since the bindings prefix the patch parameter themselves;
- inside any other function is not allowed: the field is built from a `path` the caller supplies, so the text names
  the record the caller passed. `_EXCEPTIONS` lists the helpers that name an argument of every entry calling them.

A field name handed to a `PatchReader` (a `name` argument of its methods, or of a function taking the reader) loses
its `_op` suffix as the reader drops it, and starts with a member of the record a literal-rooted reader reads, else
with a member of the function's patch, else (an entry without one) with an entry parameter.

Every literal member segment is also an identifier the header declares, from which the bindings derive the public
name. The `field=<path>` context of a text or formula refusal follows the same rules.

The bindings drop a record root their method does not publish (`C_RECORD_ROOTS`, `_C_RECORD_ROOTS`). Both sets hold
exactly the record parameters some refusal is rooted at, less those each such entry has public methods for and every
one of them names.
"""

from __future__ import annotations

import ast
import importlib
import re
import sys
from pathlib import Path
from typing import Dict, List, NamedTuple, Optional, Set, Tuple

from .engine_messages import c_field_names
from .surface_files import REPO_ROOT
from .wb_first import Definition, _close, _param_name, _scrub, _split_args, collect_definitions

_C_API_DIR = REPO_ROOT / "src" / "c_api"
_CODEGEN_DIR = REPO_ROOT / "tools" / "codegen"
_NPM_COMMON = REPO_ROOT / "packages" / "npm" / "common.mjs"
_PY_PACKAGE = REPO_ROOT / "packages" / "python" / "formulon"

# Shrink-only: each helper must still hold a literal the rules above would refuse.
_EXCEPTIONS: Dict[str, str] = {
    "add_cell_xf_impl": "both XF adders name their argument `record`",
    "apply_add_pivot_data_field": "the data-field adders name their argument `spec`",
    "apply_add_table": "the table adder's argument is `spec`",
    "apply_column_plans": "repeats a check `plan_column_patches` passed; `columns` is a member of its entry's patch",
    "apply_set_cell_phonetic_runs": "the phonetic-run setters name their argument `runs`",
    "apply_set_pivot_data_field": "the data-field setter's argument is `spec`",
    "apply_update_pivot_field": "reached only from the patch entry, where `number_format` is a patch member",
    "area_of": "every caller's argument is `area_index`",
    "arg_of_kind": "every caller's argument is `arg_index`",
    "begin_save": "every caller's argument is `format`",
    "break_at": "every caller's argument is `index`",
    "break_entry": "every caller's argument is `index`",
    "check_adhoc_cell": "every caller's arguments are `row` and `col`",
    "check_calculated_edit": "every caller's argument is `formula`",
    "check_cell_cursor": "every caller's argument is `cursor`",
    "check_cell_edit": "its one caller, `cell_shift_edit`, serves entries whose arguments are `range` and `shift`",
    "check_cell_xf_index": "every caller's argument is `xf_index`",
    "check_column_index": "every caller's argument is a `col`",
    "check_date_serial": "every caller's argument is `serial`",
    "check_font_set": "every caller's argument is `scheme`",
    "check_geometry_mode": "every caller's argument is `mode`",
    "check_header_footer_fragment": "its one caller, `set_fragment`, serves setters whose argument is `xml`",
    "check_parses": "its one caller, `convert_formula`, serves entries whose argument is `formula`",
    "check_row_index": "every caller's argument is a `row`",
    "check_sheet_use": "every caller's argument is `sheet_index`",
    "check_strength": "every caller's argument is `strength`",
    "check_struct_size": "every record has the `struct_size` size guard; the context names the refused record type",
    "convert_defined_name": "both converters name their argument `profile_id`",
    "convert_formula": "both converters name their arguments `formula`, `profile_id` and `spec`",
    "entered_formula_syntax": "every caller's argument is `formula`",
    "find_group": "both callers serve entries whose argument is `group_id`",
    "find_series": "every caller's arguments are `plot_index` and `series`",
    "index_list_at": "every caller's argument is `index`",
    "lookup_cache_field": "every caller's argument is `field_index`",
    "lookup_cache_field_mut": "every caller's argument is `field_index`",
    "lookup_pivot_field": "every caller's argument is `field_index`",
    "lookup_record": "every caller's arguments are `record_index` and `field_index`",
    "lookup_record_mut": "every caller's arguments are `record_index` and `field_index`",
    "prepare_data_field": "the replacing caller's argument is `data_field_index`",
    "prepare_filter": "every caller's argument is `filter`",
    "prepare_hyperlink": "every caller's argument is `hl`",
    "recalc_parallel_entry": "every caller's argument is `thread_count`",
    "remove_sheet_item_at": "every caller's argument is `index`",
    "resolve_flat_index": "every caller's argument is `cf_rule_index`",
    "resolve_function_name": "every caller's argument is `profile_id`",
    "resolve_pivot": "every caller's argument is `pivot_index`",
    "resolve_pivot_item": "every caller's argument is `item_index`",
    "resolve_sheet_table": "every caller's argument is `table_index`",
    "resolve_style_rect": "every caller's argument is `range`",
    "set_range_text": "the range setters' argument is `formula`",
    "store_row_height": "every caller's argument is `height_pt`",
    "validate_field_order": "every caller's argument is `indices`",
}

# The path builders, and the refusal whose text names no member.
_SKIP = frozenset({"member_path", "element_path", "utf8_error"})
_SENTENCE = {"invalid_argument": 0, "set_binding_error": 1}
_LISTS = frozenset({"check_patch_ops", "check_no_empty_text"})
# Calls whose refusal context may name a field as `field=<path>`.
_CONTEXTS = frozenset(
    {
        "check_utf8",
        "check_stored_formula",
        "check_stored_name_body",
        "check_entered_cell_formula",
        "formula_parse_failed",
    }
)
_PATH_PARAM = re.compile(r"(?:char\s*\*|std::string\s*&|string_view)\s*(?:\w+_)?(?:path|field|at)$")
_NAME_PARAM = re.compile(r"(?:char\s*\*|std::string\s*&|string_view)\s*(?:\w+_)?name$")
_CALL_RE = re.compile(r"\b([A-Za-z_]\w*)\s*\(")
_READER_RE = re.compile(r"\bPatchReader\s+\w+\s*\(")
_READER_VAR_RE = re.compile(r"\bPatchReader\s+(\w+)\s*([;(])")
_READER_PARAM_RE = re.compile(r"\bPatchReader\s*&\s*(\w+)")
_READER_CLASS_RE = re.compile(r"\bclass\s+PatchReader\b[^;{]*\{")
_TABLE_RE = re.compile(r"\bconstexpr\s+const\s+char\s*\*\s*(?:const\s+)?(k\w+)\s*\[\s*\]\s*=\s*\{([^{}]*)\}")
_WRAPPER_RE = re.compile(r"(?:\w+::)*?(?:std::string|member_path|element_path)\s*\(")
_LITERAL_RE = re.compile(r'"((?:[^"\\]|\\.)*)"')
_SENTENCE_PATH = re.compile(r"([a-z][a-z0-9_]*(?:\[\d*\])?(?:\.[a-z][a-z0-9_]*(?:\[\d*\])?)*)(.*)", re.S)
_VERBS = re.compile(r" (?:must|is|are|names|needs|cannot|lists|out|changes)\b")


def _args(d: Definition, open_paren: int) -> List[str]:
    """The source text of each argument of the call opening at `open_paren` of the body."""
    close = _close(d.body, open_paren, "(", ")")
    if close < 0:
        return []
    return _split_source(d.body[open_paren + 1 : close], d.raw[open_paren + 1 : close])


def _split_source(scrubbed: str, raw: str) -> List[str]:
    """`raw` split at the top-level commas of its scrubbed twin; `->` and `<>` do not nest."""
    parts: List[str] = []
    depth = 0
    start = 0
    for i, c in enumerate(scrubbed):
        if c in "([{":
            depth += 1
        elif c in ")]}":
            depth -= 1
        elif c == "," and depth == 0:
            parts.append(raw[start:i].strip())
            start = i + 1
    if scrubbed[start:].strip():
        parts.append(raw[start:].strip())
    return parts


def _leading_literal(expr: str) -> Optional[str]:
    """The literal a field expression starts with, or `None` when it starts from a variable."""
    expr = expr.strip()
    while True:
        if expr.startswith("("):
            expr = expr[1:].strip()
            continue
        wrapper = _WRAPPER_RE.match(expr)
        if wrapper is None:
            break
        expr = expr[wrapper.end() :].strip()
    literal = _LITERAL_RE.match(expr)
    return literal.group(1) if literal else None


def _sentence_field(text: str, identifiers: Set[str]) -> Optional[str]:
    """The field a refusal sentence leads with, or `None` for prose."""
    m = _SENTENCE_PATH.match(text)
    if m is None:
        return None
    token, rest = m.group(1), m.group(2)
    if any(c in token for c in "_.["):
        return token
    return token if token in identifiers and (_VERBS.match(rest) or rest == " ") else None


def _list_entries(arg: str) -> List[str]:
    """The name element of each `{..., "name", ...}` row of a braced list argument."""
    arg = arg.strip()
    if not (arg.startswith("{") and arg.endswith("}")):
        return []
    names = []
    for row in _split_source(_scrub(arg[1:-1]), arg[1:-1]):
        cells = _split_source(_scrub(row[1:-1]), row[1:-1])
        if len(cells) > 1:
            names.append(cells[1])
    return names


def _field_indices(defs: Dict[str, List[Definition]]) -> Dict[Tuple[str, int], Set[int]]:
    """`(function, arity)` to the positions of its `path` / `field` parameters."""
    out: Dict[Tuple[str, int], Set[int]] = {}
    for name, group in defs.items():
        if name in _SKIP:
            continue
        for d in group:
            params = _split_args(d.signature)
            positions = {i for i, p in enumerate(params) if _PATH_PARAM.search(p.split("=")[0].strip())}
            if positions:
                out.setdefault((name, len(params)), set()).update(positions)
    return out


def _name_tables(c_api_dir: Path) -> Dict[str, List[str]]:
    """Each `constexpr const char* k...[]` table of the C API to its literals."""
    out: Dict[str, List[str]] = {}
    for path in sorted(c_api_dir.rglob("*.cpp")) + sorted(c_api_dir.rglob("*.h")):
        for m in _TABLE_RE.finditer(path.read_text(encoding="utf-8", errors="replace")):
            out.setdefault(m.group(1), []).extend(_LITERAL_RE.findall(m.group(2)))
    return out


def _name_indices(
    c_api_dir: Path, defs: Dict[str, List[Definition]]
) -> Tuple[Dict[Tuple[str, int], Set[int]], Dict[Tuple[str, int], Set[int]]]:
    """`(name, arity)` to the `name` parameter positions, of `PatchReader` methods and of functions taking one."""
    methods: Dict[Tuple[str, int], Set[int]] = {}
    for path in sorted(c_api_dir.rglob("*.h")) + sorted(c_api_dir.rglob("*.cpp")):
        text = _scrub(path.read_text(encoding="utf-8", errors="replace"))
        for cls in _READER_CLASS_RE.finditer(text):
            body = text[cls.end() : _close(text, cls.end() - 1, "{", "}")]
            for m in _CALL_RE.finditer(body):
                close = _close(body, m.end() - 1, "(", ")")
                if close < 0 or not re.match(r"\s*(?:const\s*)?\{", body[close + 1 :]):
                    continue
                params = _split_args(body[m.end() : close])
                positions = {i for i, p in enumerate(params) if _NAME_PARAM.search(p.split("=")[0].strip())}
                required = sum("=" not in p for p in params)
                for arity in range(required, len(params) + 1):
                    if positions:
                        methods.setdefault((m.group(1), arity), set()).update(positions)
    helpers: Dict[Tuple[str, int], Set[int]] = {}
    for name, group in defs.items():
        for d in group:
            params = _split_args(d.signature)
            positions = {i for i, p in enumerate(params) if _NAME_PARAM.search(p.split("=")[0].strip())}
            if positions and _READER_PARAM_RE.search(d.signature):
                helpers.setdefault((name, len(params)), set()).update(positions)
    return methods, helpers


def _reader_names(
    d: Definition, methods: Dict[Tuple[str, int], Set[int]], helpers: Dict[Tuple[str, int], Set[int]]
) -> List[Tuple[int, str, Optional[str]]]:
    """`(body offset, field name, literal reader root)` of every literal name handed to a `PatchReader`."""
    readers: Dict[str, Optional[str]] = dict.fromkeys(_READER_PARAM_RE.findall(d.signature))
    for m in _READER_VAR_RE.finditer(d.body):
        args = _args(d, m.end() - 1) if m.group(2) == "(" else []
        readers[m.group(1)] = _leading_literal(args[0]) if args else None
    out: List[Tuple[int, str, Optional[str]]] = []
    for m in _CALL_RE.finditer(d.body):
        args = _args(d, m.end() - 1)
        receiver = re.search(r"\b(\w+)\s*\.\s*$", d.body[: m.start()])
        if receiver:
            if receiver.group(1) not in readers:
                continue
            positions = methods.get((m.group(1), len(args)), set())
            root = readers[receiver.group(1)]
        else:
            positions = helpers.get((m.group(1), len(args)), set())
            root = readers.get(args[0]) if positions else None
        for position in positions:
            literal = _leading_literal(args[position])
            if literal:
                out.append((m.start(), literal[: -len("_op")] if literal.endswith("_op") else literal, root))
    return out


def _records_of(header: str) -> Dict[str, Dict[str, Set[str]]]:
    """Entry name to its record parameters, each with the members of its struct."""
    text = re.sub(r"/\*.*?\*/", "", header, flags=re.S)
    text = re.sub(r"//[^\n]*", "", text)
    structs = {
        m.group(2): {_param_name(decl.strip()) for decl in m.group(1).split(";")} - {""}
        for m in re.finditer(r"typedef struct\s*\w*\s*\{([^{}]*)\}\s*(fm_\w+_t)\s*;", text)
    }
    out: Dict[str, Dict[str, Set[str]]] = {}
    for m in re.finditer(r"\b(fm_\w+)\s*\(([^()]*)\)\s*;", text):
        for param in _split_args(m.group(2)):
            record = re.search(r"\b(fm_\w+_t)\s*\*", param)
            if record and record.group(1) in structs:
                out.setdefault(m.group(1), {})[_param_name(param)] = structs[record.group(1)]
    return out


def _fields_of(
    d: Definition, indices: Dict[Tuple[str, int], Set[int]], identifiers: Set[str], tables: Dict[str, List[str]]
):
    """`(body offset, field literal, is member only)` of every literal a refusal in `d` is built from."""
    for m in _CALL_RE.finditer(d.body):
        name = m.group(1)
        before = d.body[: m.start()].rstrip()
        if before.endswith(".") or before.endswith("->"):
            continue
        args = _args(d, m.end() - 1)
        if name == "member_path" and len(args) == 2:
            member = _LITERAL_RE.fullmatch(args[1])
            if member:
                yield m.start(), member.group(1), True
        if name in _CONTEXTS:
            for position, arg in enumerate(args):
                literal = _leading_literal(arg)
                if literal and literal.startswith("field=") and literal != "field=":
                    yield m.start(), literal[len("field=") :], False
                elif name == "check_utf8" and position == 1 and literal == "field" and len(args) == 3:
                    value = _leading_literal(args[2])
                    if value:
                        yield m.start(), value, False
        if name in _SENTENCE:
            position = _SENTENCE[name]
            literal = _leading_literal(args[position]) if position < len(args) else None
            field = _sentence_field(literal, identifiers) if literal else None
            if field:
                yield m.start(), field, False
        elif name in _LISTS and args:
            for entry in _list_entries(args[0]):
                literal = _leading_literal(entry)
                if literal:
                    yield m.start(), literal, False
        else:
            for position in indices.get((name, len(args)), ()):
                literal = _leading_literal(args[position])
                if literal:
                    yield m.start(), literal, False
                table = re.match(r"(k\w+)\s*\[", args[position])
                for entry in tables.get(table.group(1), []) if table else []:
                    yield m.start(), entry, False
    for m in _READER_RE.finditer(d.body):
        args = _args(d, m.end() - 1)
        literal = _leading_literal(args[0]) if args else None
        if literal:
            yield m.start(), literal, False


def _header_shapes(header: str) -> Tuple[Dict[str, Set[str]], Dict[str, Set[str]]]:
    """Entry name to parameter names, and patch type to the roots its validators may use."""
    text = re.sub(r"/\*.*?\*/", "", header, flags=re.S)
    text = re.sub(r"//[^\n]*", "", text)
    entries = {
        m.group(1): {_param_name(p) for p in _split_args(m.group(2))}
        for m in re.finditer(r"\b(fm_\w+)\s*\(([^()]*)\)\s*;", text)
    }
    members: Dict[str, Set[str]] = {}
    nested: Dict[str, Set[str]] = {}
    for m in re.finditer(r"typedef struct\s*\w*\s*\{([^{}]*)\}\s*(fm_\w+_patch_t)\s*;", text):
        names = members.setdefault(m.group(2), set())
        for decl in m.group(1).split(";"):
            name = _param_name(decl.strip())
            if not name:
                continue
            names.add(name)
            child = re.search(r"\bfm_\w+_patch_t\b", decl)
            if child:
                nested.setdefault(child.group(0), set()).add(name)
    return entries, {t: nested.get(t, names) for t, names in members.items()}


class Bindings(NamedTuple):
    """The record-root set of each binding, and each entry's public methods as their parameter-name sets."""

    js: Set[str]
    py: Set[str]
    public: Dict[str, List[Set[str]]]


def _record_params(header: str) -> Dict[str, Set[str]]:
    """Entry name to its parameters that point at one input record."""
    text = re.sub(r"/\*.*?\*/", "", header, flags=re.S)
    text = re.sub(r"//[^\n]*", "", text)
    out: Dict[str, Set[str]] = {}
    for m in re.finditer(r"\b(fm_\w+)\s*\(([^()]*)\)\s*;", text):
        params = _split_args(m.group(2))
        for i, param in enumerate(params):
            record = re.match(r"\s*const\s+(fm_\w+_t)\s*\*\s*\w+\s*$", param)
            if record is None or record.group(1) == "fm_workbook_t" or record.group(1).endswith("_patch_t"):
                continue
            after = _param_name(params[i + 1]) if i + 1 < len(params) else ""
            if after != "count" and not after.endswith("_count"):
                out.setdefault(m.group(1), set()).add(_param_name(param))
    return out


def _python_signatures() -> Dict[str, Set[str]]:
    """`Class.method` to its parameter names, over the Python package."""
    out: Dict[str, Set[str]] = {}
    for path in sorted(_PY_PACKAGE.glob("*.py")):
        for node in ast.parse(path.read_text(encoding="utf-8")).body:
            if not isinstance(node, ast.ClassDef):
                continue
            for item in node.body:
                if isinstance(item, ast.FunctionDef):
                    args = item.args
                    names = {a.arg for a in args.posonlyargs + args.args + args.kwonlyargs}
                    out.setdefault(f"{node.name}.{item.name}", set()).update(names - {"self"})
    return out


def _load_bindings() -> Bindings:
    if str(_CODEGEN_DIR) not in sys.path:
        sys.path.insert(0, str(_CODEGEN_DIR))
    scope = importlib.import_module("facade_scope")
    ledger = scope.load()
    common = _NPM_COMMON.read_text(encoding="utf-8")
    marshal = (_PY_PACKAGE / "_marshal.py").read_text(encoding="utf-8")
    js_set = re.search(r"const C_RECORD_ROOTS = new Set\(\[(.*?)\]\)", common, re.S)
    py_set = re.search(r"_C_RECORD_ROOTS = frozenset\(\s*\((.*?)\)\s*\)", marshal, re.S)
    table = re.search(r"const PARAM_NAMES = Object\.freeze\(\{(.*?)\n\}\);", common, re.S)
    js_rows = {
        m.group(1): set(re.findall(r"'([^']+)'", m.group(2)))
        for m in re.finditer(r"'([\w.]+)': \[([^\]]*)\]", table.group(1) if table else "")
    }
    py_rows = _python_signatures()
    public: Dict[str, List[Set[str]]] = {}
    for entry in ledger.entries.values():
        if not isinstance(entry, dict) or not isinstance(entry.get("c"), str):
            continue
        methods = public.setdefault(entry["c"], [])
        for language, rows in (("js", js_rows), ("py", py_rows)):
            methods.extend(rows[call] for call in scope.qualified(entry, language, ledger.collections) if call in rows)
    return Bindings(
        set(re.findall(r"'([^']+)'", js_set.group(1))) if js_set else set(),
        set(re.findall(r'"([^"]+)"', py_set.group(1))) if py_set else set(),
        public,
    )


def _check_roots(used: Dict[str, Set[str]], bindings: Bindings) -> List[str]:
    """Problems of the bindings' record-root sets against `used`, each rooted record parameter and its entries."""
    # An entry with no method found proves nothing about the name, so its root stays.
    expected = {
        root
        for root, names in used.items()
        if any(not bindings.public.get(entry) or any(root not in m for m in bindings.public[entry]) for entry in names)
    }
    problems = []
    for label, held, wanted, source in (
        ("C_RECORD_ROOTS", bindings.js, expected, "the refusals"),
        ("_C_RECORD_ROOTS", bindings.py, expected, "the refusals"),
        ("_C_RECORD_ROOTS", bindings.py, bindings.js, "C_RECORD_ROOTS"),
    ):
        if held != wanted:
            problems.append(
                f"refusal-paths: {label} differs from {source}: missing {sorted(wanted - held)}, "
                f"extra {sorted(held - wanted)}"
            )
    return problems


def check_refusal_paths(
    c_api_dir: Path = _C_API_DIR,
    header: Optional[str] = None,
    exceptions: Optional[Dict[str, str]] = None,
    bindings: Optional[Bindings] = None,
) -> List[str]:
    """One problem per refusal literal that is not rooted as the module describes, per stale exception, and per
    binding record-root set that does not match them."""
    if header is None:
        header = (c_api_dir / "formulon_c.h").read_text(encoding="utf-8")
        if bindings is None:
            bindings = _load_bindings()
    if exceptions is None:
        exceptions = _EXCEPTIONS
    identifiers = c_field_names(header)
    entries, patch_roots = _header_shapes(header)
    records = _record_params(header)
    used: Dict[str, Set[str]] = {}
    defs = collect_definitions(c_api_dir)
    indices = _field_indices(defs)
    tables = _name_tables(c_api_dir)
    methods, helpers = _name_indices(c_api_dir, defs)
    shapes = _records_of(header)
    problems: List[str] = []
    excused: Set[str] = set()
    for name, group in sorted(defs.items()):
        if name in _SKIP:
            continue
        for d in group:
            patches = re.findall(r"\bfm_\w+_patch_t\b", d.signature)
            allowed: Set[str] = set()
            if d.extern:
                allowed |= entries.get(name, set(d.params))
            if patches:
                allowed.add("patch")
                for patch in patches:
                    allowed |= patch_roots.get(patch, set())
            plain = _fields_of(d, indices, identifiers, tables)
            found = [(pos, field, only, allowed, False) for pos, field, only in plain]
            for pos, field, root in _reader_names(d, methods, helpers):
                if root is not None:
                    # A root that is no record parameter is already refused as a root.
                    members = shapes.get(name, {}).get(root) if d.extern else None
                    if members is None:
                        continue
                elif patches:
                    members = set().union(*(patch_roots.get(patch, set()) for patch in patches))
                else:
                    members = allowed
                found.append((pos, field, False, members, True))
            for pos, field, member_only, roots, read in found:
                where = f"refusal-paths: {name} (src/c_api/{d.path}:{d.body_line + d.body.count(chr(10), 0, pos)})"
                segments = [s for s in re.sub(r"\[[^\]]*\]?", "", field).split(".") if s]
                unknown = [s for s in segments if s not in identifiers]
                if unknown:
                    problems.append(f"{where} `{field}`: `{unknown[0]}` is no C parameter or field")
                    continue
                if member_only or not segments:
                    continue
                root = segments[0]
                if root in roots:
                    if not read and d.extern and root in records.get(name, ()):
                        used.setdefault(root, set()).add(name)
                    continue
                if not d.extern and name in exceptions:
                    excused.add(name)
                    holders = {entry for entry, params in records.items() if root in params}
                    if holders:
                        used.setdefault(root, set()).update(holders)
                    continue
                rule = "a parameter of the entry" if d.extern else "built from the caller's `path`"
                if read and (patches or d.extern):
                    rule = "a member of the record the reader reads"
                problems.append(f"{where} `{field}` must be {rule}")
    problems.extend(
        f"refusal-paths: `{name}` is on the exception list but names no literal root; remove it"
        for name in sorted(set(exceptions) - excused)
    )
    if bindings is not None:
        problems.extend(_check_roots(used, bindings))
    return problems
