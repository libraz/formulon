"""A required field of a whole input record refuses `null` / `None` in every binding.

Requiredness is read from the d.ts, per op and never per interface: an op whose C function takes a record
`const fm_x_t*` that is not a `_patch_t` takes the interfaces of its JS parameter types whole (aliases and arrays
followed, a read twin whose C type is an `_info_t` dropped beside its input type), and the records their fields
name, nested to any depth. `x: T` is required, `x?: T` optional, `x: T | null` required but nullable: omitting it
is refused, `null` is a value. A patch's own keys are never required, but a record a patch key names whole is
taken whole: its required keys are required wherever the patch nests it.

The checks:

* completeness: every field of a whole-record C struct an op takes is infrastructure (`struct_size`, a `has_x` or
  `x_count` mate), maps to a d.ts key of an interface the op takes whole (`DERIVATION RULES` in
  `classify_c_field`), or is a `names.yaml` `kind: field` row (`surfaces: [c]` for a C-only field). Anything else
  is `unclassified: fm_x_t.f`; a field row whose C field is gone is stale. The binding-owned fields are listed
  beside the verdict (`binding_owned_note`), so a new one is seen rather than absorbed.
* agreement: a Python field with no default is a d.ts required field, `Optional` without a default a nullable one.
  A d.ts key typed as one literal (`typeof E.M`, `'x'`), the union discriminant, that the Python class fixes by
  class (`fixed`) agrees when the two name the same value and fails when they differ.
* cases: `tools/api/required_field_cases.json` is the table `gen_required_field_cases.py` writes, and every
  pending row of `tools/api/required_field_pending.json` names a case and a binding; their count is
  `PENDING_CEILING`.
* reader kind: a WASM / native function that reads a paired C struct reads each literal required key through a
  required reader (`required_*`, `Required*`) once none of its cases is pending on that binding.
* input interfaces carry no `readonly` member (rule 31 is for results).
* every Python op that takes a record whole reaches `_require_record` once none of its cases is pending on `py`.

`PREVIEW_EXCEPTION` is the one C struct the completeness check does not judge, the struct `patch_reads.EXCEPTION`
names; it fails here once that struct is gone.
"""

from __future__ import annotations

import ast
import importlib
import json
import re
import subprocess
import sys
from pathlib import Path
from typing import Dict, Iterator, List, NamedTuple, Optional, Sequence, Set, Tuple

from .api_conventions import CTypedef, Ledger, load_ledger, parse_header
from .api_conventions_bindings import JsSurface, PyClass, PySurface, TsMember, _parse_members, _split_top
from .patch_reads import EXCEPTION as _PATCH_READS_EXCEPTION
from .patch_reads import EXEMPT_FILES as _PATCH_READS_EXEMPT
from .patch_reads import _functions
from .surface_files import _NOTES, _SKIPPED, CAPI_HEADER, PYTHON_PKG_DIR, REPO_ROOT, WASM_DTS, _read

if str(REPO_ROOT / "tools" / "codegen") not in sys.path:
    sys.path.insert(0, str(REPO_ROOT / "tools" / "codegen"))

CASES = REPO_ROOT / "tools" / "api" / "required_field_cases.json"
BASELINES = REPO_ROOT / "tools" / "api" / "required_field_baselines.json"
PENDING = REPO_ROOT / "tools" / "api" / "required_field_pending.json"

#: The number of rows of `required_field_pending.json`; it only goes down.
PENDING_CEILING = 68

#: The C struct the completeness check leaves to `patch_reads.EXCEPTION`, whose type name is pending.
PREVIEW_EXCEPTION = _PATCH_READS_EXCEPTION[0]

BINDINGS = ("wasm", "native", "py")

#: C types that are no record a binding reads key by key.
_OPAQUE_FIELD_TYPES = frozenset({"fm_value_t"})

_IDENT_RE = re.compile(r"[A-Za-z_$][\w$]*")
_GENERIC_RE = re.compile(r"(Omit|Readonly|ReadonlyArray|Array|Patch|Partial)\s*<(.*)>$", re.S)


def snake_case(name: str) -> str:
    return re.sub(r"(?<=[a-z0-9])(?=[A-Z])", "_", name).lower()


def camel_case(snake: str) -> str:
    head, *rest = snake.split("_")
    return head + "".join(w[:1].upper() + w[1:] for w in rest)


# ---------------------------------------------------------------------------
# The d.ts side.
# ---------------------------------------------------------------------------


class Key(NamedTuple):
    """One d.ts key of an interface: its type, and whether it may be omitted or be `null`."""

    name: str
    type: str
    optional: bool
    nullable: bool
    readonly: bool

    @property
    def kind(self) -> str:
        if self.optional:
            return "optional"
        return "required_nullable" if self.nullable else "required"


class Ref(NamedTuple):
    """A record a type names, whether it is named as an array element, and whether it is a patch (a `role: patch`
    record or a `Patch<...>` / `Partial<...>` type), whose own keys are never required."""

    name: str
    array: bool
    patch: bool = False


def _nullable(type_text: str) -> bool:
    return any(part.strip() == "null" for part in _split_top(type_text, "|"))


class Dts:
    """The interfaces of the assembled declaration file, as the ledger's records name them."""

    def __init__(self, text: str, ledger: Ledger) -> None:
        self.surface = JsSurface(text)
        self.ledger = ledger
        self.records: Dict[str, dict] = {
            e["js"]: e
            for e in ledger.entries.values()
            if isinstance(e, dict) and e.get("kind") == "record" and isinstance(e.get("js"), str)
        }
        self._raw = text
        self._heads = {
            m.group(1): m.group(2)
            for m in re.finditer(
                r"^(?:export\s+)?(?:declare\s+)?interface\s+(\w+)\b\s*(?:extends\s+([^{]+))?\{", text, re.M
            )
        }
        self._bases: Dict[str, List[Tuple[str, Set[str]]]] = {}
        self._keys: Dict[str, Dict[str, Key]] = {}
        self._refs: Dict[str, List[Ref]] = {}

    def decl(self, name: str):
        return self.surface.decls.get(name) or self.surface.private.get(name)

    def bases(self, name: str) -> List[Tuple[str, Set[str]]]:
        """`(base, omitted keys)` of each `extends` part of interface `name`."""
        if name in self._bases:
            return self._bases[name]
        head = self._heads.get(name)
        out: List[Tuple[str, Set[str]]] = []
        self._bases[name] = out
        for part in _split_top(head or "", ","):
            if not part.strip():
                continue
            generic = _GENERIC_RE.match(part.strip())
            if generic and generic.group(1) == "Omit":
                base, _, keys = generic.group(2).partition(",")
                out.append((base.strip(), _quoted(keys)))
            elif not generic:
                out.append((part.strip(), set()))
        return out

    def keys(self, name: str, seen: Tuple[str, ...] = ()) -> Dict[str, Key]:
        """The data keys of interface `name`, its bases' first; a base that is no interface (a `Patch<...>` alias)
        contributes none."""
        if name in self._keys:
            return self._keys[name]
        decl = self.decl(name)
        if decl is None or decl.kind != "interface" or name in seen:
            return {}
        out: Dict[str, Key] = {}
        self._keys[name] = out
        for base, omitted in self.bases(name):
            for key, value in self.keys(base, seen + (name,)).items():
                if key not in omitted:
                    out[key] = value
        for member in decl.members:
            if not member.is_method:
                out[member.name] = _key(member)
        return out

    def methods(self, name: str, seen: Tuple[str, ...] = ()) -> Dict[str, TsMember]:
        """The methods of interface `name`, its bases' included (the first signature of an overload)."""
        decl = self.decl(name)
        if decl is None or name in seen:
            return {}
        out: Dict[str, TsMember] = {}
        for base, _omitted in self.bases(name):
            out.update(self.methods(base, seen + (name,)))
        own: Dict[str, TsMember] = {}
        for member in decl.members:
            if member.is_method:
                own.setdefault(member.name, member)
        out.update(own)
        return out

    def patch_refs(self, type_text: str, seen: Tuple[str, ...] = ()) -> List[Ref]:
        """The patches `type_text` names: `role: patch` interfaces, aliases of a `Patch<...>` / `Partial<...>` type
        (by the alias name) and a bare `Patch<X>` (by its text); each is a `Ref` with `patch` set."""
        out: List[Ref] = []
        for part in _split_top(type_text, "|&"):
            part = part.strip()
            if part.startswith("readonly "):
                part = part[len("readonly ") :].strip()
            array = False
            while part.endswith("[]"):
                part, array = part[:-2].strip(), True
            generic = _GENERIC_RE.match(part)
            if generic and generic.group(1) in ("Patch", "Partial"):
                out.append(Ref(part, array, True))
            elif generic and generic.group(1) in ("Readonly", "ReadonlyArray", "Array"):
                inner = _split_top(generic.group(2), ",")[0].strip()
                is_array = array or generic.group(1) != "Readonly"
                out.extend(r._replace(array=r.array or is_array) for r in self.patch_refs(inner, seen))
            elif _IDENT_RE.fullmatch(part) and part not in seen:
                decl = self.decl(part)
                if decl is None:
                    continue
                if decl.kind == "type":
                    text = decl.text.strip()
                    target = _GENERIC_RE.match(text)
                    if target and target.group(1) in ("Patch", "Partial"):
                        out.append(Ref(part, array, True))
                    else:
                        out.extend(r._replace(array=r.array or array) for r in self.patch_refs(text, seen + (part,)))
                elif decl.kind == "interface" and self.records.get(part, {}).get("role") == "patch":
                    out.append(Ref(part, array, True))
        return out

    def patch_keys(self, name: str) -> Dict[str, Key]:
        """The keys of patch `name` (a `patch_refs` name), each optional."""
        if name in self._keys:
            return self._keys[name]
        text = name
        decl = self.decl(name) if _IDENT_RE.fullmatch(name) else None
        if decl is not None and decl.kind == "interface":
            keys = dict(self.keys(name))
        else:
            if decl is not None:
                text = decl.text.strip()
            generic = _GENERIC_RE.match(text)
            inner = _split_top(generic.group(2), ",")[0].strip() if generic else ""
            if inner.startswith("{") and inner.endswith("}"):
                keys = {m.name: _key(m) for m in _parse_members(inner[1:-1]) if not m.is_method}
            else:
                keys = {}
                names = [r.name for r in self.refs(inner)] or ([inner] if _IDENT_RE.fullmatch(inner) else [])
                for ref_name in names:
                    keys.update(self.keys(ref_name))
        out = {k: v._replace(optional=True) for k, v in keys.items()}
        self._keys[name] = out
        return out

    def refs(self, type_text: str, seen: Tuple[str, ...] = ()) -> List[Ref]:
        """The ledger records `type_text` names whole: union and intersection parts, aliases, arrays, `Omit<X>`
        as `X`; a `Patch<...>` or `Partial<...>` part names none, nor does a patch record or an inline object type."""
        if not seen and type_text in self._refs:
            return self._refs[type_text]
        out: List[Ref] = []
        for part in _split_top(type_text, "|&"):
            out.extend(self._part_refs(part.strip(), False, seen))
        names = []
        for ref in out:
            if ref not in names:
                names.append(ref)
        # A read twin accepted beside its input type is not taken whole: its extra keys are read-only.
        inputs = [r for r in names if not str(self.records[r.name].get("c", "")).endswith("_info_t")]
        found = inputs if inputs else names
        if not seen:
            self._refs[type_text] = found
        return found

    def _part_refs(self, part: str, array: bool, seen: Tuple[str, ...]) -> List[Ref]:
        if part.startswith("readonly "):
            part = part[len("readonly ") :].strip()
        while part.endswith("[]"):
            part, array = part[:-2].strip(), True
        if part.startswith("(") and part.endswith(")"):
            return [r._replace(array=r.array or array) for r in self.refs(part[1:-1], seen)]
        generic = _GENERIC_RE.match(part)
        if generic:
            kind, inner = generic.groups()
            if kind in ("Patch", "Partial"):
                return []
            first = _split_top(inner, ",")[0] if inner.strip() else ""
            is_array = array or kind in ("ReadonlyArray", "Array")
            return [r._replace(array=r.array or is_array) for r in self.refs(first, seen)]
        if not _IDENT_RE.fullmatch(part) or part in seen:
            return []
        decl = self.decl(part)
        if decl is None:
            return []
        if decl.kind == "type":
            return [r._replace(array=r.array or array) for r in self.refs(decl.text, seen + (part,))]
        if decl.kind == "interface" and part in self.records and self.records[part].get("role") != "patch":
            return [Ref(part, array)]
        return []


def _key(member: TsMember) -> Key:
    return Key(member.name, member.type, member.optional, _nullable(member.type), member.readonly)


def _quoted(text: str) -> Set[str]:
    return {a or b for a, b in re.findall(r"'([^']+)'|\"([^\"]+)\"", text)}


# ---------------------------------------------------------------------------
# Ops that take records whole.
# ---------------------------------------------------------------------------


class Param(NamedTuple):
    """One JS parameter of an op that takes records whole."""

    op: str
    call: str  # Class.method
    position: int
    name: str
    roots: Tuple[Ref, ...]
    c_structs: Tuple[str, ...]  # the op's whole-record C parameter types


def _facade_scope():
    return importlib.import_module("facade_scope")


def c_records(header: str) -> Tuple[Dict[str, CTypedef], Dict[str, Tuple[str, ...]]]:
    """`(structs, {C function: whole-record parameter types})`; a `_patch_t` parameter is listed apart in
    `c_patch_takers`."""
    structs, takes, _patched = _c_record_params(header)
    return structs, takes


def c_patch_takers(header: str) -> Set[str]:
    """The C functions that take a `_patch_t` record and no whole one."""
    _structs, takes, patched = _c_record_params(header)
    return patched - set(takes)


def _c_record_params(header: str) -> Tuple[Dict[str, CTypedef], Dict[str, Tuple[str, ...]], Set[str]]:
    functions, typedefs = parse_header(header)
    structs = {t.name: t for t in typedefs if t.kind == "struct"}
    takes: Dict[str, Tuple[str, ...]] = {}
    patched: Set[str] = set()
    for fn in functions:
        records = [
            p.base_type
            for p in fn.params
            if p.pointer_depth == 1
            and p.ctype.startswith("const ")
            and p.base_type in structs
            and not p.name.startswith("out_")
            and p.base_type not in _OPAQUE_FIELD_TYPES
        ]
        found = tuple(t for t in records if not t.endswith("_patch_t"))
        if found:
            takes[fn.name] = found
        if len(found) < len(records):
            patched.add(fn.name)
    return structs, takes, patched


def whole_params(ledger: Ledger, dts: Dts, header: str) -> List[Param]:
    """Every JS parameter that takes records whole, of the ops whose C function takes one. An op whose C
    function takes only a `_patch_t` still takes whole each JS parameter rooted in `role: input` records; its
    `c_structs` is empty, so completeness leaves that C struct to the patch rules."""
    fs = _facade_scope()
    _structs, takes = c_records(header)
    patch_takers = c_patch_takers(header)
    out: List[Param] = []
    for key, entry in sorted(ledger.entries.items()):
        if not isinstance(entry, dict) or entry.get("kind") != "op":
            continue
        c_name = entry.get("c")
        if c_name not in takes and c_name not in patch_takers:
            continue
        for call in fs.qualified(entry, "js", ledger.collections):
            cls, method = call.split(".", 1)
            member = dts.methods(cls).get(method)
            if member is None:
                continue
            for position, (name, type_text) in enumerate(member.params):
                roots = tuple(dts.refs(type_text))
                if c_name in patch_takers:
                    roots = tuple(r for r in roots if dts.records[r.name].get("role") == "input")
                roots += tuple(dts.patch_refs(type_text))
                if roots:
                    out.append(Param(key, call, position, name, roots, takes.get(c_name, ())))
    return out


# ---------------------------------------------------------------------------
# Python.
# ---------------------------------------------------------------------------


class Python:
    """The Python package: its classes, and the functions that reach `_require_record`."""

    def __init__(self, sources: Dict[str, str]) -> None:
        self.surface = PySurface(sources)
        self.trees = {name: ast.parse(text) for name, text in sources.items()}
        self._reaching = self._reaches("_require_record")

    def cls(self, name: str) -> Optional[PyClass]:
        return self.surface.classes.get(name)

    def fields(self, name: str, seen: Tuple[str, ...] = ()) -> Dict[str, Tuple[str, bool]]:
        """`{field: (annotation, has default)}` of dataclass `name`, its bases' first."""
        cls = self.cls(name)
        if cls is None or name in seen:
            return {}
        out: Dict[str, Tuple[str, bool]] = {}
        for base in cls.bases:
            out.update(self.fields(base, seen + (name,)))
        for field, annotation in cls.fields.items():
            if annotation:
                out[field] = (annotation, field in cls.has_default)
        return out

    def fixed(self, cls_name: str, name: str) -> Optional[str]:
        """The expression class `cls_name` fixes `name` to, None when the caller can set it: a `ClassVar`, a plain
        class attribute, or `field(default=..., init=False)`."""
        for tree in self.trees.values():
            for node in tree.body:
                if not (isinstance(node, ast.ClassDef) and node.name == cls_name):
                    continue
                for item in node.body:
                    if isinstance(item, ast.Assign) and any(
                        isinstance(t, ast.Name) and t.id == name for t in item.targets
                    ):
                        return ast.unparse(item.value)
                    if not (
                        isinstance(item, ast.AnnAssign)
                        and isinstance(item.target, ast.Name)
                        and item.target.id == name
                        and item.value is not None
                    ):
                        continue
                    if re.match(r"(?:typing\.)?ClassVar\b", ast.unparse(item.annotation)):
                        return ast.unparse(item.value)
                    if isinstance(item.value, ast.Call):
                        kws = {kw.arg: kw.value for kw in item.value.keywords}
                        init = kws.get("init")
                        if "default" in kws and isinstance(init, ast.Constant) and init.value is False:
                            return ast.unparse(kws["default"])
        return None

    def method(self, cls_name: str, name: str, seen: Tuple[str, ...] = ()):
        cls = self.cls(cls_name)
        if cls is None or cls_name in seen:
            return None
        if name in cls.methods:
            return cls.methods[name]
        for base in cls.bases:
            found = self.method(base, name, seen + (cls_name,))
            if found is not None:
                return found
        return None

    def record(self, annotation: str, js_record: str, dts: Dts) -> Optional[str]:
        """The dataclass `annotation` names for the JS record `js_record`: the ledger's Python twin, the one
        dataclass named, or the one spelled like the JS record. Aliases are followed."""
        names: List[str] = []
        todo = [annotation]
        seen: Set[str] = set()
        while todo:
            for name in _IDENT_RE.findall(todo.pop()):
                if name in seen:
                    continue
                seen.add(name)
                if name in self.surface.aliases:
                    todo.append(self.surface.aliases[name])
                elif self.is_dataclass(name):
                    names.append(name)
        twin = (dts.records.get(js_record) or {}).get("py")
        if twin in names:
            return twin
        if js_record in names:
            return js_record
        return names[0] if len(names) == 1 else None

    def typed_dict(self, annotation: str, js_record: str) -> Optional[str]:
        """The `TypedDict` `annotation` names for the JS patch `js_record`: the one spelled like it, else the one
        named."""
        names = [
            n
            for n in dict.fromkeys(_IDENT_RE.findall(annotation))
            if self.cls(n) is not None and "TypedDict" in self.cls(n).bases
        ]
        if js_record in names:
            return js_record
        return names[0] if len(names) == 1 else None

    def is_typed_dict(self, name: str) -> bool:
        cls = self.cls(name)
        return cls is not None and "TypedDict" in cls.bases

    def is_dataclass(self, name: str) -> bool:
        cls = self.cls(name)
        return cls is not None and any(d.split("(")[0].endswith("dataclass") for d in cls.decorators)

    def _reaches(self, target: str) -> Set[str]:
        """`Class.method` and function names whose body calls `target`, directly or through one another. A call
        resolves only to a target it names: `self.m()` the method of the same class, `f()` the module-level
        function `f`, `mod.f()` the function `f` of a package module imported as `mod`; any other call reaches
        nothing."""
        modules = {name.rsplit("/", 1)[-1][: -len(".py")] for name in self.trees if name.endswith(".py")}
        calls: Dict[str, Set[str]] = {}
        for tree in self.trees.values():
            aliases: Set[str] = set()
            for node in ast.walk(tree):
                if isinstance(node, (ast.Import, ast.ImportFrom)):
                    for alias in node.names:
                        if alias.name.rsplit(".", 1)[-1] in modules:
                            aliases.add(alias.asname or alias.name.rsplit(".", 1)[-1])
            for node in tree.body:
                owners = [(node.name + ".", n) for n in node.body] if isinstance(node, ast.ClassDef) else [("", node)]
                for prefix, fn in owners:
                    if not isinstance(fn, (ast.FunctionDef, ast.AsyncFunctionDef)):
                        continue
                    names = calls.setdefault(prefix + fn.name, set())
                    for sub in ast.walk(fn):
                        if not isinstance(sub, ast.Call):
                            continue
                        func = sub.func
                        if isinstance(func, ast.Name):
                            names.add(func.id)
                        elif isinstance(func, ast.Attribute) and isinstance(func.value, ast.Name):
                            if func.value.id == "self" and prefix:
                                names.add(prefix + func.attr)
                            elif func.value.id in aliases:
                                names.add(func.attr)
        found = {target}
        grew = True
        while grew:
            grew = False
            for name, names in calls.items():
                if name not in found and names & found:
                    found.add(name)
                    grew = True
        return found

    def reaches_require_record(self, call: str) -> bool:
        """Whether Python method `Class.method` (or an inherited one) reaches `_require_record`."""
        cls_name, method = call.split(".", 1)
        todo, seen = [cls_name], set()
        while todo:
            name = todo.pop(0)
            if name in seen:
                continue
            seen.add(name)
            if f"{name}.{method}" in self._reaching:
                return True
            cls = self.cls(name)
            if cls is not None and method in cls.methods:
                return False
            todo.extend(cls.bases if cls is not None else ())
        return False


def load_python(root=REPO_ROOT) -> Python:
    package = root / PYTHON_PKG_DIR.relative_to(REPO_ROOT)
    return Python({p.name: p.read_text(encoding="utf-8") for p in sorted(package.glob("*.py"))})


def _optional_annotation(annotation: str) -> bool:
    return "Optional[" in annotation or re.search(r"\bNone\b", annotation) is not None


# ---------------------------------------------------------------------------
# Cases.
# ---------------------------------------------------------------------------


class Case(NamedTuple):
    id: str
    op: str
    call: str
    position: int
    keys: Tuple  # str and int segments under the parameter
    records: Tuple[Tuple[Tuple, str], ...]  # (segments, record) of the root and each nested record on the way
    kind: str  # required | required_nullable
    message: str
    py: Optional[dict]
    variant: str = "null"  # null | omit: the value the case gives the key, `omit` leaving it out


#: The suffix of the `omit` case of a `required` key, beside its `null` case.
OMIT_SUFFIX = " (omit)"


def _path(segments: Sequence) -> str:
    out = ""
    for s in segments:
        out += f"[{s}]" if isinstance(s, int) else (f".{s}" if out else s)
    return out


def _sep(segments: Sequence) -> str:
    return "" if not segments or isinstance(segments[0], int) else "."


def _walk(
    dts: Dts, record: str, at: Tuple, chain: Tuple, stack: Tuple[str, ...], patch: bool = False
) -> Iterator[Tuple]:
    """`(segments, chain, Key)` of every key under `record` at `at`, nested records and the records a nested patch
    names whole included; `chain` is the `(segments, record)` of `record` and each record above it. A `patch`
    record's keys are all optional."""
    chain = chain + ((at, record),)
    for key in (dts.patch_keys(record) if patch else dts.keys(record)).values():
        segments = at + (key.name,)
        yield segments, chain, key
        for ref in dts.refs(key.type) + dts.patch_refs(key.type):
            if ref.name in stack:
                continue
            yield from _walk(
                dts, ref.name, segments + ((0,) if ref.array else ()), chain, stack + (ref.name,), ref.patch
            )


def _py_snake(segments: Sequence) -> Tuple:
    return tuple(s if isinstance(s, int) else snake_case(s) for s in segments)


class PyParam(NamedTuple):
    call: str  # Class.method
    position: int
    name: str
    annotation: str


def py_param(ledger: Ledger, dts: Dts, python: Python, param: Param) -> Optional[PyParam]:
    """The Python parameter that takes what JS parameter `param` takes: same snake name, else the one whose
    annotation names a Python class of a root."""
    calls = _facade_scope().qualified(ledger.entries[param.op], "py", ledger.collections)
    js_cls = param.call.split(".", 1)[0]
    call = next((c for c in calls if c.split(".", 1)[0] == js_cls), calls[0] if calls else None)
    if call is None:
        return None
    func = python.method(*call.split(".", 1))
    if func is None:
        return None
    for index, (name, annotation) in enumerate(func.params):
        if name == snake_case(param.name):
            return PyParam(call, index, name, annotation)
    for index, (name, annotation) in enumerate(func.params):
        if any(python.record(annotation, r.name, dts) for r in param.roots):
            return PyParam(call, index, name, annotation)
    return None


def py_keywords(ledger: Ledger, python: Python, param: Param) -> Optional[Tuple[str, Dict[str, str]]]:
    """`(Class.method, {keyword: annotation})` of the Python method that takes the keys of JS patch parameter
    `param` as keyword arguments, one per key."""
    calls = _facade_scope().qualified(ledger.entries[param.op], "py", ledger.collections)
    js_cls = param.call.split(".", 1)[0]
    call = next((c for c in calls if c.split(".", 1)[0] == js_cls), calls[0] if calls else None)
    func = python.method(*call.split(".", 1)) if call is not None else None
    if func is None:
        return None
    return call, dict(func.params)


def py_chain(python: Python, dts: Dts, annotation: str, chain: Tuple) -> Optional[List[str]]:
    """The Python class of each record of `chain`, the root's named by `annotation` and each nested one by the
    annotation of the Python field that holds it; None once a step has no Python class."""
    out: List[str] = []
    for index, (at, record) in enumerate(chain):
        if index:
            names = [s for s in at if isinstance(s, str)]
            field = python.fields(out[-1]).get(snake_case(names[-1]))
            if field is None:
                return None
            annotation = field[0]
        cls = python.record(annotation, record, dts)
        if cls is None:
            return None
        out.append(cls)
    return out


def build_cases(ledger: Ledger, dts: Dts, header: str, python: Python) -> List[Case]:
    """The required-field cases under each JS parameter that takes records whole: a `required` key has a `null`
    case and an `omit` case, a `required_nullable` key an `omit` case."""
    cases: Dict[str, Case] = {}
    for param in whole_params(ledger, dts, header):
        twin = py_param(ledger, dts, python, param)
        keywords = py_keywords(ledger, python, param) if any(r.patch for r in param.roots) else None
        for root in param.roots:
            start = (0,) if root.array else ()
            for segments, chain, key in _walk(dts, root.name, start, (), (root.name,), root.patch):
                if key.optional:
                    continue
                case_id = f"{param.call} {param.name}{_sep(segments)}{_path(segments)}"
                if len(param.roots) > 1:
                    case_id += f" ({root.name})"
                message = f"{param.call} {param.name}{_sep(segments)}{_path(segments)} is required"
                py = None
                if root.patch:
                    py = _py_keyword_twin(python, dts, keywords, segments, chain, key)
                classes = py_chain(python, dts, twin.annotation, chain) if twin is not None and not root.patch else None
                if key.kind == "required" and twin is not None and classes is not None:
                    field = python.fields(classes[-1]).get(snake_case(key.name))
                    if field is not None and not field[1]:
                        py_segments = _py_snake(segments)
                        py = {
                            "call": twin.call,
                            "position": twin.position,
                            "keys": list(py_segments),
                            "records": [
                                {"at": list(_py_snake(at)), "record": rec} for (at, _r), rec in zip(chain, classes)
                            ],
                            "message": f"{twin.call} {twin.name}{_sep(py_segments)}{_path(py_segments)} is required",
                        }
                if key.kind == "required_nullable":
                    cases[case_id] = Case(
                        case_id, param.op, param.call, param.position, segments, chain, key.kind, message, None, "omit"
                    )
                    continue
                cases[case_id] = Case(
                    case_id, param.op, param.call, param.position, segments, chain, key.kind, message, py
                )
                # Python has no omitted form of a dataclass field, so the omit case has no twin.
                omit_id = case_id + OMIT_SUFFIX
                cases[omit_id] = Case(
                    omit_id, param.op, param.call, param.position, segments, chain, key.kind, message, None, "omit"
                )
    return [cases[k] for k in sorted(cases)]


def _py_patch_chain(python: Python, dts: Dts, annotation: str, chain: Tuple) -> Optional[List[str]]:
    """`py_chain` where a step may also be the `TypedDict` a Python patch keyword or patch key takes."""
    out: List[str] = []
    for index, (at, record) in enumerate(chain):
        if index:
            names = [s for s in at if isinstance(s, str)]
            field = python.fields(out[-1]).get(snake_case(names[-1]))
            if field is None:
                return None
            annotation = field[0]
        cls = python.record(annotation, record, dts) or python.typed_dict(annotation, record)
        if cls is None:
            return None
        out.append(cls)
    return out


def _py_keyword_twin(
    python: Python, dts: Dts, keywords: Optional[Tuple[str, Dict[str, str]]], segments: Tuple, chain: Tuple, key: Key
) -> Optional[dict]:
    """The Python twin of a case under a patch parameter whose Python method takes each patch key as a keyword
    argument: the keyword names the patch's top key, and the records below it are installed under that keyword."""
    if keywords is None or key.kind != "required" or len(chain) < 2:
        return None
    call, params = keywords
    py_segments = _py_snake(segments)
    keyword = py_segments[0]
    annotation = params.get(keyword)
    if annotation is None:
        return None
    classes = _py_patch_chain(python, dts, annotation, chain[1:])
    if classes is None:
        return None
    field = python.fields(classes[-1]).get(snake_case(key.name))
    if field is None or field[1]:
        return None
    rest = py_segments[1:]
    return {
        "call": call,
        "keyword": keyword,
        "keys": list(rest),
        "records": [{"at": list(_py_snake(at))[1:], "record": rec} for (at, _r), rec in zip(chain[1:], classes)],
        "message": f"{call} {keyword}{_sep(rest)}{_path(rest)} is required",
    }


def render_cases(cases: Sequence[Case]) -> str:
    rows = []
    for case in cases:
        rows.append(
            {
                "id": case.id,
                "op": case.op,
                "call": case.call,
                "position": case.position,
                "keys": list(case.keys),
                "records": [{"at": list(at), "record": record} for at, record in case.records],
                "case": case.variant,
                "message": case.message,
                "py": case.py,
            }
        )
    doc = {
        "note": (
            "Generated by tools/api/gen_required_field_cases.py from tools/api/names.yaml, src/c_api/formulon_c.h, "
            "src/wasm/formulon.d.ts and the Python package; do not edit. A required field of a whole input record "
            "given null (case `null`) or left out (case `omit`; a field whose null is a value has only this one) is a "
            "TypeError worded `message`. Each case calls `call` with argument `position` built from the baselines of "
            "tools/api/required_field_baselines.json: the root record's, with each nested record of `records` "
            "installed at its `at` keys, then `keys` nulled or deleted. `py` is the Python twin (None at `keys`, "
            "`records` naming Python classes), or null where Python has no such case."
        ),
        "cases": rows,
    }
    return json.dumps(doc, indent=2, ensure_ascii=False) + "\n"


# ---------------------------------------------------------------------------
# Completeness of the C side.
# ---------------------------------------------------------------------------


def _field_rows(ledger: Ledger) -> Dict[str, List[dict]]:
    """`{C struct: [field rows]}` of the ledger's `kind: field` entries, by the C type of the row's record: a row
    on a read twin places the same C field as one on its input record."""
    out: Dict[str, List[dict]] = {}
    for key, entry in ledger.entries.items():
        if isinstance(entry, dict) and entry.get("kind") == "field":
            record = ledger.entries.get(entry.get("record") or "")
            if isinstance(record, dict) and isinstance(record.get("c"), str):
                out.setdefault(record["c"], []).append(dict(entry, _key=key))
    return out


#: The typedef of a release callback, which frees state a binding passed through a `void*`.
_FREE_CB_RE = re.compile(r"fm_\w+_free_cb")

#: C abbreviations and the d.ts words they stand for (`operator` is a C++ keyword).
_C_WORDS = {"val": "value", "dyn": "dynamic", "op": "operator"}


def _words(name: str) -> List[str]:
    return [_C_WORDS.get(w, w) for w in name.split("_")]


def _array_fields(header: str) -> Dict[str, Set[str]]:
    """`{C struct: fields declared as fixed arrays}`; the header parser drops the bound."""
    out: Dict[str, Set[str]] = {}
    for body, name in re.findall(r"typedef struct(?:\s+\w+)?\s*\{(.*?)\}\s*(fm_\w+_t)\s*;", header, re.S):
        body = re.sub(r"/\*.*?\*/|//[^\n]*", "", body, flags=re.S)
        out[name] = set(re.findall(r"(\w+)\s*\[\s*\w+\s*\]\s*;", body))
    return out


def _pair(struct: str, reached: Sequence[str], dts: Dts) -> Optional[str]:
    """The interface among `reached` the C struct `struct` is read into."""
    for name in reached:
        if dts.records.get(name, {}).get("c") == struct:
            return name
    stem = struct[len("fm_") : -len("_t")]
    for strip in ("", "_spec", "_info"):
        if strip and not stem.endswith(strip):
            continue
        base = stem[: len(stem) - len(strip)] if strip else stem
        pascal = "".join(w[:1].upper() + w[1:] for w in base.split("_"))
        for candidate in (pascal, pascal + "Input"):
            if candidate in reached:
                return candidate
    return None


class _Struct(NamedTuple):
    """A C struct as the derivation rules see it."""

    name: str
    fields: Tuple  # CParam-like: name, ctype, base_type
    arrays: Set[str]  # fields declared as fixed arrays

    def names(self) -> Set[str]:
        return {f.name for f in self.fields}


def _camel(words: Sequence[str]) -> str:
    return camel_case("_".join(words))


def classify_c_field(
    struct: _Struct,
    index: int,
    keys: Dict[str, Key],
    sub_keys,
    read_only: Set[str] = frozenset(),
    params: Set[str] = frozenset(),
    rows: Optional[Dict[str, dict]] = None,
) -> Tuple[Optional[str], Tuple[str, ...]]:
    """`(how, key path)`: how field `index` of `struct` is placed against the interface keys `keys`, and the d.ts
    keys it lands on, outermost first; `(None, ())` when no rule places it. `sub_keys(key)` is the keys of the
    records the d.ts key `key` names (a union's alternatives merged), or `{}`.

    DERIVATION RULES, in order; C words `val`, `dyn` and `op` read as `value`, `dynamic` and `operator`:
    `struct_size`; a `kind: field` row naming the C field (`js:` maps it, a C-only row places it); snake_case to
    camelCase; binding-owned state with no d.ts key, a `void*` or a release callback (a `*_free_cb` typedef);
    a `has_x` mate of a C field or key `x` (or of fields `x_*`); an `x_count` mate of a C field or key
    `x`, `xs` or `x_*`; a read-only key of the record (dotted for nested, flattened with `_`); a JS positional
    parameter of the op (`row` / `col` beside a record); a `fm_cell_rect_t` field on the one key typed `CellRect`;
    `x_row` + `x_col` and `row` + `col` on a key typed `CellAddress`; `first_x` / `last_x` on the key `xs` (`col`
    as `columns`); `len` / `x_len` after its pointer; a field of the sub-record `x` a `has_x` flag guards, bare or
    `x_`-prefixed; reference text (`const char*`) on the one `SheetRect` key no field names; a pointer with an
    `x_count` mate, or a fixed array, on the one array key `xs` (or the one array key) no field names; the longest
    leading words `p` of the field that name a key: a key that names no record is a scalar the binding encodes in
    several fields (`start_cp`, `value_kind` / `value_int`), `p_serial` on a `DateInput` key is the date as a
    serial, and on a record key a rule must place the rest in the record `p` names (a union or sub-record the
    binding flattens), or the field is unclassified.
    """
    field = struct.fields[index]
    name = field.name
    c_fields = struct.names()
    if name == "struct_size":
        return "infra", ()
    row = (rows or {}).get(name)
    if row is not None:
        js = row.get("js")
        if isinstance(js, str) and js in keys:
            return "row", (js,)
        if row.get("surfaces") == ["c"]:
            return "c-only", ()
    words = _words(name)
    camel = _camel(words)
    if camel in keys:
        return "key", (camel,)
    if field.ctype.replace(" ", "") == "void*" or _FREE_CB_RE.fullmatch(field.base_type):
        return "binding-owned", ()
    raw = name.split("_")
    if raw[0] == "has" and len(raw) > 1:
        rest = "_".join(raw[1:])
        if rest in c_fields or _camel(words[1:]) in keys or any(f.startswith(rest + "_") for f in c_fields):
            return "has", ()
    if raw[-1] == "count" and len(raw) > 1:
        rest = "_".join(raw[:-1])
        for candidate in (rest, rest + "s", rest + "es"):
            if candidate in c_fields or camel_case(candidate) in keys:
                return "count", ()
        if any(f.startswith(rest + "_") and f != name for f in c_fields):
            return "count", ()
    if name in read_only:
        return "read-only", ()
    if name in params:
        return "param", ()
    claimed = {_camel(_words(f)) for f in c_fields}
    if field.base_type == "fm_cell_rect_t":
        rect_keys = [k for k, v in keys.items() if re.search(r"\bCellRect\b", v.type)]
        if len(rect_keys) == 1:
            return "rect", (rect_keys[0],)
    address_keys = [k for k, v in keys.items() if re.search(r"\bCellAddress\b", v.type)]
    if raw[-1] in ("row", "col"):
        stem = "_".join(raw[:-1])
        mate = (stem + "_" if stem else "") + ("col" if raw[-1] == "row" else "row")
        if mate in c_fields:
            if stem and camel_case(stem) in keys:
                return "address", (camel_case(stem),)
            if not stem and len(address_keys) == 1:
                return "address", (address_keys[0],)
    if raw[0] in ("first", "last") and len(raw) > 1:
        rest = "_".join(raw[1:])
        mate = ("last_" if raw[0] == "first" else "first_") + rest
        plural = {"col": "columns", "row": "rows"}.get(rest, rest + "s")
        if mate in c_fields and camel_case(plural) in keys:
            return "span", (camel_case(plural),)
    if raw[-1] == "len":
        rest = "_".join(raw[:-1])
        if (rest and rest in c_fields) or (not rest and index > 0 and "*" in struct.fields[index - 1].ctype):
            return "length", ()
    for flag in sorted(c_fields):
        flag_words = flag.split("_")
        if flag_words[0] != "has" or len(flag_words) < 2:
            continue
        sub = _camel(flag_words[1:])
        inner = sub_keys(sub) if sub in keys else {}
        if not inner:
            continue
        spellings = [raw]
        if raw[: len(flag_words) - 1] == flag_words[1:] and len(raw) >= len(flag_words):
            spellings.append(raw[len(flag_words) - 1 :])
        for spelling in spellings:
            nested = _Struct(struct.name, (field._replace(name="_".join(spelling)),), set())
            how, path = classify_c_field(nested, 0, inner, lambda _k: {})
            if how is not None:
                return "sub-record", (sub,) + path
    if field.ctype.replace(" ", "") == "constchar*":
        sheet_keys = [k for k, v in keys.items() if re.search(r"\bSheetRect\b", v.type) and k not in claimed]
        if len(sheet_keys) == 1:
            return "reference", (sheet_keys[0],)
    array_keys = [k for k, v in keys.items() if v.type.rstrip().endswith("[]") and k not in claimed]
    if "*" in field.ctype:
        for cut in range(len(raw) - 1, 0, -1):
            stem = "_".join(raw[:cut])
            if stem + "_count" in c_fields and camel_case(stem + "s") in array_keys:
                return "array", (camel_case(stem + "s"),)
    if name in struct.arrays and len(array_keys) == 1:
        return "array", (array_keys[0],)
    for cut in range(len(words) - 1, 0, -1):
        prefix = _camel(words[:cut])
        if prefix in keys:
            inner = sub_keys(prefix)
            if not inner:
                return "encoded", (prefix,)
            if raw[cut:] == ["serial"] and re.search(r"\bDateInput\b", keys[prefix].type):
                return "date", (prefix,)
            nested = _Struct(struct.name, (field._replace(name="_".join(raw[cut:])),), set())
            how, path = classify_c_field(nested, 0, inner, lambda _k: {})
            if how is not None:
                return "flattened", (prefix,) + path
    return None, ()


def _flattens(struct: CTypedef, keys: Dict[str, Key]) -> bool:
    """Whether every field of `struct` but `struct_size` lands on one of `keys` by name."""
    names = [f.name for f in struct.fields if f.name != "struct_size"]
    return bool(names) and all(_camel(_words(n)) in keys or n.startswith("has_") for n in names)


def _interfaces(dts: Dts, type_text: str) -> List[str]:
    """The interfaces `type_text` names that are no ledger record (an options bag)."""
    out = []
    for part in _split_top(type_text, "|&"):
        part = part.strip()
        if _IDENT_RE.fullmatch(part):
            decl = dts.decl(part)
            if decl is not None and decl.kind == "interface":
                out.append(part)
    return out


def _is_map(type_text: str) -> bool:
    return re.match(r"(?:Readonly)?Map\s*<", type_text.strip()) is not None


def check_completeness(ledger: Ledger, dts: Dts, header: str) -> List[str]:
    """Every field of a whole-record C struct an op takes is placed by a derivation rule or a field row."""
    return _completeness(ledger, dts, header)[0]


def binding_owned_note(owned: Sequence[str]) -> Optional[str]:
    """The line naming the `fm_x_t.f` fields classified binding-owned, None when there are none."""
    return f"required-fields: binding-owned: {', '.join(sorted(owned))}" if owned else None


def _completeness(
    ledger: Ledger, dts: Dts, header: str, owned: Optional[Set[str]] = None
) -> Tuple[List[str], Dict[str, Set[Tuple[str, ...]]]]:
    """The completeness problems, and the interfaces each judged C struct is read into; `owned` collects the
    `fm_x_t.f` fields classified binding-owned."""
    structs, _takes = c_records(header)
    arrays = _array_fields(header)
    rows_by_struct = _field_rows(ledger)
    problems: List[str] = []
    used_rows: Set[str] = set()
    judged: Set[Tuple[str, Tuple[str, ...]]] = set()
    preview_seen = False
    by_op: Dict[str, List[Param]] = {}
    for param in whole_params(ledger, dts, header):
        by_op.setdefault(param.op, []).append(param)

    def reached_from(roots: Sequence[str]) -> List[str]:
        out: List[str] = []
        todo = list(roots)
        while todo:
            name = todo.pop(0)
            if name in out:
                continue
            out.append(name)
            for base, _omitted in dts.bases(name):
                todo.append(base)
            for key in dts.keys(name).values():
                todo.extend(r.name for r in dts.refs(key.type))
        return out

    def merged_keys(interfaces: Sequence[str]) -> Dict[str, Key]:
        out: Dict[str, Key] = {}
        for name in interfaces:
            for key, value in dts.keys(name).items():
                out.setdefault(key, value)
        return out

    def sub_keys_of(keys: Dict[str, Key]):
        def sub(key: str) -> Dict[str, Key]:
            refs = dts.refs(keys[key].type) if key in keys else []
            return merged_keys([r.name for r in refs])

        return sub

    def judge(struct_name: str, interfaces: Tuple[str, ...], positional: Set[str], where: str) -> None:
        nonlocal preview_seen
        if (struct_name, interfaces) in judged:
            return
        judged.add((struct_name, interfaces))
        if struct_name == PREVIEW_EXCEPTION:
            preview_seen = True
            return
        typedef = structs.get(struct_name)
        if typedef is None:
            return
        struct = _Struct(struct_name, tuple(typedef.fields), arrays.get(struct_name, set()))
        keys = merged_keys(interfaces)
        read_only: Set[str] = set()
        for name in interfaces:
            read_only |= {k.replace(".", "_") for k in dts.records.get(name, {}).get("read_only_keys") or ()}
        rows = {row["c"]: row for row in rows_by_struct.get(struct_name, ()) if isinstance(row.get("c"), str)}
        for row_c, row in rows.items():
            if row_c not in struct.names():
                problems.append(f"stale field row {row['_key']}: {struct_name} has no field `{row_c}`")
        label = "|".join(interfaces)
        for index, field in enumerate(struct.fields):
            how, path = classify_c_field(struct, index, keys, sub_keys_of(keys), read_only, positional, rows)
            if how in ("row", "c-only"):
                used_rows.add(rows[field.name]["_key"])
            elif how == "binding-owned" and owned is not None:
                owned.add(f"{struct_name}.{field.name}")
            nested = field.base_type
            if nested not in structs or nested in _OPAQUE_FIELD_TYPES or nested == "fm_cell_rect_t":
                if how is None:
                    problems.append(f"unclassified: {struct_name}.{field.name} ({label}, {where})")
                continue
            target: Optional[str] = None
            if path:
                level = keys
                refs: List[str] = []
                for step in path:
                    refs = [r.name for r in dts.refs(level[step].type)] if step in level else []
                    level = dts.keys(refs[0]) if len(refs) == 1 else {}
                target = _pair(nested, refs, dts) or (refs[0] if len(refs) == 1 else None)
            if target is None and how is None:
                # A sub-record the interface extends, or one the binding flattens into the interface's own keys.
                bases = [b for name in interfaces for b, _o in dts.bases(name)]
                target = next((b for b in bases if _pair(nested, [b], dts)), None)
                if target is None and _flattens(typedef_of(nested), keys):
                    target = interfaces[0]
                if target is None:
                    problems.append(f"unclassified: {struct_name}.{field.name} ({label}, {where})")
                    continue
            if target is not None:
                judge(nested, (target,), set(), where)

    def typedef_of(name: str) -> CTypedef:
        return structs[name]

    for op, op_params in sorted(by_op.items()):
        positional: Set[str] = set()
        maps = False
        op_roots: List[str] = []
        for call in _facade_scope().qualified(ledger.entries[op], "js", ledger.collections):
            cls, method = call.split(".", 1)
            member = dts.methods(cls).get(method)
            if member is None:
                continue
            positional |= {snake_case(name) for name, _type in member.params}
            maps = maps or any(_is_map(t) for _n, t in member.params)
            for _name, type_text in member.params:
                for ref in [r.name for r in dts.refs(type_text)] or _interfaces(dts, type_text):
                    if ref not in op_roots:
                        op_roots.append(ref)
        reached = reached_from(op_roots)
        unpaired: List[str] = []
        paired: Set[str] = set()
        for struct_name in op_params[0].c_structs:
            if struct_name == PREVIEW_EXCEPTION:
                preview_seen = True
                continue
            interface = _pair(struct_name, reached, dts)
            if interface is None:
                unpaired.append(struct_name)
                continue
            paired.add(interface)
            judge(struct_name, (interface,), positional, op)
        # The one struct no name pairs is read from the op's parameter types no other struct took: one interface,
        # or the alternatives of one union parameter.
        free = tuple(r for r in op_roots if r not in paired)
        for struct_name in unpaired:
            fields = [f for f in structs[struct_name].fields if f.name != "struct_size"]
            if maps and len(fields) == 2:
                continue  # one entry of a JS `Map` parameter: its key and its value
            if len(unpaired) == 1 and free:
                judge(struct_name, free, positional, op)
            else:
                problems.append(f"unclassified: {struct_name} ({op}): no interface of the op is read into it")
    if not preview_seen or PREVIEW_EXCEPTION not in structs:
        problems.append(f"stale exception: {PREVIEW_EXCEPTION} is no longer a whole record an op takes")
    pairs: Dict[str, Set[Tuple[str, ...]]] = {}
    for struct_name, interfaces in judged:
        pairs.setdefault(struct_name, set()).add(interfaces)
    return problems, pairs


# ---------------------------------------------------------------------------
# Agreement of the d.ts and Python.
# ---------------------------------------------------------------------------


def _record_pairs(ledger: Ledger, dts: Dts, header: str, python: Python) -> Dict[Tuple[str, str], str]:
    """`{(JS record, Python class): where}` of every record a whole parameter reaches, paired through the
    Python annotations."""
    out: Dict[Tuple[str, str], str] = {}
    for param in whole_params(ledger, dts, header):
        twin = py_param(ledger, dts, python, param)
        if twin is None:
            continue
        for root in param.roots:
            start = (0,) if root.array else ()
            for _segments, chain, _key in _walk(dts, root.name, start, (), (root.name,), root.patch):
                classes = py_chain(python, dts, twin.annotation, chain) or []
                for (_at, record), cls in zip(chain, classes):
                    out.setdefault((record, cls), param.call)
    return out


def _literal_value(type_text: str) -> Optional[str]:
    """The Python spelling of a d.ts type that is one literal: `typeof E.M` as `E.M_UPPER`, `'x'` as `'x'`."""
    text = type_text.strip()
    match = re.fullmatch(r"typeof\s+(\w+)\.(\w+)", text)
    if match:
        return f"{match.group(1)}.{snake_case(match.group(2)).upper()}"
    match = re.fullmatch(r"'([^'\\]*)'|\"([^\"\\]*)\"", text)
    return repr(next(g for g in match.groups() if g is not None)) if match else None


def check_agreement(
    ledger: Ledger, dts: Dts, header: str, python: Python, pairs: Optional[Dict[Tuple[str, str], str]] = None
) -> List[str]:
    """A d.ts required key is a Python field with no default, a required-nullable one `Optional` with no
    default, an optional one a field with a default; a one-literal key the Python class fixes is checked for the
    same value instead. `pairs` is `_record_pairs` of the tree unless given."""
    problems: List[str] = []
    if pairs is None:
        pairs = _record_pairs(ledger, dts, header, python)
    for (record, cls), where in sorted(pairs.items()):
        fields = python.fields(cls)
        for key in dts.keys(record).values():
            label = f"{record}.{key.name} / {cls}.{snake_case(key.name)} ({where})"
            literal = _literal_value(key.type)
            constant = python.fixed(cls, snake_case(key.name)) if literal is not None else None
            if constant is not None:
                if constant != literal:
                    problems.append(f"{label}: Python fixes {constant}, JavaScript states {key.type.strip()}")
                continue
            field = fields.get(snake_case(key.name))
            if field is None:
                continue
            annotation, has_default = field
            nullable = _optional_annotation(annotation)
            if key.kind == "optional" and not has_default:
                problems.append(f"{label}: optional in the d.ts, no default in Python")
            elif key.kind == "required" and (has_default or nullable):
                problems.append(
                    f"{label}: required in the d.ts, {'a default' if has_default else 'Optional'} in Python"
                )
            elif key.kind == "required_nullable" and (has_default or not nullable):
                problems.append(f"{label}: `T | null` in the d.ts needs `Optional[T]` with no default in Python")
    return problems


# ---------------------------------------------------------------------------
# Generated cases and the pending file.
# ---------------------------------------------------------------------------


def load_pending(path=PENDING) -> Optional[List[dict]]:
    """The pending rows, or None when the file is gone."""
    if not path.exists():
        return None
    return json.loads(path.read_text(encoding="utf-8"))["pending"]


def pending_index(pending: Optional[Sequence[dict]]) -> Set[Tuple[str, str]]:
    return {(row["case"], row["binding"]) for row in pending or ()}


def check_cases(cases: Sequence[Case], pending: Optional[Sequence[dict]], cases_text: Optional[str]) -> List[str]:
    """The committed table is the generated one; each pending row names a case and a binding that has it."""
    problems: List[str] = []
    if cases_text != render_cases(cases):
        problems.append(f"{CASES.name} is stale: run tools/api/gen_required_field_cases.py --write")
    by_id = {c.id: c for c in cases}
    seen: Set[Tuple[str, str]] = set()
    for row in pending or ():
        key = (row.get("case"), row.get("binding"))
        if key in seen:
            problems.append(f"{PENDING.name}: duplicate row {key}")
        seen.add(key)
        case = by_id.get(row.get("case"))
        if row.get("binding") not in BINDINGS:
            problems.append(f"{PENDING.name}: {row.get('case')}: unknown binding {row.get('binding')!r}")
        elif case is None:
            problems.append(f"{PENDING.name}: no case {row.get('case')!r}")
        elif row["binding"] == "py" and case.py is None:
            problems.append(f"{PENDING.name}: {case.id} has no Python case")
    count = len(pending or ())
    if count != PENDING_CEILING:
        problems.append(f"{PENDING.name} holds {count} rows; PENDING_CEILING is {PENDING_CEILING}, set it to {count}")
    return problems


def committed_ceiling() -> Optional[int]:
    """`PENDING_CEILING` as `HEAD` holds it, None where git or the committed file is not there."""
    try:
        text = subprocess.run(
            ["git", "show", f"HEAD:{Path(__file__).resolve().relative_to(REPO_ROOT.resolve()).as_posix()}"],
            cwd=REPO_ROOT,
            capture_output=True,
            text=True,
            check=False,
        ).stdout
    except (OSError, ValueError):
        return None
    match = re.search(r"^PENDING_CEILING = (\d+)$", text, re.M)
    return int(match.group(1)) if match else None


def check_ceiling(committed: Optional[int]) -> List[str]:
    """`PENDING_CEILING` is no higher than the committed one."""
    if committed is not None and PENDING_CEILING > committed:
        return [f"PENDING_CEILING rose from {committed} to {PENDING_CEILING}; it only goes down"]
    return []


# ---------------------------------------------------------------------------
# Reader kind, input interfaces, Python record guard.
# ---------------------------------------------------------------------------

_WASM_REQUIRED_RE = re.compile(r"^required_\w+$")
_NATIVE_REQUIRED_RE = re.compile(r"^(?:Read)?Required\w+$")
#: Checks that refuse an absent or `null` value read into a variable first: `<check>(value, ...)`.
_WASM_VALUE_CHECKS = ("require_array", "require_object", "js_pull_range")
_NATIVE_VALUE_CHECKS = ("RequiredArray", "RequiredObject", "ReadRequiredCellRect")
#: An explicit refusal of an omitted value: `if (... v.isUndefined()) { r.fail_required(...); }`, or of an omitted
#: or `null` one: `if (IsNullish(v)) { r.FailRequired(...); }`, `if (!js_value_present(v)) { r.fail_required(...); }`.
_UNDEFINED_REFUSAL = r"(?:\b%(v)s\.(?:isUndefined|IsUndefined)\(\)|(?:\bIsNullish|!js_value_present)\(%(v)s\))\)\s*\{?\s*[\w.>-]*(?:fail_required|FailRequired)\("

#: Calls that write a key of a JS object, or take a key only as a message path or message, rather than read it.
_WRITERS = frozenset(
    {
        "Set",
        "set",
        "js_set_cstr",
        "js_set_cstr_fields",
        "js_set_cstr_or_null",
        "js_set_cstr_or_null_fields",
        "js_set_present_or_null",
        "js_set_unless_absent",
        "field_path",
        "element_path",
        "is_array",
        "length",
        "ThrowArgumentTypeError",
    }
)


def _binding_of(path: str) -> str:
    return "native" if path.startswith("src/node_addon/") else "wasm"


def _enclosing_call(body: str, at: int) -> Tuple[int, str]:
    """The opening bracket index of the innermost call or subscript around `body[at]`, and the call's name (`"[]"`
    for a subscript); `(-1, "")` at statement level. A brace initializer list is looked through."""
    depth, i = 0, at - 1
    while i >= 0:
        c = body[i]
        if c in ")]}":
            depth += 1
        elif c in "([":
            if depth == 0:
                break
            depth -= 1
        elif c == "{" and depth > 0:
            depth -= 1
        elif c == ";" and depth == 0:
            return -1, ""
        i -= 1
    if i < 0:
        return -1, ""
    if body[i] == "[":
        return i, "[]"
    name = re.search(r"([A-Za-z_]\w*)\s*$", body[:i])
    return i, name.group(1) if name else ""


def _refused_read(body: str, at: int, binding: str) -> bool:
    """Whether the read of the key literal at `body[at]` refuses an absent value: a required reader or a required
    check encloses it, or the value it is read into is handed to a required check or refused when undefined."""
    pattern = _NATIVE_REQUIRED_RE if binding == "native" else _WASM_REQUIRED_RE
    checks = _NATIVE_VALUE_CHECKS if binding == "native" else _WASM_VALUE_CHECKS
    i = at
    while True:
        i, name = _enclosing_call(body, i)
        if i < 0:
            break
        if pattern.match(name) or name in checks:
            return True
        i = body.rfind(name, 0, i) if name and name != "[]" else i
    statement = body[max(body.rfind(";", 0, at), body.rfind("{", 0, at), body.rfind("}", 0, at)) + 1 : at]
    assigned = re.search(r"\b(\w+)\s*=\s*[^=]*$", statement)
    if assigned is None:
        return False
    var = re.escape(assigned.group(1))
    rest = body[at:]
    if re.search(r"\b(?:%s)\(\s*(?:\w+\s*,\s*)?%s\b" % ("|".join(checks), var), rest):
        return True
    return re.search(_UNDEFINED_REFUSAL % {"v": var}, rest) is not None


def check_reader_kind(
    ledger: Ledger,
    dts: Dts,
    header: str,
    cases: Sequence[Case],
    pending: Set[Tuple[str, str]],
    sources: Optional[Dict[str, str]] = None,
) -> List[str]:
    """A WASM / native function that names a judged C struct reads each required literal key of its interfaces
    through a required reader, once no case of that key is pending on the binding."""
    if sources is None:
        sources = {}
        for root, suffixes in (("src/node_addon", (".cc", ".h")), ("src/wasm", (".cpp", ".h"))):
            for path in sorted((REPO_ROOT / root).rglob("*")):
                if path.suffix in suffixes:
                    sources[path.relative_to(REPO_ROOT).as_posix()] = path.read_text(encoding="utf-8")
    _problems, pairs = _completeness(ledger, dts, header)
    open_keys: Dict[Tuple[str, str, str], bool] = {}
    for case in cases:
        if case.kind != "required":
            continue
        record = case.records[-1][1]
        for binding in ("wasm", "native"):
            slot = (record, case.keys[-1], binding)
            open_keys[slot] = open_keys.get(slot, True) and (case.id, binding) not in pending
    problems: List[str] = []
    exempt = set(_PATCH_READS_EXEMPT)
    for path, text in sorted(sources.items()):
        if path in exempt:
            continue
        binding = _binding_of(path)
        for fn in _functions(path, text):
            named = {t for t in re.findall(r"\bfm_\w+_t\b", fn.text) if t in pairs}
            for struct_name in sorted(named):
                for interfaces in sorted(pairs[struct_name]):
                    for record in interfaces:
                        for key in dts.keys(record).values():
                            if key.kind != "required" or not open_keys.get((record, key.name, binding), False):
                                continue
                            reads = []
                            for match in re.finditer(r'"%s"' % re.escape(key.name), fn.body):
                                call = _enclosing_call(fn.body, match.start())[1]
                                if call not in _WRITERS:
                                    reads.append((call, _refused_read(fn.body, match.start(), binding)))
                            if reads and not any(refused for _, refused in reads):
                                problems.append(
                                    f"{path}:{fn.line}: {fn.short} reads required {record}.{key.name} through "
                                    f"{reads[0][0] or 'a subscript'}, not a required reader"
                                )
    return sorted(set(problems))


def check_input_readonly(ledger: Ledger, dts: Dts) -> List[str]:
    """An input record's interface carries no `readonly` member: `readonly` marks results (rule 31)."""
    problems = []
    for name, entry in sorted(dts.records.items()):
        if entry.get("role") != "input":
            continue
        decl = dts.decl(name)
        if decl is None or decl.kind != "interface":
            continue
        for member in decl.members:
            if member.readonly and not member.is_method:
                problems.append(f"{name}.{member.name}: an input interface member is not readonly")
    return problems


def check_python_guard(
    ledger: Ledger, dts: Dts, header: str, python: Python, cases: Sequence[Case], pending: Set[Tuple[str, str]]
) -> List[str]:
    """Every Python op that takes a record whole reaches `_require_record`, once none of its cases is pending on
    `py`."""
    open_calls: Dict[str, bool] = {}
    for case in cases:
        if case.py is not None:
            call = case.py["call"]
            open_calls[call] = open_calls.get(call, True) and (case.id, "py") not in pending
    problems = []
    for call, is_open in sorted(open_calls.items()):
        if is_open and not python.reaches_require_record(call):
            problems.append(f"{call}: takes a record whole and does not reach _require_record")
    return problems


def unguarded_python_calls(cases: Sequence[Case], python: Python) -> List[str]:
    """The Python ops with a case that do not reach `_require_record`, pending or not."""
    calls = sorted({c.py["call"] for c in cases if c.py is not None})
    return [call for call in calls if not python.reaches_require_record(call)]


# ---------------------------------------------------------------------------
# Entry point.
# ---------------------------------------------------------------------------


def check_required_fields() -> List[str]:
    ledger = load_ledger()
    header = _read(CAPI_HEADER)
    dts = Dts(_read(WASM_DTS), ledger)
    python = load_python()
    cases = build_cases(ledger, dts, header, python)
    pending_rows = load_pending()
    pending = pending_index(pending_rows)
    cases_text = CASES.read_text(encoding="utf-8") if CASES.exists() else None
    problems: List[str] = []
    owned: Set[str] = set()
    problems += _completeness(ledger, dts, header, owned)[0]
    note = binding_owned_note(sorted(owned))
    if note is not None:
        _NOTES.append(note)
    problems += check_agreement(ledger, dts, header, python)
    problems += check_cases(cases, pending_rows, cases_text)
    committed = committed_ceiling()
    if committed is None:
        _SKIPPED.append(
            "required-fields: no committed PENDING_CEILING to compare against (no git, or the file is not in HEAD)"
        )
    problems += check_ceiling(committed)
    problems += check_reader_kind(ledger, dts, header, cases, pending)
    problems += check_input_readonly(ledger, dts)
    problems += check_python_guard(ledger, dts, header, python, cases, pending)
    return [f"required-fields: {p}" for p in problems]
