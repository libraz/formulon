"""Enumerator extraction from C, C++ and TypeScript enum bodies."""

from __future__ import annotations

import re
from typing import Dict, List, Optional

# ---------------------------------------------------------------------------
# Check 5: src/wasm/formulon.d.ts enum tables (`export const X: Readonly<{...}>`) <-> their C/C++
#          source enum. embind never registers these as a real `enum_<T>`
#          (that would cost WASM size for values only ever crossing the
#          boundary as plain numbers); the `.d.ts` copy is therefore the
#          sole place the JS-visible ordinals live, and nothing enforces
#          that it still matches the source enum after a reorder / insert.
# ---------------------------------------------------------------------------

_ENUM_BODY_COMMENT_RE = re.compile(r"//[^\n]*|/\*.*?\*/", re.DOTALL)
_ENUM_MEMBER_RE = re.compile(r"([A-Za-z_][A-Za-z0-9_]*)\s*(?:=\s*(-?(?:0[xX][0-9a-fA-F]+|\d+)))?\s*$")


def _parse_enum_body(body: str) -> Optional[List[int]]:
    """Parses a brace-delimited enumerator list into its ordinal values.

    Handles both explicit `Name = N` members and implicit sequential
    values (each unset member is one more than the previous value, C/C++/TS
    enum semantics). Returns `None` if a member's initializer is not a
    literal integer (e.g. it references another constant) -- the caller
    should skip comparison in that case rather than mis-flag a drift.
    """
    body = _ENUM_BODY_COMMENT_RE.sub("", body)
    values: List[int] = []
    next_value = 0
    for part in body.split(","):
        part = part.strip()
        if not part:
            continue
        match = _ENUM_MEMBER_RE.match(part)
        if not match:
            return None
        literal = match.group(2)
        if literal is not None:
            next_value = int(literal, 0)
        values.append(next_value)
        next_value += 1
    return values


def _extract_c_typedef_enum(text: str, type_name: str) -> Optional[List[int]]:
    # `[^}]*` (rather than a non-greedy `.*?`) deliberately cannot cross a
    # `}` boundary, so a search starting at an *earlier*, unrelated
    # `typedef enum { ... }` block cannot skip past its own close brace
    # and accidentally splice in a later block that happens to close with
    # this `type_name`.
    match = re.search(r"typedef enum\s*\{([^}]*)\}\s*" + re.escape(type_name) + r"\s*;", text, re.DOTALL)
    if not match:
        return None
    return _parse_enum_body(match.group(1))


def _extract_c_typedef_enum_members(text: str, type_name: str) -> Optional[Dict[str, int]]:
    """The name -> value sibling of `_extract_c_typedef_enum`, in declaration order."""
    match = re.search(r"typedef enum\s*\{([^}]*)\}\s*" + re.escape(type_name) + r"\s*;", text, re.DOTALL)
    return None if match is None else _parse_enum_members(match.group(1))


def _parse_enum_members(body: str) -> Optional[Dict[str, int]]:
    """`_parse_enum_body` keeping each member's name."""
    values: Dict[str, int] = {}
    next_value = 0
    for part in _ENUM_BODY_COMMENT_RE.sub("", body).split(","):
        part = part.strip()
        if not part:
            continue
        match = _ENUM_MEMBER_RE.match(part)
        if not match:
            return None
        if match.group(2) is not None:
            next_value = int(match.group(2), 0)
        values[match.group(1)] = next_value
        next_value += 1
    return values


def norm_member(name: str) -> str:
    """A member name reduced to its comparable spelling: no underscores, lower case."""
    return name.replace("_", "").lower()


def c_member_keys(names: List[str]) -> Dict[str, str]:
    """Each C enumerator's `norm_member` key once the prefix every member shares is dropped.

    A remainder that starts with a digit keeps the last prefix word (`FM_COMPATIBILITY_VERSION_1` -> `version1`).
    """
    words = [n.split("_") for n in names]
    depth = 0
    if len(names) > 1:
        while all(len(w) > depth + 1 for w in words) and len({tuple(w[: depth + 1]) for w in words}) == 1:
            depth += 1
    keys: Dict[str, str] = {}
    for name, parts in zip(names, words):
        cut = depth if len(names) > 1 else max(len(parts) - 1, 0)
        if cut and parts[cut][:1].isdigit():
            cut -= 1
        keys[name] = norm_member("".join(parts[cut:]))
    return keys


def cpp_member_key(name: str) -> str:
    """A scoped enumerator's `norm_member` key, without the `k` constant prefix (`kAutoNoTable` -> `autonotable`)."""
    return norm_member(name[1:] if re.match(r"k[A-Z0-9]", name) else name)


_TS_UNION_RE = r"^export type {name}\s*=\s*((?:\|?\s*-?\d+\s*)+);"


def _extract_ts_union(text: str, name: str) -> Optional[List[int]]:
    """The ordinals of `export type Name = 0 | 1 | ...`, single- or multi-line, or `None`."""
    match = re.search(_TS_UNION_RE.format(name=re.escape(name)), text, re.MULTILINE)
    return None if match is None else [int(v) for v in re.findall(r"-?\d+", match.group(1))]


def _cpp_enum_class_body(text: str, enum_name: str) -> Optional[str]:
    """The brace-delimited enumerator list of a scoped enum, or `None`."""
    match = re.search(
        r"enum class\s+" + re.escape(enum_name) + r"\s*(?::\s*[\w:]+)?\s*\{([^}]*)\}\s*;", text, re.DOTALL
    )
    return match.group(1) if match else None


def _extract_cpp_enum_class(text: str, enum_name: str) -> Optional[List[int]]:
    body = _cpp_enum_class_body(text, enum_name)
    if body is None:
        return None
    return _parse_enum_body(body)


def _extract_ts_enum(text: str, enum_name: str) -> Optional[List[int]]:
    members = _parse_ts_named_enum(text, enum_name)
    return None if members is None else list(members.values())


def _parse_ts_named_enum(text: str, name: str) -> Optional[dict]:
    """Reads a `.d.ts` ordinal table in either idiom used across the two
    declaration files: a TS `export enum` or an `export const` whose type
    is a `Readonly<{...}>` literal."""
    match = re.search(r"export enum\s+" + re.escape(name) + r"\s*\{([^}]*)\}", text, re.DOTALL)
    if match is None:
        match = re.search(r"export const\s+" + re.escape(name) + r"\s*:\s*Readonly<\{([^}]*)\}>", text, re.DOTALL)
    if match is None:
        return None
    body = _ENUM_BODY_COMMENT_RE.sub("", match.group(1))
    members: dict = {}
    next_value = 0
    for part in body.replace(";", ",").split(","):
        part = part.strip()
        if not part:
            continue
        member = re.match(r"([A-Za-z_]\w*)\s*(?:[:=]\s*(-?\d+))?$", part)
        if member is None:
            return None
        if member.group(2) is not None:
            next_value = int(member.group(2))
        members[member.group(1)] = next_value
        next_value += 1
    return members


def _cpp_enum_class_values(text: str, enum_name: str) -> Optional[dict[str, int]]:
    """Parses a scoped enum into a name -> value map.

    The value-only sibling `_extract_cpp_enum_class` compares ordinal
    sequences; this one is for the checks that need to look a member up by
    name. Implicit members take one more than the previous value, as in C++.
    Returns `None` when the enum is absent or a member's initializer is not a
    literal integer, so the caller reports the parse failure rather than a
    false drift.
    """
    raw_body = _cpp_enum_class_body(text, enum_name)
    if raw_body is None:
        return None
    values: dict[str, int] = {}
    next_value = 0
    for part in _ENUM_BODY_COMMENT_RE.sub("", raw_body).split(","):
        part = part.strip()
        if not part:
            continue
        member = _ENUM_MEMBER_RE.match(part)
        if not member:
            return None
        literal = member.group(2)
        if literal is not None:
            next_value = int(literal, 0)
        values[member.group(1)] = next_value
        next_value += 1
    return values
