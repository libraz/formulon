//
// Storage-prefix normalization for formula text.
//
// Excel stores post-2007 / dynamic-array function names and LET / LAMBDA
// parameter names with hidden storage prefixes so that older Excel
// versions do not mis-evaluate them:
//
//   * `_xlfn.`        — post-2007 functions (IFS, TEXTJOIN, CONCAT, LET,
//                       XLOOKUP, SEQUENCE, ...).
//   * `_xlfn._xlws.`  — the subset of the above that are worksheet-only
//                       dynamic-array functions (FILTER, SORT, ...).
//   * `_xlws.`        — a legacy standalone worksheet marker.
//   * `_xlpm.`        — LET / LAMBDA parameter names.
//   * `_xlop.`        — an optional LAMBDA parameter's declaration, shown
//                       `[name]`.
//   * `_xleta.`       — a built-in function named as a value (`TYPE(SUM)`).
//
// Excel's formula bar shows the names WITHOUT these prefixes. Formulon's
// public `formula_text` (surfaced through every binding) must match the
// formula bar, and the evaluator / parser reason over the canonical
// names, so the prefixes are stripped at ingestion. `strip_storage_prefixes`
// removes them from a stored formula string, leaving string literals
// untouched.

#ifndef FORMULON_PARSER_FORMULA_PREFIX_H_
#define FORMULON_PARSER_FORMULA_PREFIX_H_

#include <array>
#include <cstddef>
#include <string>
#include <string_view>

#include "parser/reference.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {

/// Index of the `quote` closing the run opened at `pos`, where a doubled
/// `quote` is literal; `npos` when the run is unterminated.
inline std::size_t quoted_run_close(std::string_view s, std::size_t pos, char quote) noexcept {
  for (std::size_t j = pos + 1; j < s.size(); ++j) {
    if (s[j] == quote) {
      if (j + 1 >= s.size() || s[j + 1] != quote) {
        return j;
      }
      ++j;
    }
  }
  return std::string_view::npos;
}

/// The index just past the run opened at `pos`; the end of `s` when it is
/// unterminated.
inline std::size_t quoted_run_end(std::string_view s, std::size_t pos, char quote) noexcept {
  const std::size_t close = quoted_run_close(s, pos, quote);
  return close == std::string_view::npos ? s.size() : close + 1;
}

/// Appends the quoted run opened at `pos` to `out`; returns the index past it.
inline std::size_t CopyQuotedRun(std::string_view s, std::size_t pos, char quote, std::string& out) {
  const std::size_t end = quoted_run_end(s, pos, quote);
  out.append(s.substr(pos, end - pos));
  return end;
}

/// Copies the string or quoted name opened at `s[pos]` or, between brackets, a `'` escape pair, where `"` is a name
/// character; false when `s[pos]` starts neither.
inline bool copy_quoted_or_escaped(std::string_view s, bool in_brackets, std::size_t& pos, std::string& out) {
  const char c = s[pos];
  if (in_brackets ? c != '\'' : c != '"' && c != '\'') {
    return false;
  }
  if (in_brackets) {
    out.append(s.substr(pos, 2U));
    pos += 2U;
  } else {
    pos = CopyQuotedRun(s, pos, c, out);
  }
  return true;
}

/// Appends `inner`, the text between a quoted run's delimiters, with each
/// doubled `quote` collapsed to one.
inline void append_unquoted(std::string_view inner, char quote, std::string& out) {
  for (std::size_t k = 0; k < inner.size(); ++k) {
    out.push_back(inner[k]);
    if (inner[k] == quote) {
      ++k;
    }
  }
}

/// Storage prefix of a LET / LAMBDA parameter name.
inline constexpr std::string_view kParamPrefix = "_xlpm.";
/// Storage prefix of an optional LAMBDA parameter's declaration.
inline constexpr std::string_view kOptionalParamPrefix = "_xlop.";
/// Storage prefix of a cell-shaped defined name.
inline constexpr std::string_view kNamePrefix = "_xlnm.";
/// Storage prefix of a post-2007 function name.
inline constexpr std::string_view kFnPrefix = "_xlfn.";
/// Storage prefix of a legacy standalone worksheet-function marker.
inline constexpr std::string_view kWsPrefix = "_xlws.";
/// Storage prefix of a worksheet-only dynamic-array function name.
inline constexpr std::string_view kFnWsPrefix = "_xlfn._xlws.";
/// Storage prefix of a built-in function named as a value.
inline constexpr std::string_view kEtaPrefix = "_xleta.";
/// Storage prefix of a call to a user-defined (unknown) function.
inline constexpr std::string_view kUdfPrefix = "_xludf.";
/// Storage prefix of a call to an add-in function.
inline constexpr std::string_view kXllPrefix = "_xll.";
/// Storage calls that stand for the `@x` and `x#` operators.
inline constexpr std::string_view kSingleFn = "SINGLE";
inline constexpr std::string_view kAnchorArrayFn = "ANCHORARRAY";
/// Storage calls of the LET and LAMBDA special forms.
inline constexpr std::string_view kLetFn = "LET";
inline constexpr std::string_view kLambdaFn = "LAMBDA";

/// True when `c` can continue an identifier (letters, digits, `_`, `.`, `?`,
/// plus any non-ASCII UTF-8 byte, matching the tokenizer's identifier
/// rule closely enough for boundary detection). `?` never starts one; Excel
/// accepts it anywhere after the first character (`Zzq?(1)`, `A?B`, `x?`).
inline bool formula_prefix_is_ident_byte(char c) noexcept {
  return strings::is_ascii_alpha(c) || strings::is_ascii_digit(c) || c == '_' || c == '.' || c == '?' ||
         static_cast<unsigned char>(c) >= 0x80;
}

/// The index just past the identifier-byte run starting at `pos`.
inline std::size_t ident_run_end(std::string_view s, std::size_t pos) noexcept {
  while (pos < s.size() && formula_prefix_is_ident_byte(s[pos])) {
    ++pos;
  }
  return pos;
}

/// True when an identifier in `formula` without a storage prefix equals, ignoring
/// case, the bare part of an `_xlpm.` / `_xlop.` name in it (`LET(_xlpm.LE,5,LE:NA())`,
/// where the bare `LE` is a column): dropping the prefixes would merge the two.
/// A bare call whose name `builtin_call` accepts calls the built-in whatever
/// the formula binds (`LET(_xlpm.Abs,...,ABS(-5))`), so it is no such spelling.
bool spells_bound_name_bare(std::string_view formula, bool (*builtin_call)(std::string_view));

/// Removes Excel's `_xlfn._xlws.` / `_xlfn.` / `_xlws.` / `_xlpm.` / `_xleta.`
/// storage prefixes from `formula`, returning the canonical (formula-bar) form.
///
/// The removal is applied only OUTSIDE double-quoted string literals (so a
/// literal such as `"cost _xlfn. note"` is preserved verbatim), and only
/// when the prefix starts at an identifier boundary — i.e. the byte before
/// it does not itself continue an identifier — so a defined name that
/// merely embeds the letters (`foo_xlfn.bar`) is not disturbed. A leading
/// `=` and every other character pass through unchanged, so the transform
/// is safe to run on an already-canonical formula (it is a no-op there).
///
/// With `known`, a function prefix (`_xlfn.`, `_xlfn._xlws.`, `_xlws.`) is
/// removed only before a name `known` accepts: Excel keeps it on a name it
/// does not recognise (`_xlfn.FOOBAR(1)` stays so in the formula bar and the
/// file), and the writers re-apply it only to the names they know. `_xleta.`
/// always goes, and so does `_xlpm.` unless the identifier run after it is
/// A1 cell-shaped (`_xlpm.B1`), which keeps it so it cannot read as a cell,
/// or the formula also spells a bound name without it (`LET(_xlpm.LE,5,LE:NA())`,
/// where the bare `LE` is a column), which keeps every `_xlpm.` in it.
/// `_xlop.b` becomes the bracketed declaration `[b]` (`[_xlpm.b]` when either
/// rule keeps the prefix). `builtin_call` is `spells_bound_name_bare`'s test of a
/// bare call; a caller stripping a lone name passes neither predicate.
std::string strip_storage_prefixes(std::string_view formula, bool (*known)(std::string_view) = nullptr,
                                   bool (*builtin_call)(std::string_view) = nullptr);

/// `name` without its `_xlpm.` / `_xlnm.` prefix (ASCII case-insensitive)
/// when the rest is A1 cell-shaped (`_xlpm.B1` -> `B1`); `name` otherwise.
std::string_view cell_shaped_name_bare(std::string_view name) noexcept;

/// `name` without one leading `_xlpm.` (ASCII case-insensitive); `name`
/// otherwise. The hidden `_xlpm.` / `_xlop.` name of a binding is the prefix
/// plus this.
std::string_view param_name_unprefixed(std::string_view name) noexcept;

/// True when `a` and `b` are one LET / LAMBDA parameter: the identity defined
/// and unknown names share (`sheet_names::write_collides`: case, width and kana).
bool same_param_name(std::string_view a, std::string_view b) noexcept;

/// The formula-bar spelling of one stored name: without `_xlpm.`, and without
/// `_xlnm.` when the rest is A1 cell-shaped.
std::string_view display_name_bare(std::string_view name) noexcept;

/// The prefix `cell_shaped_name_bare` drops, spelled `_xlpm.` or `_xlnm.`
/// in lower case; empty when it drops none.
std::string_view cell_shaped_name_prefix(std::string_view name) noexcept;

/// The formula-bar spelling of the prefixed names in model text: outside
/// string literals and quoted sheet names, at an identifier boundary,
/// `_xlnm.X` becomes `'X'` for a cell-shaped `X` (`Sheet1!_xlnm.B1` ->
/// `Sheet1!'B1'`), any other `_xlnm.X` outside a structured reference becomes
/// `X` (`_xlnm.Print_Area` -> `Print_Area`), `_xlpm.X` becomes `X` outside a
/// structured reference (`LET(_xlpm.LE,5,LE:NA())` shows as Excel's
/// `LET(LE,5,LE:NA())`, which entry refuses), and a call `_xludf.F(` shows as
/// `F(`. Every other byte is copied.
std::string spell_names_for_display(std::string_view formula);

/// Stored `<f>` text with each bare call to a name `reads_as_udf` accepts
/// spelled `_xludf.NAME(` (upper case): outside string literals, quoted sheet
/// names and brackets, at an identifier boundary, an unprefixed identifier
/// directly followed by `(`. Excel reads such a call as a user-defined
/// function rather than the built-in of that name.
std::string spell_bare_calls_as_udf(std::string_view formula, bool (*reads_as_udf)(std::string_view));

/// Stored `<f>` text with each parenthesised callee `(_xludf.NAME)(` whose
/// `NAME` `is_builtin` accepts spelled `(NAME)(`, as Excel shows the form it
/// saves a built-in's bare name called as a value in (`(SUM)(1)` is stored
/// `(_xludf.SUM)(1)`). Outside string literals, quoted sheet names and
/// brackets; every other byte is copied. Takes `stored` by value and hands it
/// back unchanged when it holds no `_xludf.`, so a load pays nothing for the
/// common case.
std::string spell_udf_callees_as_builtin(std::string stored, bool (*is_builtin)(std::string_view));

/// Respells each one-argument call to `SINGLE` / `ANCHORARRAY` / `_TRO_*` in
/// `formula` (a leading `=` optional) as the `@x` / `x#` / `A1:.A10` operator
/// Excel's formula bar shows for it, copying every other character verbatim. Returns `formula`
/// unchanged when it holds none or does not parse.
std::string spell_storage_operators(std::string_view formula);

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_FORMULA_PREFIX_H_
