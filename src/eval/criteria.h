//
// Criterion parsing and matching for the conditional aggregators `COUNTIF`,
// `SUMIF`, and `AVERAGEIF`. The helpers here operate purely on scalar
// `Value`s so they are reusable across the eager dispatcher and the lazy
// range-aware impls in `tree_walker.cpp`.
//
// A criterion is a scalar "predicate template" that Excel compiles out of
// the second argument to `COUNTIF`/`SUMIF`/`AVERAGEIF`. Supported shapes:
//
//   * Bare numeric or boolean: `5`, `TRUE` -> equality comparison against
//     that number (booleans fold to 1.0 / 0.0).
//   * Text with no leading comparator: treated as `Op::Eq` against the text,
//     with DOS-style wildcards (`*`, `?`, `~` escape), except for the exact
//     ASCII-case-insensitive spellings `TRUE` and `FALSE`, which become Bool
//     criteria.
//   * Text with a leading comparator (`<`, `<=`, `>`, `>=`, `<>`, `=`):
//     for Eq / NotEq, an exact ASCII-case-insensitive `TRUE` / `FALSE` RHS is
//     parsed as a Bool criterion; other RHS text is probed as a number (via
//     the `Text` branch of `coerce_to_number`) and, on failure, compared as
//     text (case-insensitive ASCII). Ordering operators always keep those
//     spellings as text.
//   * Blank Value: treated as `Op::Eq` against text "".
//
// Wildcard matching: `?` matches exactly one Unicode codepoint, `*` matches
// any run of codepoints, and `~` escapes the next metacharacter. The matcher
// walks the text codepoint-by-codepoint (including `*` backtracking), so
// multibyte UTF-8 (CJK, emoji) behaves as Excel users expect. The matcher
// itself lives in `wildcard.h`.

#ifndef FORMULON_EVAL_CRITERIA_H_
#define FORMULON_EVAL_CRITERIA_H_

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>

#include "eval/collated_wildcard.h"
#include "eval/collation.h"
#include "excel_profile.h"
#include "value.h"

namespace formulon {
namespace eval {

/// Comparator encoded by a `COUNTIF` / `SUMIF` / `AVERAGEIF` criterion.
///
/// `Eq` is the default when the criterion text carries no leading
/// comparator, and also the representation used for bare numeric / boolean
/// criterion values. The remaining operators correspond to the
/// Excel-visible prefixes `<>`, `<`, `<=`, `>`, `>=`.
enum class CriteriaOp : std::uint8_t {
  Eq,     ///< "=5", "foo", or bare scalar number/bool (no prefix).
  NotEq,  ///< "<>5"
  Lt,     ///< "<5"
  LtEq,   ///< "<=5"
  Gt,     ///< ">5"
  GtEq,   ///< ">=5"
};

/// Parsed form of a `COUNTIF` / `SUMIF` / `AVERAGEIF` criterion.
///
/// Exactly one shape is populated:
///   * `rhs_is_number == true` — numeric comparison. `rhs_number` carries
///     the RHS, `rhs_text` is ignored.
///   * `rhs_is_number == false` — text comparison. `rhs_text` carries the
///     RHS (possibly empty), and `has_wildcard` is true iff the RHS
///     contains an unescaped `*` or `?`.
///
/// The `rhs_text` view may alias the input `Value::text` storage when no
/// rewriting was required, or it may point into the owned `rhs_storage`
/// string when the input needed a comparator prefix stripped. Either way,
/// the view stays valid for the lifetime of the `ParsedCriterion`.
struct ParsedCriterion {
  CriteriaOp op = CriteriaOp::Eq;
  bool rhs_is_number = false;
  double rhs_number = 0.0;
  std::string_view rhs_text;  ///< Valid when `!rhs_is_number`; may be empty.
  bool has_wildcard = false;  ///< Unescaped `*` or `?` present in `rhs_text`.
  /// True when the numeric RHS originated from a Bool criterion (the caller
  /// passed a Bool value, or an Eq / NotEq criterion whose RHS is the exact
  /// ASCII-case-insensitive spelling `TRUE` or `FALSE`). Excel's criterion
  /// matching is type-strict: a Bool criterion matches only Bool cells, and
  /// a Number criterion matches only Number cells. The matcher branches on
  /// this flag in the numeric path.
  bool rhs_from_bool = false;
  /// True when the criterion is an error Value (`COUNTIF(range, #N/A)`) or an
  /// Eq / NotEq text naming one in the active locale (`"#N/A"`, `"<>#N/A"`).
  /// Eq matches cells whose error code equals `rhs_error_code`; NotEq matches
  /// every other cell. Excel 365 does not propagate an error criterion.
  bool rhs_is_error = false;
  ErrorCode rhs_error_code = ErrorCode::NA;
  /// True when the criterion is a picture. Its Eq matches the picture cells
  /// equal to `rhs_picture` (`pictures_equal`), and nothing else.
  bool rhs_is_picture = false;
  PicturePayload rhs_picture{};
  /// True when a plain-text criterion should be interpreted as "cell text
  /// begins with `rhs_text` (case-insensitive)" rather than full equality.
  /// Set by `parse_criterion_dfunc` for D-function criteria per Excel's
  /// documented behavior ("Sm" matches "Smith" / "Smithfield"). Under
  /// `Op::Eq` the matcher uses `case_insensitive_starts_with`; under
  /// `Op::NotEq` it negates the prefix test. Never set by the ordinary
  /// `parse_criterion` used for `COUNTIF` / `SUMIF` / `AVERAGEIF`.
  bool prefix_match = false;
  /// True when the RHS pattern is structurally invalid as an Excel wildcard
  /// criterion and therefore matches no cells (Mac Excel 365 returns 0 for
  /// `COUNTIF(range, "~~")` even when a cell holds a literal `~`). Excel's
  /// `~` only escapes `*` and `?`; any other use renders the entire
  /// pattern malformed, with `Op::Eq` matching nothing and `Op::NotEq`
  /// matching everything (modulo blanks / errors handled upstream).
  bool rhs_invalid_wildcard = false;
  /// True when the criterion was a comparator with nothing after it —
  /// `"="`, `"<>"`, `"<"` and friends. It is what separates `"="` from
  /// `""`: both parse to `Op::Eq` with an empty text RHS, but Excel
  /// treats them differently. `COUNTIF(range, "")` counts blank cells and
  /// zero-length strings alike, while `COUNTIF(range, "=")` counts only
  /// genuinely blank cells. Without this flag the two are the same
  /// criterion and the zero-length strings are miscounted.
  bool rhs_bare_comparator = false;

  // `rhs_text` may alias `rhs_storage` (owning) or the caller-provided
  // `Value::text` view (non-owning). When `rhs_storage` holds the buffer,
  // copying or moving this struct must re-bind `rhs_text` to the new
  // object's own `rhs_storage` — otherwise the view would dangle into the
  // source object's (possibly moved-from) inline SSO buffer. The default
  // compiler-synthesised copy/move would preserve the stale pointer, so
  // we provide explicit special members that check `rhs_text_owns_storage_`
  // and rebind. Without this, `COUNTIF`/`SUMIF`/`AVERAGEIF` aggregators
  // store the parsed criterion in a `unique_ptr` via a prvalue move and
  // silently read zero-length `rhs_text` afterwards.
  ParsedCriterion() = default;
  ParsedCriterion(const ParsedCriterion& other);
  ParsedCriterion(ParsedCriterion&& other) noexcept;
  ParsedCriterion& operator=(const ParsedCriterion& other);
  ParsedCriterion& operator=(ParsedCriterion&& other) noexcept;
  ~ParsedCriterion() = default;

  /// Lazily-computed, profile-folded projection of `rhs_text`, for
  /// `matches_text`'s text-comparison branches (`fold_criteria_text_for_
  /// profile`, preceded by `unescape_literal` for a non-wildcard Eq/NotEq
  /// literal). `rhs_text`, `op`, and `has_wildcard` are fixed once a
  /// criterion is parsed, so a per-cell aggregator loop that matches the
  /// same criterion against a whole range recomputes an unchanging string
  /// on every cell; this cache makes that computation happen at most once
  /// per (criterion, profile, unescape_first) triple. `unescape_first`
  /// distinguishes the two RHS-side computations `matches_text` needs (at
  /// most one of which is ever reached for a given criterion, since it is
  /// selected by `op`/`has_wildcard`, themselves fixed).
  const std::string& cached_folded_rhs(ExcelProfile profile, bool unescape_first) const;

  /// Pre-folded `rhs_text` and its `kCompare` collation query, cached per
  /// (profile, unescape_first) like `cached_folded_rhs`.
  struct CollationRhs {
    std::string prefolded;
    std::optional<CollateQuery> query;
  };
  const CollationRhs& cached_collation_rhs(ExcelProfile profile, bool unescape_first) const;

  /// Wildcard pattern over `cached_folded_rhs(profile, false)` whose literals
  /// compare by `=` collation class, cached per profile.
  const CollatedWildcard& cached_collated_wildcard(ExcelProfile profile) const;

 private:
  /// Owns the re-buffered RHS when the parser needed to strip a comparator
  /// prefix from an interned `Value::text` view. External callers should
  /// not read this directly; use `rhs_text` instead.
  std::string rhs_storage;
  /// True when `rhs_text` was bound to `rhs_storage` (owning branch); used
  /// by the copy/move special members to rebind the view to the new
  /// object's own `rhs_storage`. See comment above.
  bool rhs_text_owns_storage_ = false;

  void rebind_rhs_text() noexcept;
  void copy_parsed_fields_except_storage(const ParsedCriterion& other);
  /// Drops the folded-RHS and collation-key caches.
  void reset_caches() noexcept;

  mutable bool rhs_fold_cached_ = false;
  mutable bool rhs_fold_cache_unescape_first_ = false;
  mutable ExcelProfile rhs_fold_cache_profile_{};
  mutable std::string rhs_fold_cache_;
  mutable bool rhs_key_cached_ = false;
  mutable bool rhs_key_cache_unescape_first_ = false;
  mutable ExcelProfile rhs_key_cache_profile_{};
  mutable CollationRhs rhs_key_cache_;
  mutable ExcelProfile rhs_wildcard_cache_profile_{};
  mutable std::optional<CollatedWildcard> rhs_wildcard_cache_;

  friend ParsedCriterion parse_criterion(const Value&);
  friend ParsedCriterion parse_criterion_dfunc(const Value&);
};

/// Parses a scalar `Value` into a `ParsedCriterion`.
///
/// Semantics:
///   * `Number` -> `Op::Eq`, numeric RHS.
///   * `Bool`   -> `Op::Eq`, numeric RHS (TRUE = 1.0, FALSE = 0.0).
///   * `Blank`  -> `Op::Eq` with text RHS "" (matches blank cells and
///     formula-result empty strings; see `matches_criterion`).
///   * `Text`   -> scanned for a leading comparator (`<>`, `<=`, `>=`,
///     `<`, `>`, `=` — longer forms checked first). An Eq / NotEq RHS that
///     is a locale error name becomes an error criterion. Otherwise the RHS is
///     probed as a number by constructing a temporary `Value::text` and
///     calling `coerce_to_number`; on success the criterion becomes
///     numeric, else text. Wildcards in text RHS set `has_wildcard`.
///
/// Error `Value`s must be rejected by the caller before invoking this
/// helper; this function assumes the input is not an error.
ParsedCriterion parse_criterion(const Value& criterion);

/// D-function variant of `parse_criterion`. Identical to the base parser
/// except that a plain-text criterion (no leading `<` / `>` / `=`
/// comparator, no wildcards, not parsed to a numeric or date RHS) is
/// marked with `prefix_match = true` so the matcher treats the RHS as a
/// "begins-with" pattern rather than a full-equality literal. Excel's
/// DCOUNT / DSUM / DMIN / DAVERAGE / etc. use prefix semantics for plain
/// text ("Sm" finds rows that begin with "Sm" such as "Smith" and
/// "Smithfield"); the user escapes to full equality via `="Sm"`.
///
/// A prefix criterion matches Text records only (never a blank, number or
/// boolean, whatever its display form). A zero-length text criterion (`""`
/// constant or `=""` formula) is the empty prefix and is marked the same way:
/// it matches every Text record, zero-length text included.
///
/// All other criterion shapes (numeric scalar, comparator-prefixed text,
/// wildcard text, error, blank cell, bare `"="` / `"<>"`) behave identically
/// to `parse_criterion`.
ParsedCriterion parse_criterion_dfunc(const Value& criterion);

/// Tests whether a cell `Value` matches a parsed criterion.
///
/// Matching rules (summary):
///   * Blank cell:
///       - `Op::Eq`  with text RHS ""  -> true (matches blanks AND "")
///       - `Op::NotEq` with text RHS "" -> false
///       - `Op::NotEq` with any non-empty RHS -> true (blank != value)
///       - All other ops against blank -> false
///   * Bare comparators, which carry no RHS to compare against and so
///     act as cell-state probes rather than value tests:
///       - `"="`  -> blank cells only (a zero-length string is not blank)
///       - `"<>"` -> every non-blank cell, zero-length strings included
///       - `"<"` / `"<="` / `">"` / `">="` -> nothing at all
///   * Error criterion: Eq matches cells holding that error, NotEq all others.
///   * Error cell, any other criterion: matches NotEq only. Errors in a
///     criteria range are never propagated.
///   * Numeric criterion (`rhs_is_number == true`) — Eq and NotEq are
///     intentionally NOT exact complements, matching Mac Excel 365:
///       - `Op::Eq`: a same-kind cell compares numerically; a Text cell
///         whose contents coerce to the criterion number also matches
///         (e.g. text "23" satisfies `=23`). A bool criterion is
///         type-strict and matches only Bool cells.
///       - `Op::NotEq`: a same-kind cell compares numerically; EVERY
///         different-kind cell matches unconditionally ("different type is
///         not equal"). So a coercible text ("23") satisfies BOTH `=23` and
///         `<>23` — the overlap is Excel-correct, not a bug.
///       - Ordering ops require the same kind; cross-kind never matches.
///   * Text criterion without wildcards: case-insensitive ASCII equality
///     (ja-JP folded) against the cell's `coerce_to_text` rendering for
///     `Op::Eq`/`Op::NotEq`.
///   * Text criterion with an ordering op (`<` / `<=` / `>` / `>=`): TYPE
///     SEPARATION — only Text cells are compared (`case_insensitive_compare`);
///     Number and Bool cells are a different Excel type and never match, so
///     `COUNTIF(range, ">5x")` and `COUNTIF(range, "<5x")` both skip a
///     numeric cell entirely.
///   * Text criterion with wildcards (`Op::Eq`/`Op::NotEq` only): two-pointer
///     match where `*` matches any run, `?` matches exactly one codepoint,
///     and `~` escapes the next metacharacter. Ordering ops treat `*`/`?` as
///     literals.
bool matches_criterion(const Value& cell, const ParsedCriterion& criterion);

/// Profile-aware variant of `matches_criterion`. Windows Excel 365 ja-JP and
/// Mac Excel 365 ja-JP differ for text folding in criteria comparisons;
/// callers with an `EvalContext` should use this overload.
bool matches_criterion(const Value& cell, const ParsedCriterion& criterion, ExcelProfile profile);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_CRITERIA_H_
