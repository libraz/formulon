//
// Implementation of the criterion parser and matcher declared in
// `criteria.h`. See the header Doxygen for the authoritative contract.

#include "eval/criteria.h"

#include <cstddef>
#include <string>
#include <string_view>
#include <utility>

#include "eval/coerce.h"
#include "eval/collation.h"
#include "eval/date_text_parse.h"
#include "eval/eval_clock_scope.h"
#include "eval/eval_profile_scope.h"
#include "eval/jp_fold.h"
#include "eval/locale_text.h"
#include "eval/picture_compare.h"
#include "eval/wildcard.h"
#include "excel_locale.h"
#include "utils/text_ops.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

constexpr bool is_ordering(CriteriaOp op) noexcept {
  return op == CriteriaOp::Lt || op == CriteriaOp::LtEq || op == CriteriaOp::Gt || op == CriteriaOp::GtEq;
}

// Whether a cache filled for (`cached_unescape`, `cached_profile`) answers a request for (`unescape`, `profile`).
bool cache_holds(bool filled, bool cached_unescape, ExcelProfile cached_profile, bool unescape,
                 ExcelProfile profile) noexcept {
  return filled && cached_unescape == unescape && same_profile(cached_profile, profile);
}

// Attempts to strip a leading comparator prefix from `text` and writes the
// detected operator into `*out_op`. On success returns the remainder of
// the string; on no-match returns `text` unchanged and leaves `*out_op`
// set to the default (`Eq`). Longer prefixes are matched first so "<=" is
// not misread as "<" followed by "=".
std::string_view strip_comparator(std::string_view text, CriteriaOp* out_op) {
  *out_op = CriteriaOp::Eq;
  if (text.size() >= 2) {
    if (text[0] == '<' && text[1] == '>') {
      *out_op = CriteriaOp::NotEq;
      return text.substr(2);
    }
    if (text[0] == '<' && text[1] == '=') {
      *out_op = CriteriaOp::LtEq;
      return text.substr(2);
    }
    if (text[0] == '>' && text[1] == '=') {
      *out_op = CriteriaOp::GtEq;
      return text.substr(2);
    }
  }
  if (!text.empty()) {
    if (text[0] == '<') {
      *out_op = CriteriaOp::Lt;
      return text.substr(1);
    }
    if (text[0] == '>') {
      *out_op = CriteriaOp::Gt;
      return text.substr(1);
    }
    if (text[0] == '=') {
      // Explicit '=' — same semantics as no prefix, but consume the byte so
      // the RHS probe sees just the value part.
      *out_op = CriteriaOp::Eq;
      return text.substr(1);
    }
  }
  return text;
}

// Attempts to parse `rhs` as a standalone number by delegating to the
// string_view overload of `coerce_to_number`. Matches Excel's behaviour
// where ">5" and ">5.0" and "> 5 " all parse as numeric. Returns true +
// writes to `*out_number` on success; false otherwise.
//
// Note: the previous implementation wrapped `rhs` in a `Value::text(rhs)`
// temporary, which forced a heap allocation of the string payload on
// every COUNTIFS / SUMIFS criterion-cell pair. The string_view overload
// runs the same trim / numeric / percent / currency / date fallback
// ladder without materialising the temporary.
bool probe_number(std::string_view rhs, double* out_number) {
  const auto result = coerce_text_to_number(rhs);
  if (!result) {
    return false;
  }
  *out_number = result.value();
  return true;
}

// Attempts to parse the active locale's TRUE / FALSE spellings, ignoring
// ASCII letter case. This probe is intentionally separate from the
// general text-to-number coercion ladder: COUNTIF's Eq / NotEq criteria treat
// these two spellings as Bool criteria, while ordering criteria keep them as
// text.
bool probe_bool(std::string_view rhs, bool* out_bool) {
  const LocaleFacts& facts = locale_facts(current_eval_profile());
  return parse_locale_bool_text(rhs, facts, out_bool);
}

// Recognises the active locale's spelling of an error value (`#N/A`), compared
// under the same collation as an Eq text criterion so `#n/a` names it too.
bool probe_error(std::string_view rhs, ErrorCode* out_code) {
  if (rhs.empty() || rhs.front() != '#') {
    return false;
  }
  const ExcelProfile profile = current_eval_profile();
  const LocaleFacts& facts = locale_facts(profile);
  for (std::size_t i = 0; i < facts.error_names.size(); ++i) {
    if (collate(rhs, facts.error_names[i], profile, CollationStrength::kCompare) == 0) {
      *out_code = static_cast<ErrorCode>(i);
      return true;
    }
  }
  return false;
}

// Attempts to parse `rhs` as a date / time token, returning the Excel serial
// on success. Used as a second-chance probe after `probe_number` fails so a
// criterion like ">=2024-07-01" compares numerically against date-serial
// cells rather than performing a byte-wise text compare. Matches Excel's
// long-standing behaviour where COUNTIFS / SUMIFS / AVERAGEIFS treat
// date-string criteria as numeric date comparisons.
bool probe_date(std::string_view rhs, double* out_number) {
  date_parse::DateTimeText parsed{};
  if (!date_parse::parse_date_time_text(rhs, date_parse::TextEdges::kTrim, &current_eval_year, &parsed)) {
    return false;
  }
  *out_number = parsed.value;
  return true;
}

bool is_all_ascii(std::string_view text) noexcept {
  for (const char ch : text) {
    if (static_cast<unsigned char>(ch) >= 0x80U) {
      return false;
    }
  }
  return true;
}

std::string fold_fullwidth_digits_only(std::string_view input) {
  if (is_all_ascii(input)) {
    return std::string(input);
  }
  std::string out;
  out.reserve(input.size());
  for (std::size_t i = 0; i < input.size();) {
    std::size_t bytes = 0;
    const std::uint32_t cp = decode_utf8_step(input, i, &bytes);
    if (const char digit = fullwidth_digit_to_ascii(cp); digit != '\0') {
      out.push_back(digit);
      i += bytes;
      continue;
    }
    out.append(input.substr(i, bytes));
    i += bytes;
  }
  return out;
}

std::string fold_criteria_text_for_profile(std::string_view input, ExcelProfile profile) {
  if (width_folding(profile) == WidthFolding::kMac) {
    return fold_jp_text(input);
  }
  return fold_fullwidth_digits_only(input);
}

// Pre-fold applied before a collation compare: full-width digits everywhere, plus
// half-width voicing composition on Mac ja_JP only (Windows keeps `ｶﾞ` apart from `ガ`).
std::string collation_prefold(std::string_view input, ExcelProfile profile) {
  std::string out = fold_fullwidth_digits_only(input);
  if (profile.host == ExcelHost::kMac365 && profile.locale == ExcelLocale::kJaJP) {
    return compose_jp_halfwidth_voicing(out);
  }
  return out;
}

}  // namespace

void ParsedCriterion::rebind_rhs_text() noexcept {
  if (rhs_text_owns_storage_) {
    rhs_text = rhs_storage;
  }
}

ParsedCriterion::ParsedCriterion(const ParsedCriterion& other) {
  *this = other;
}

ParsedCriterion::ParsedCriterion(ParsedCriterion&& other) noexcept {
  *this = std::move(other);
}

void ParsedCriterion::copy_parsed_fields_except_storage(const ParsedCriterion& other) {
  op = other.op;
  rhs_is_number = other.rhs_is_number;
  rhs_number = other.rhs_number;
  has_wildcard = other.has_wildcard;
  rhs_from_bool = other.rhs_from_bool;
  rhs_is_error = other.rhs_is_error;
  rhs_error_code = other.rhs_error_code;
  rhs_is_picture = other.rhs_is_picture;
  rhs_picture = other.rhs_picture;
  prefix_match = other.prefix_match;
  rhs_invalid_wildcard = other.rhs_invalid_wildcard;
  rhs_bare_comparator = other.rhs_bare_comparator;
  rhs_text_owns_storage_ = other.rhs_text_owns_storage_;
  rhs_text = other.rhs_text;
}

void ParsedCriterion::reset_caches() noexcept {
  rhs_fold_cached_ = false;
  rhs_fold_cache_.clear();
  rhs_key_cached_ = false;
  rhs_wildcard_cache_.reset();
}

ParsedCriterion& ParsedCriterion::operator=(const ParsedCriterion& other) {
  if (this != &other) {
    copy_parsed_fields_except_storage(other);
    rhs_storage = other.rhs_storage;
    rebind_rhs_text();
    reset_caches();
  }
  return *this;
}

ParsedCriterion& ParsedCriterion::operator=(ParsedCriterion&& other) noexcept {
  if (this != &other) {
    copy_parsed_fields_except_storage(other);
    rhs_storage = std::move(other.rhs_storage);
    rebind_rhs_text();
    reset_caches();
  }
  return *this;
}

const std::string& ParsedCriterion::cached_folded_rhs(ExcelProfile profile, bool unescape_first) const {
  if (cache_holds(rhs_fold_cached_, rhs_fold_cache_unescape_first_, rhs_fold_cache_profile_, unescape_first, profile)) {
    return rhs_fold_cache_;
  }
  const std::string folded_input = unescape_first ? unescape_wildcard_literal(rhs_text) : std::string(rhs_text);
  rhs_fold_cache_ = fold_criteria_text_for_profile(folded_input, profile);
  rhs_fold_cache_unescape_first_ = unescape_first;
  rhs_fold_cache_profile_ = profile;
  rhs_fold_cached_ = true;
  return rhs_fold_cache_;
}

const CollatedWildcard& ParsedCriterion::cached_collated_wildcard(ExcelProfile profile) const {
  if (rhs_wildcard_cache_.has_value() && same_profile(rhs_wildcard_cache_profile_, profile)) {
    return *rhs_wildcard_cache_;
  }
  rhs_wildcard_cache_.emplace(cached_folded_rhs(profile, /*unescape_first=*/false), profile);
  rhs_wildcard_cache_profile_ = profile;
  return *rhs_wildcard_cache_;
}

const ParsedCriterion::CollationRhs& ParsedCriterion::cached_collation_rhs(ExcelProfile profile,
                                                                           bool unescape_first) const {
  if (cache_holds(rhs_key_cached_, rhs_key_cache_unescape_first_, rhs_key_cache_profile_, unescape_first, profile)) {
    return rhs_key_cache_;
  }
  const std::string input = unescape_first ? unescape_wildcard_literal(rhs_text) : std::string(rhs_text);
  rhs_key_cache_.prefolded = collation_prefold(input, profile);
  rhs_key_cache_.query.emplace(rhs_key_cache_.prefolded, profile, CollationStrength::kCompare);
  rhs_key_cache_unescape_first_ = unescape_first;
  rhs_key_cache_profile_ = profile;
  rhs_key_cached_ = true;
  return rhs_key_cache_;
}

ParsedCriterion parse_criterion(const Value& criterion) {
  ParsedCriterion parsed;
  switch (criterion.kind()) {
    case ValueKind::Number: {
      parsed.op = CriteriaOp::Eq;
      parsed.rhs_is_number = true;
      parsed.rhs_number = criterion.as_number();
      return parsed;
    }
    case ValueKind::Bool: {
      parsed.op = CriteriaOp::Eq;
      parsed.rhs_is_number = true;
      parsed.rhs_from_bool = true;
      parsed.rhs_number = criterion.as_boolean() ? 1.0 : 0.0;
      return parsed;
    }
    case ValueKind::Blank: {
      // Excel coerces a blank-cell reference to the numeric 0 criterion:
      // `COUNTIF(range, B1)` with B1 empty counts cells whose value equals
      // 0, not cells that are themselves blank. (A literal empty-string
      // criterion `""` is a Text value and still takes the empty-rhs path
      // that matches blank cells via the `Eq && rhs_text.empty()` branch
      // in matches_criterion.)
      parsed.op = CriteriaOp::Eq;
      parsed.rhs_is_number = true;
      parsed.rhs_number = 0.0;
      return parsed;
    }
    case ValueKind::Text: {
      const std::string_view raw = criterion.as_text();
      CriteriaOp op = CriteriaOp::Eq;
      const std::string_view rhs_view = strip_comparator(raw, &op);
      parsed.op = op;
      const bool equality = op == CriteriaOp::Eq || op == CriteriaOp::NotEq;
      const bool prefix_stripped = rhs_view.size() != raw.size();
      // A comparator with nothing after it. Set before any of the RHS
      // probes below so it holds whichever branch returns: `""` and `"="`
      // both end up as Eq with an empty RHS, and this is the only thing
      // that tells them apart.
      parsed.rhs_bare_comparator = prefix_stripped && rhs_view.empty();
      // Eq / NotEq criteria with the exact ASCII spelling TRUE or FALSE are
      // Bool criteria, regardless of letter case. Ordering criteria keep
      // those RHS spellings on the text path. This probe must precede the
      // numeric probe so the matcher can preserve Excel's Bool type rules.
      bool bool_value = false;
      if (equality && probe_bool(rhs_view, &bool_value)) {
        parsed.rhs_is_number = true;
        parsed.rhs_from_bool = true;
        parsed.rhs_number = bool_value ? 1.0 : 0.0;
        return parsed;
      }
      // An Eq / NotEq error name (`"#N/A"`, `"<>#N/A"`) filters cells by error code.
      if (equality && probe_error(rhs_view, &parsed.rhs_error_code)) {
        parsed.rhs_is_error = true;
        return parsed;
      }
      // Probe for numeric RHS first — Excel treats ">5" as numeric even
      // though the RHS is textual at this layer.
      double num = 0.0;
      if (probe_number(rhs_view, &num)) {
        // Blank probe ("") coerces to 0.0 under `coerce_to_number`; treat
        // that as "no RHS" when the user wrote bare "<>" or "=" with
        // nothing after, matching Excel's behaviour where "<>" is the
        // non-blank probe rather than "<> 0".
        if (rhs_view.empty()) {
          parsed.rhs_is_number = false;
          parsed.rhs_text = std::string_view{};
          return parsed;
        }
        parsed.rhs_is_number = true;
        parsed.rhs_number = num;
        return parsed;
      }
      // Second-chance probe: date / time strings such as "2024-07-01" or
      // "2024/7/1 12:00" become numeric date serials so a criterion like
      // ">=2024-07-01" compares against date-serial cells rather than
      // performing byte-wise text comparison. Mirrors Mac Excel 365's
      // handling of date criteria in COUNTIFS / SUMIFS / AVERAGEIFS and the
      // D-functions (DMIN / DMAX / etc.). Wildcards in the RHS are a strong
      // signal that the user wants byte-wise matching, so skip the date
      // fallback in that case.
      if (!scan_has_wildcard(rhs_view) && probe_date(rhs_view, &num)) {
        parsed.rhs_is_number = true;
        parsed.rhs_number = num;
        return parsed;
      }
      // Text RHS. Store a detached copy when we stripped a prefix so the
      // returned view does not alias a smaller substring of the caller's
      // Text payload in subtle ways; when no prefix was stripped we can
      // reuse the original view directly.
      parsed.rhs_is_number = false;
      if (prefix_stripped) {
        parsed.rhs_storage.assign(rhs_view);
        parsed.rhs_text = parsed.rhs_storage;
        parsed.rhs_text_owns_storage_ = true;
      } else {
        parsed.rhs_text = rhs_view;
        parsed.rhs_text_owns_storage_ = false;
      }
      parsed.has_wildcard = equality && scan_has_wildcard(parsed.rhs_text);
      // Excel's wildcard dialect only documents `~` as the escape for `*`
      // and `?`. Any other use (most notably `~~`, but also `~a`, trailing
      // `~`, etc.) is treated by Mac Excel 365 as a malformed pattern that
      // matches nothing — `COUNTIF(range, "~~")` returns 0 even when a
      // cell holds a literal `~`. Flag the criterion here so the matcher
      // can short-circuit on Eq / NotEq.
      if (equality && scan_has_invalid_wildcard_escape(parsed.rhs_text)) {
        parsed.rhs_invalid_wildcard = true;
      }
      return parsed;
    }
    case ValueKind::Error: {
      // Error criteria count cells matching the specific error code: e.g.
      // `COUNTIF(range, #N/A)` counts #N/A cells in `range`. This does not
      // propagate the error out of COUNTIF the way an ordinary argument
      // error would; the caller is responsible for passing the Value
      // through rather than short-circuiting on `is_error()`.
      parsed.op = CriteriaOp::Eq;
      parsed.rhs_is_error = true;
      parsed.rhs_error_code = criterion.as_error();
      return parsed;
    }
    case ValueKind::Picture:
      parsed.op = CriteriaOp::Eq;
      parsed.rhs_is_picture = true;
      parsed.rhs_picture = criterion.as_picture();
      return parsed;
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
      // For the remaining non-scalar kinds there is no Excel-visible
      // criterion shape today; fall back to `Op::Eq` / text "" which matches
      // nothing interesting and keeps the function total.
      parsed.op = CriteriaOp::Eq;
      parsed.rhs_is_number = false;
      parsed.rhs_text = std::string_view{};
      return parsed;
  }
  return parsed;
}

ParsedCriterion parse_criterion_dfunc(const Value& criterion) {
  ParsedCriterion p = parse_criterion(criterion);
  // Prefix-match applies only to plain-text criteria. Skip for:
  //   * non-text Values (number / bool / blank / error / array / ref /
  //     lambda): `parse_criterion` already encoded the correct shape.
  //   * text criteria that resolved to a numeric or date RHS (e.g. "5",
  //     "2024-07-01"): numeric comparison, no prefix semantics.
  //   * text criteria with wildcards (user explicitly wrote a pattern).
  //   * text criteria with a leading comparator (`<`, `>`, `<=`, `>=`,
  //     `<>`): these produce a non-Eq op and are already handled by the
  //     matcher.
  //   * error criteria and blank criteria: preserve existing
  //     blank-matching semantics.
  //   * a bare comparator (`"="`, `"<>"`): keeps its own sentinel meaning.
  //
  // A zero-length text criterion (`""` constant or `=""` formula) is the
  // empty prefix: it matches every Text record and no other kind.
  //
  // The one remaining source of ambiguity is `Op::Eq` originating from an
  // explicit `=foo` prefix. `strip_comparator` consumes the leading `=`,
  // so we must inspect the raw text to distinguish "=foo" (explicit
  // equality, no prefix match) from "foo" (plain text, prefix match).
  if (criterion.kind() != ValueKind::Text) {
    return p;
  }
  if (p.rhs_is_number || p.rhs_is_error) {
    return p;
  }
  if (p.has_wildcard) {
    return p;
  }
  if (p.op != CriteriaOp::Eq) {
    return p;
  }
  const std::string_view raw = criterion.as_text();
  if (p.rhs_text.empty()) {
    p.prefix_match = raw.empty();
    return p;
  }
  if (!raw.empty() && raw[0] == '=') {
    // Explicit `=foo`: user is asking for exact match.
    return p;
  }
  p.prefix_match = true;
  return p;
}

namespace {

// Applies the ordering comparator `op` given an integer sign (`-1`, `0`,
// `1`) from a compare function. Only the four ordering ops are valid here.
bool apply_ordering(CriteriaOp op, int cmp) {
  switch (op) {
    case CriteriaOp::Lt:
      return cmp < 0;
    case CriteriaOp::LtEq:
      return cmp <= 0;
    case CriteriaOp::Gt:
      return cmp > 0;
    case CriteriaOp::GtEq:
      return cmp >= 0;
    default:
      return false;
  }
}

bool matches_text(const Value& cell, const ParsedCriterion& c, ExcelProfile profile) {
  // Project the cell to its text rendering. Text is viewed in place;
  // `coerce_to_text` yields the Excel-visible spelling for numbers / bools; a
  // failure (unsupported kind) falls back to non-match. Blank becomes "".
  // Wildcard equality and ordering only ever match Text cells; decide that before formatting.
  const bool text_only = c.op == CriteriaOp::Lt || c.op == CriteriaOp::LtEq || c.op == CriteriaOp::Gt ||
                         c.op == CriteriaOp::GtEq ||
                         (c.has_wildcard && (c.op == CriteriaOp::Eq || c.op == CriteriaOp::NotEq));
  if (text_only && cell.kind() != ValueKind::Text) {
    switch (cell.kind()) {
      case ValueKind::Number:
      case ValueKind::Bool:
      case ValueKind::Blank:
        return c.op == CriteriaOp::NotEq;
      default:
        return false;
    }
  }
  std::string coerced_text;
  std::string_view cell_text;
  if (cell.kind() == ValueKind::Text) {
    cell_text = cell.as_text();
  } else {
    auto cell_text_exp = coerce_to_text(cell);
    if (!cell_text_exp) {
      return false;
    }
    coerced_text = cell_text_exp.take();
    cell_text = coerced_text;
  }

  // Text equality and ordering go through the collator. The wildcard path
  // keeps the byte-level fold and then compares literals by `=` collation
  // class; two all-ASCII sides stay on the ASCII matcher. Wildcard detection
  // happened earlier on the raw RHS, so a full-width ＊ stays a literal.
  // Folding leaves ASCII text unchanged under every profile.
  std::string wildcard_storage;
  const auto wildcard_matches = [&]() {
    std::string_view cell_folded = cell_text;
    if (!is_all_ascii(cell_text)) {
      wildcard_storage = fold_criteria_text_for_profile(cell_text, profile);
      cell_folded = wildcard_storage;
    }
    const std::string& rhs_folded = c.cached_folded_rhs(profile, /*unescape_first=*/false);
    if (is_all_ascii(rhs_folded) && is_all_ascii(cell_folded)) {
      return wildcard_match(rhs_folded, cell_folded);
    }
    return c.cached_collated_wildcard(profile).match(cell_folded);
  };
  // Pre-folding leaves ASCII text unchanged, so such a cell is viewed in place.
  std::string prefolded_storage;
  const auto prefolded_cell = [&]() -> std::string_view {
    if (is_all_ascii(cell_text)) {
      return cell_text;
    }
    prefolded_storage = collation_prefold(cell_text, profile);
    return prefolded_storage;
  };
  const auto collated_cmp = [&](bool unescape_first) {
    const ParsedCriterion::CollationRhs& rhs = c.cached_collation_rhs(profile, unescape_first);
    return rhs.query->compare(prefolded_cell());
  };
  const auto collated_prefix = [&]() {
    return collate_prefix_equal(prefolded_cell(), c.cached_collation_rhs(profile, true).prefolded, profile);
  };

  switch (c.op) {
    case CriteriaOp::Eq: {
      if (c.has_wildcard) {
        // Mac Excel 365: wildcard equality criteria match only Text cells.
        // A Number or Bool cell never satisfies `"12*"` or `"*foo*"` even
        // when its display form would literally match. Verified via
        // tests/oracle/cases/countif_edges.yaml case
        // `countif_wildcard_matches_text_cells_only` (Mac=1 over one text
        // "12 Oak Street" + one number 1213).
        // A zero-length string is a Text cell like any other and `"*"`
        // matches it; only a genuinely blank cell is excluded, which the
        // kind check above already does. Verified via
        // tests/oracle/cases/countif.yaml case
        // `countif_wildcard_star_alone_text_only` (Mac=3 over `[apple, "",
        // 10, banana]`).
        return wildcard_matches();
      }
      // D-function "begins-with" semantics: per Excel docs, the plain-text
      // criterion "Sm" matches "Smith" and "Smithfield".
      return c.prefix_match ? collated_prefix() : collated_cmp(true) == 0;
    }
    case CriteriaOp::NotEq: {
      if (c.has_wildcard) {
        // Mirror of the Eq branch: a non-text cell is never "equal" to a
        // wildcard text pattern, so `<>12*` against a Number cell is
        // trivially true.
        return !wildcard_matches();
      }
      return c.prefix_match ? !collated_prefix() : collated_cmp(true) != 0;
    }
    case CriteriaOp::Lt:
    case CriteriaOp::LtEq:
    case CriteriaOp::Gt:
    case CriteriaOp::GtEq: {
      // An ordering operator against a text criterion only compares text
      // cells; a Number or Bool cell is a different Excel type and never
      // matches. This is type separation, NOT a cross-type ordering: both
      // `COUNTIF(range, ">5x")` and `COUNTIF(range, "<5x")` skip a Number 6
      // entirely (Mac Excel 365 returns 1 and 0 respectively over
      // {6, "5y", TRUE}). Text cells compare by collation; wildcards are
      // literal for ordering ops.
      return apply_ordering(c.op, collated_cmp(false));
    }
  }
  return false;
}

bool matches_numeric(const Value& cell, const ParsedCriterion& c) {
  // Excel's rule for a numeric / bool criterion. Eq and NotEq are
  // intentionally NOT exact complements: a Text cell whose string coerces
  // to the criterion number satisfies BOTH `=N` (via the cross-kind Eq
  // coercion below) AND `<>N` (via the cross-kind "different type" NotEq
  // rule). Mac Excel 365 reproduces this — over {23, "23", "abc", TRUE},
  // COUNTIF("=23")=2 and COUNTIF("<>23")=3 overlap on the text "23".
  //
  //   * Same-kind cell (Number vs numeric RHS, Bool vs bool RHS): compare
  //     the numeric projection with the criterion operator.
  //   * Cross-kind cell: for NotEq, different type ⇒ not equal, so always
  //     true (this is why `COUNTIF(range, "<>23")` over a mixed range
  //     counts strings, bools, and non-matching numbers alike).
  //   * Cross-kind cell for Eq: a numeric criterion `=N` matches Text
  //     cells whose string form coerces to N (Excel-visible behavior,
  //     observed on COUNTIF with mixed-type ranges — e.g. text "23"
  //     matches numeric criterion 23). Bool criteria remain type-strict:
  //     only Bool cells can satisfy their Eq branch.
  //   * Cross-kind cell for ordering ops: no match (Excel does not
  //     implicitly coerce across kinds for ordering).
  const ValueKind required_kind = c.rhs_from_bool ? ValueKind::Bool : ValueKind::Number;
  if (cell.kind() != required_kind) {
    if (c.op == CriteriaOp::NotEq) {
      return true;
    }
    if (c.op == CriteriaOp::Eq && !c.rhs_from_bool && cell.kind() == ValueKind::Text) {
      const auto coerced = coerce_to_number(cell);
      if (!coerced) {
        return false;
      }
      return coerced.value() == c.rhs_number;
    }
    return false;
  }
  const double x = (required_kind == ValueKind::Bool) ? (cell.as_boolean() ? 1.0 : 0.0) : cell.as_number();
  const double y = c.rhs_number;
  switch (c.op) {
    case CriteriaOp::Eq:
      return x == y;
    case CriteriaOp::NotEq:
      return x != y;
    case CriteriaOp::Lt:
      return x < y;
    case CriteriaOp::LtEq:
      return x <= y;
    case CriteriaOp::Gt:
      return x > y;
    case CriteriaOp::GtEq:
      return x >= y;
  }
  return false;
}

}  // namespace

bool matches_criterion(const Value& cell, const ParsedCriterion& c, ExcelProfile profile) {
  // Error criterion (`#N/A`, `"#N/A"`, `"<>#N/A"`): Eq matches only cells
  // holding that error code, NotEq every other cell. Excel uses it as a
  // filter rather than propagating it.
  if (c.rhs_is_error) {
    const bool same_error = cell.is_error() && cell.as_error() == c.rhs_error_code;
    return c.op == CriteriaOp::NotEq ? !same_error : same_error;
  }
  if (c.rhs_is_picture) {
    return cell.is_picture() && pictures_equal(cell.as_picture(), c.rhs_picture);
  }
  // Error cells in the criteria range never propagate out as the call's
  // result (criteria walks are error-tolerant by design, diverging
  // intentionally from the eager dispatcher's `propagate_errors` default).
  // They still have a match/no-match verdict though: an error cell is
  // unequal to any concrete value, so it matches NotEq and fails every
  // other comparator.
  if (cell.is_error()) {
    return c.op == CriteriaOp::NotEq;
  }

  // Malformed wildcard RHS (e.g. `"~~"`) — Mac Excel returns 0 for
  // `COUNTIF(range, "~~")` even on a cell holding a literal `~`. Treat
  // the entire pattern as un-matchable: `Op::Eq` matches nothing, and the
  // mirror `Op::NotEq` matches every (non-blank, non-error) cell. The
  // `rhs_invalid_wildcard` flag is set only for Eq / NotEq, so other ops
  // are unreachable here.
  if (c.rhs_invalid_wildcard) {
    return c.op == CriteriaOp::NotEq;
  }

  // Sentinel "non-blank" filter: bare `"<>"` (NotEq with empty text RHS)
  // matches any cell that is NOT blank, including literal empty-string
  // Text values ("is this cell populated?"). Evaluated before the
  // generic blank-cell branch so the asymmetry with `=""` below is
  // visible.
  if (!c.rhs_is_number && c.op == CriteriaOp::NotEq && c.rhs_text.empty()) {
    return !cell.is_blank();
  }

  // Bare ordering comparator with nothing after it (e.g. `"<"`, `"<="`,
  // `">="`) is not a meaningful criterion in Excel: COUNTIF returns 0,
  // matching no cells — not even the literal empty-string. Without this
  // guard the empty `rhs_text` would compare lexicographically against
  // every cell's text projection and incorrectly match blanks / "".
  if (!c.rhs_is_number && c.rhs_text.empty() && is_ordering(c.op)) {
    return false;
  }

  // Sentinel "is blank" filter: bare `"="` asks strictly whether the cell
  // is empty, and a zero-length string is not. This is where `"="` parts
  // company with `""`, which the Eq text path below matches against a
  // zero-length string as an ordinary equal-length comparison. Both reach
  // here as Eq with an empty RHS, so only `rhs_bare_comparator` separates
  // them.
  if (!c.rhs_is_number && c.rhs_text.empty() && c.op == CriteriaOp::Eq && c.rhs_bare_comparator) {
    return cell.is_blank();
  }

  // D-function prefix criterion: only Text records can begin with a prefix, so a
  // blank, number or boolean never matches, whatever its display form. The
  // empty prefix matches every Text record, zero-length included.
  if (c.prefix_match && c.op == CriteriaOp::Eq) {
    if (cell.kind() != ValueKind::Text) {
      return false;
    }
    if (c.rhs_text.empty()) {
      return true;
    }
  }

  // Blank-cell special cases. Excel's rule: `=""` matches blanks (see
  // also the sentinel branch above for the mirror case). For every other
  // op against a blank cell we need to report the Excel-observed outcome
  // of comparing a "missing value" against a concrete RHS:
  //   * NotEq with a concrete RHS (numeric or non-empty text) -> true:
  //     blank is not equal to that concrete value.
  //   * Every other op -> false (blanks have no usable numeric/text
  //     projection for ordering).
  if (cell.is_blank()) {
    if (c.op == CriteriaOp::Eq && !c.rhs_is_number && c.rhs_text.empty()) {
      return true;
    }
    if (c.op == CriteriaOp::NotEq) {
      // Sentinel (NotEq empty text) already handled above; this path
      // therefore has a concrete numeric or non-empty text RHS.
      return true;
    }
    return false;
  }

  if (c.rhs_is_number) {
    return matches_numeric(cell, c);
  }
  return matches_text(cell, c, profile);
}

bool matches_criterion(const Value& cell, const ParsedCriterion& c) {
  return matches_criterion(cell, c, default_excel_profile());
}

}  // namespace eval
}  // namespace formulon
