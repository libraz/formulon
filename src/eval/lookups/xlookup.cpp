//
// Implementation of the XLOOKUP / XMATCH family of lazy impls. See
// `lookups/xlookup.h` for the dispatch-table contract and
// `eval/lazy_impls.h` for the shared vocabulary.

#include "eval/lookups/xlookup.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/collation.h"
#include "eval/declared_rect.h"
#include "eval/error_origin.h"
#include "eval/error_type_code.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/lazy_impls.h"
#include "eval/lookups/binary_search.h"
#include "eval/lookups/common.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/reference/ref_value.h"
#include "eval/regex_lazy.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// ---------------------------------------------------------------------------
// XLOOKUP / XMATCH shared machinery
// ---------------------------------------------------------------------------

// Excel 365 match-mode codes for XLOOKUP / XMATCH. `Exact` is the default
// (case-insensitive ASCII equality; no wildcard metacharacters honoured).
// `Smaller` / `Larger` fall back to the closest cell below / above the
// lookup value when no exact hit is found. `Wildcard` is "exact + honour
// `*` / `?` / `~` in text patterns". `Regex` searches each cell's text for the
// lookup value taken as a case-sensitive regular expression.
enum class XMatchMode : std::int8_t { Exact = 0, Smaller = -1, Larger = 1, Wildcard = 2, Regex = 3 };

// Excel 365 search-mode codes for XLOOKUP / XMATCH. `FirstToLast` /
// `LastToFirst` are linear scans in the obvious direction. `BinaryAsc` /
// `BinaryDesc` assume the caller's array is already sorted (Excel does not
// validate the sort order — neither do we) and probe the way Excel does, so
// a duplicate run resolves to whichever equal the probing path reaches.
enum class XSearchMode : std::int8_t { FirstToLast = 1, LastToFirst = -1, BinaryAsc = 2, BinaryDesc = -2 };

// Position of an error in ERROR.TYPE order (`#NULL!` 1 .. `#N/A` 7); every
// later error sorts after them as one rank, its order among them unmeasured.
int error_order(ErrorCode code) {
  const int order = error_type_code(code).value_or(8);
  return order < 8 ? order : 8;
}

// Three-way compare of (cell - lookup) honouring Excel 365's cross-type
// ordering for XLOOKUP approximate-match: kind-rank first, value second.
// Rank 0 = Number, Rank 1 = Text (case-insensitive ASCII compare), Rank 2 =
// Bool (FALSE < TRUE), Rank 3 = Error (ordered by ERROR.TYPE code), Rank 4 =
// Blank, all blanks equal. Anything else (Array, Ref, Lambda) is incomparable
// and the function returns `false` so callers can decide how to handle it. On
// success writes the sign to `*out_cmp` and returns `true`. `text_lookup`, when
// given, is `lookup`'s text keyed once for repeated compares.
bool xlookup_cmp(const Value& cell, const Value& lookup, ExcelProfile profile, int* out_cmp,
                 const CollateQuery* text_lookup = nullptr) {
  auto rank_of = [](const Value& v, int* rank) -> bool {
    if (v.is_number()) {
      *rank = 0;
      return true;
    }
    if (v.is_text()) {
      *rank = 1;
      return true;
    }
    if (v.is_boolean()) {
      *rank = 2;
      return true;
    }
    if (v.is_error()) {
      *rank = 3;
      return true;
    }
    if (v.is_blank()) {
      *rank = 4;
      return true;
    }
    return false;
  };
  int cell_rank = 0;
  int lookup_rank = 0;
  if (!rank_of(cell, &cell_rank) || !rank_of(lookup, &lookup_rank)) {
    return false;
  }
  if (cell_rank != lookup_rank) {
    *out_cmp = compare_numbers(static_cast<double>(cell_rank), static_cast<double>(lookup_rank));
    return true;
  }
  // Same kind — compare values directly.
  if (cell_rank == 1) {
    *out_cmp = text_lookup != nullptr ? text_lookup->compare(cell.as_text())
                                      : collate(cell.as_text(), lookup.as_text(), profile, CollationStrength::kDynamic);
    return true;
  }
  if (cell_rank == 3) {
    *out_cmp = compare_numbers(error_order(cell.as_error()), error_order(lookup.as_error()));
    return true;
  }
  if (cell_rank == 2) {
    const int lb = lookup.as_boolean() ? 1 : 0;
    const int cb = cell.as_boolean() ? 1 : 0;
    *out_cmp = compare_numbers(cb, lb);
    return true;
  }
  if (cell_rank == 4) {
    *out_cmp = 0;
    return true;
  }
  *out_cmp = compare_numbers(cell.as_number(), lookup.as_number());
  return true;
}

// Exact-equality test for the scan paths that do not prepare a wildcard
// query. Text pairs compare through the collator; the other kinds use literal
// equality, a blank lookup_value staying blank (`BlankLookup::kBlank`).
bool xlookup_exact_eq(const Value& cell, const Value& lookup, ExcelProfile profile) {
  if (lookup.is_text()) {
    return cell.is_text() && collate(cell.as_text(), lookup.as_text(), profile, CollationStrength::kDynamic) == 0;
  }
  return literal_equals(cell, typed_lookup_value(lookup, BlankLookup::kBlank));
}

// Scan `cells` (already flattened to a 1-D axis of the lookup_array) for
// `lookup_value`, honouring Excel 365's XLOOKUP match_mode / search_mode
// combinations. Returns the 0-based offset of the match, or `SIZE_MAX`
// when no match is found.
//
// For `BinaryAsc` / `BinaryDesc`, the caller must guarantee the array is
// sorted in the implied direction; we do not validate. Cross-type compares
// follow Excel 365's kind-rank ordering (see `xlookup_cmp`): Number < Text <
// Bool < Error < Blank. Wildcards are only honoured when `match_mode ==
// XMatchMode::Wildcard`; in every other mode `*` / `?` in the pattern are
// treated as literal characters. A binary search runs over `declared_len` lanes, those past `cells` being blank.
std::size_t xlookup_scan(const std::vector<Value>& cells, std::size_t declared_len, const Value& lookup_value,
                         XMatchMode match_mode, XSearchMode search_mode, ExcelProfile profile) {
  const bool linear = search_mode == XSearchMode::FirstToLast || search_mode == XSearchMode::LastToFirst;
  const std::size_t n = linear ? cells.size() : std::max(cells.size(), declared_len);
  if (n == 0) {
    return SIZE_MAX;
  }
  const bool wildcards = match_mode == XMatchMode::Wildcard;
  // A text lookup keys its operand once for the whole scan; `*` and `?` are literal outside wildcard mode.
  std::optional<CollateQuery> text_lookup;
  if (lookup_value.is_text() && !wildcards) {
    text_lookup.emplace(lookup_value.as_text(), profile, CollationStrength::kDynamic);
  }
  const CollateQuery* text_query = text_lookup.has_value() ? &text_lookup.value() : nullptr;

  // Linear paths (forward / reverse). For Exact / Wildcard we return on the
  // first hit; for Smaller / Larger we track the closest candidate across
  // the entire scan (Excel does not require the caller's array to be
  // sorted) and still short-circuit on an exact hit.
  if (linear) {
    const bool reverse = search_mode == XSearchMode::LastToFirst;
    auto idx_at = [&](std::size_t k) -> std::size_t { return reverse ? (n - 1U - k) : k; };

    if (match_mode == XMatchMode::Exact || match_mode == XMatchMode::Wildcard) {
      std::optional<PreparedTextQuery> prepared;
      if (wildcards && lookup_value.is_text()) {
        prepared = prepare_text_query(lookup_value.as_text(), profile, CollationStrength::kDynamic);
      }
      for (std::size_t k = 0; k < n; ++k) {
        const std::size_t i = idx_at(k);
        bool hit = false;
        if (prepared.has_value()) {
          hit = prepared_text_query_matches(cells[i], prepared.value(), profile);
        } else if (text_query != nullptr) {
          hit = cells[i].is_text() && text_query->compare(cells[i].as_text()) == 0;
        } else {
          hit = xlookup_exact_eq(cells[i], lookup_value, profile);
        }
        if (hit) {
          return i;
        }
      }
      return SIZE_MAX;
    }

    // Smaller / Larger: walk the whole axis, track the closest candidate
    // under the mode's ordering, short-circuit on any exact hit. `cmp`
    // only gives us the sign vs. lookup, so to rank two candidate cells
    // against each other we re-use `xlookup_cmp` on the pair directly.
    const bool smaller = match_mode == XMatchMode::Smaller;
    std::size_t best = SIZE_MAX;
    // A text best is keyed once, when it is taken, rather than on every pair comparison.
    std::optional<CollateQuery> best_key;
    const auto take = [&](std::size_t i) {
      best = i;
      best_key.reset();
      if (cells[i].is_text()) {
        best_key.emplace(cells[i].as_text(), profile, CollationStrength::kDynamic);
      }
    };
    for (std::size_t k = 0; k < n; ++k) {
      const std::size_t i = idx_at(k);
      int cmp = 0;
      if (!xlookup_cmp(cells[i], lookup_value, profile, &cmp, text_query)) {
        continue;
      }
      if (cmp == 0) {
        return i;  // exact hit always wins
      }
      if ((cmp < 0) != smaller) {
        continue;  // on the wrong side of lookup, not a candidate
      }
      if (best == SIZE_MAX) {
        take(i);
        continue;
      }
      // A candidate nearer the lookup than the current best replaces it.
      int pair_cmp = 0;
      if (xlookup_cmp(cells[i], cells[best], profile, &pair_cmp, best_key.has_value() ? &best_key.value() : nullptr) &&
          (smaller ? pair_cmp > 0 : pair_cmp < 0)) {
        take(i);
      }
    }
    return best;
  }

  // Binary search over the array as given: one comparison per probe, an equal
  // probe is remembered and the search continues toward the start of the sorted
  // order. A cell incomparable with the lookup (Array / Ref / Lambda)
  // counts as greater.
  const bool descending = search_mode == XSearchMode::BinaryDesc;
  const Value blank = Value::blank();
  const auto probe = [&](std::size_t i) -> int {
    int cmp = 0;
    return xlookup_cmp(i < cells.size() ? cells[i] : blank, lookup_value, profile, &cmp, text_query) ? cmp : 1;
  };
  const SortedSearchResult r = sorted_search(n, descending, /*prefer_last=*/descending, probe);
  if (r.found != SIZE_MAX) {
    return r.found;
  }
  if (match_mode != XMatchMode::Smaller && match_mode != XMatchMode::Larger) {
    return SIZE_MAX;
  }
  // No equal: the neighbours the search ended between, `hi` below and `lo` above
  // in the sorted order (swapped when descending).
  const bool take_hi = (match_mode == XMatchMode::Smaller) != descending;
  if (take_hi) {
    return r.hi >= 0 ? static_cast<std::size_t>(r.hi) : SIZE_MAX;
  }
  return r.lo < static_cast<std::ptrdiff_t>(n) ? static_cast<std::size_t>(r.lo) : SIZE_MAX;
}

// Coerce `v` to an int that must lie in the caller's whitelist. Narrows
// through the lookup family's shared `truncate_index`, so XMATCH and MATCH
// cannot disagree on a fractional mode. Returns true when the coerced value
// was accepted; on rejection leaves `*out` untouched.
bool coerce_mode_int(const Value& v, const int* allowed, std::size_t n_allowed, int* out) {
  const auto num = coerce_to_truncated_int(v);
  if (!num) {
    return false;
  }
  const int as_int = num.value();
  for (std::size_t i = 0; i < n_allowed; ++i) {
    if (allowed[i] == as_int) {
      *out = as_int;
      return true;
    }
  }
  return false;
}

// Reads the optional match_mode / search_mode arguments at `match_index` and
// `search_index` and validates them. Wildcard (+2) and Regex (+3) matching
// have no defined binary search, so either combined with a Binary search_mode
// (+-2) is #VALUE!. Returns the error to surface, or nullopt on success.
std::optional<Value> parse_xmatch_modes(const parser::AstNode& call, std::uint32_t match_index,
                                        std::uint32_t search_index, Arena& arena, const FunctionRegistry& registry,
                                        const EvalContext& ctx, XMatchMode* match_mode, XSearchMode* search_mode) {
  static constexpr int kMatchModes[] = {-1, 0, 1, 2, 3};
  static constexpr int kSearchModes[] = {-2, -1, 1, 2};
  int match_raw = 0;
  int search_raw = 1;
  const auto read_mode = [&](std::uint32_t index, const int* allowed, std::size_t n_allowed,
                             int* out) -> std::optional<Value> {
    if (!call_arg_supplied(call, index)) {
      return std::nullopt;
    }
    const Value mode_val = eval_node(call.as_call_arg(index), arena, registry, ctx);
    if (mode_val.is_error()) {
      return mode_val;
    }
    if (!coerce_mode_int(mode_val, allowed, n_allowed, out)) {
      return Value::error(ErrorCode::Value);
    }
    return std::nullopt;
  };
  if (const std::optional<Value> err = read_mode(match_index, kMatchModes, std::size(kMatchModes), &match_raw)) {
    return err;
  }
  if (const std::optional<Value> err = read_mode(search_index, kSearchModes, std::size(kSearchModes), &search_raw)) {
    return err;
  }

  *match_mode = static_cast<XMatchMode>(match_raw);
  *search_mode = static_cast<XSearchMode>(search_raw);
  if ((*match_mode == XMatchMode::Wildcard || *match_mode == XMatchMode::Regex) &&
      (*search_mode == XSearchMode::BinaryAsc || *search_mode == XSearchMode::BinaryDesc)) {
    return Value::error(ErrorCode::Value);
  }
  return std::nullopt;
}

// The validated operands of an XLOOKUP call: everything but the match
// itself and the fallback, which stay lazy. Shared by the value path and the
// reference path so both judge argument shape and modes identically.
struct XlookupPlan {
  Value lookup = Value::blank();
  std::vector<Value> lookup_cells;
  // A static same-workbook return_array is read cell by cell at its walked
  // rectangle (`return_by_reference`); any other is held in `return_cells`.
  std::vector<Value> return_cells;
  ReferenceTable return_table;
  bool return_by_reference = false;
  std::uint32_t r_rows = 0U;
  std::uint32_t r_cols = 0U;
  bool horizontal_lookup = false;
  // The width of the slice returned per match.
  std::uint32_t slice_extent = 0U;
  // Lanes the lookup_array declares; past `lookup_cells` they are blank.
  std::size_t declared_len = 0U;
  XMatchMode match_mode = XMatchMode::Exact;
  XSearchMode search_mode = XSearchMode::FirstToLast;
};

// A linear scan sees the blank lanes past a whole column's or row's walked cells as one blank, which
// `match_declared` places. A binary search probes the declared lanes itself.
void append_blank_tail(std::vector<Value>* cells, std::size_t declared_len, XSearchMode search_mode) {
  if (cells->size() < declared_len &&
      (search_mode == XSearchMode::FirstToLast || search_mode == XSearchMode::LastToFirst)) {
    cells->push_back(Value::blank());
  }
}

// True with `*table` walked when `arg` is a static same-workbook reference
// whose expansion is not empty; its cells are then those `expand_range`
// yields, read one at a time. Spilled, 3-D, external and computed return
// arrays, and an empty whole-axis expansion, answer false.
Expected<bool, ErrorCode> walked_return_table(const parser::AstNode& arg, Arena& arena,
                                              const FunctionRegistry& registry, const EvalContext& ctx,
                                              ReferenceTable* table) {
  ASSIGN_OR_RETURN(const bool by_reference, resolve_reference_table(arg, arena, ctx, table, TableWalk::kDeferred));
  if (!by_reference || table->external_book != nullptr) {
    return false;
  }
  // A cycle judgement sees the whole return_array read, as a full expansion notes it; the saved recalculation
  // mark counts only the cells the walk resolves.
  if (ctx.state() != nullptr && ctx.state()->judging_reads() &&
      !resolve_range_arg(arg, arena, registry, ctx.without_read_marks())) {
    return false;
  }
  ASSIGN_OR_RETURN(const auto walked, ctx.walked_range_rect(table->lhs, table->rhs));
  if (!walked.has_value()) {
    return false;
  }
  // The ceiling `expand_range` refuses the whole rectangle with.
  if (static_cast<std::uint64_t>(walked->rows()) * walked->cols() > kMaxRangeExpansionCells) {
    note_unknown_error_origin();
    return ErrorCode::Calc;
  }
  table->walked = *walked;
  table->walk_pending = false;
  return true;
}

Expected<XlookupPlan, Value> plan_xlookup(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                                          const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 3U || arity > 6U) {
    return Value::error(ErrorCode::Value);
  }

  XlookupPlan plan;

  // 1) lookup_value — errors propagate; a blank stays blank and finds blank
  //    cells (`BlankLookup::kBlank`).
  plan.lookup = eval_lookup_value(call, arena, registry, ctx);
  if (plan.lookup.is_error()) {
    return plan.lookup;
  }

  // 2) lookup_array — must be a 1-D range.
  ASSIGN_OR_RETURN_WITH(auto lookup_resolved, resolve_range_arg(call.as_call_arg(1), arena, registry, ctx),
                        Value::error);
  // A static reference is judged by its declared shape: `A:C` is 2-D
  // however few rows hold values, and `1:1` is a row even with one cell.
  std::uint32_t l_rows = lookup_resolved.rows;
  std::uint32_t l_cols = lookup_resolved.cols;
  const bool lookup_declared = static_reference_shape(call.as_call_arg(1), ctx, &l_rows, &l_cols);
  plan.lookup_cells = std::move(lookup_resolved.cells);
  if (l_rows != 1U && l_cols != 1U) {
    return Value::error(ErrorCode::Value);
  }

  // 3) return_array — its match axis must equal the lookup axis length.
  //    The lookup_array is 1-D; a vertical lookup (l_cols == 1) matches
  //    rows of return_array and may carry multiple columns (the matched
  //    row spills horizontally), a horizontal lookup (l_rows == 1) matches
  //    columns and may carry multiple rows (the matched column spills
  //    vertically). A 1x1 lookup defaults to the vertical convention.
  ASSIGN_OR_RETURN_WITH(plan.return_by_reference,
                        walked_return_table(call.as_call_arg(2), arena, registry, ctx, &plan.return_table),
                        Value::error);
  if (plan.return_by_reference) {
    plan.r_rows = plan.return_table.walked.rows();
    plan.r_cols = plan.return_table.walked.cols();
  } else {
    ASSIGN_OR_RETURN_WITH(auto return_resolved, resolve_range_arg(call.as_call_arg(2), arena, registry, ctx),
                          Value::error);
    plan.r_rows = return_resolved.rows;
    plan.r_cols = return_resolved.cols;
    plan.return_cells = std::move(return_resolved.cells);
  }
  plan.horizontal_lookup = l_rows == 1U && l_cols != 1U;
  // The number of result lanes parallel to the lookup axis, and the width
  // of the slice returned per match.
  const std::uint32_t lookup_len = static_cast<std::uint32_t>(plan.lookup_cells.size());
  const std::uint32_t match_extent = plan.horizontal_lookup ? plan.r_cols : plan.r_rows;
  plan.slice_extent = plan.horizontal_lookup ? plan.r_rows : plan.r_cols;
  // Two static references agree by declared shape (`A:A` never pairs with
  // `B1:B5`); the walked cells must then line up lane for lane.
  std::uint32_t r_shape_rows = plan.r_rows;
  std::uint32_t r_shape_cols = plan.r_cols;
  if (lookup_declared && static_reference_shape(call.as_call_arg(2), ctx, &r_shape_rows, &r_shape_cols) &&
      (plan.horizontal_lookup ? r_shape_cols : r_shape_rows) != (plan.horizontal_lookup ? l_cols : l_rows)) {
    return Value::error(ErrorCode::Value);
  }
  if (match_extent != lookup_len) {
    return Value::error(ErrorCode::Value);
  }

  // 5) match_mode and 6) search_mode (both optional).
  if (const std::optional<Value> mode_err =
          parse_xmatch_modes(call, 4U, 5U, arena, registry, ctx, &plan.match_mode, &plan.search_mode)) {
    return *mode_err;
  }
  plan.declared_len = lookup_len;
  if (lookup_declared && plan.return_by_reference) {
    plan.declared_len = plan.horizontal_lookup ? l_cols : l_rows;
    append_blank_tail(&plan.lookup_cells, plan.declared_len, plan.search_mode);
  }
  return plan;
}

// One query lane's scan result. A miss is kept apart from a query-cell error
// so only a true miss reaches XLOOKUP's if_not_found.
enum class MatchOutcomeKind : std::uint8_t { Hit, Miss, Error };
struct MatchOutcome {
  MatchOutcomeKind kind;
  std::size_t offset;
  Value error;
};

// XMATCH / XLOOKUP match_mode 3: the first (or, scanning from the end, last)
// cell whose text contains a match of `query` read as a regular expression.
// Numbers and booleans are searched by their text; blanks and errors never
// hit. An empty pattern hits the first scanned cell; an invalid one is
// #VALUE!. The scan stops at the first cell, in search order, that either
// matches or exhausts the match limit; the latter is REGEXTEST's error.
MatchOutcome regex_match_query(const std::vector<Value>& cells, const Value& query, XSearchMode search_mode) {
  auto pattern = coerce_to_text(query);
  if (!pattern) {
    return {MatchOutcomeKind::Error, SIZE_MAX, Value::error(pattern.error())};
  }
  const std::size_t n = cells.size();
  const bool reverse = search_mode == XSearchMode::LastToFirst;
  if (pattern.value().empty()) {
    if (n == 0U) {
      return {MatchOutcomeKind::Miss, SIZE_MAX, Value::blank()};
    }
    return {MatchOutcomeKind::Hit, reverse ? n - 1U : 0U, Value::blank()};
  }
  const RegexSearch search(pattern.value());
  if (!search.ok()) {
    return {MatchOutcomeKind::Error, SIZE_MAX, Value::error(ErrorCode::Value)};
  }
  for (std::size_t k = 0; k < n; ++k) {
    const std::size_t i = reverse ? n - 1U - k : k;
    if (cells[i].is_error() || cells[i].is_blank()) {
      continue;
    }
    auto text = coerce_to_text(cells[i]);
    if (!text) {
      continue;
    }
    const auto matched = search.matches(text.value());
    if (!matched) {
      return {MatchOutcomeKind::Error, SIZE_MAX, Value::error(matched.error())};
    }
    if (matched.value()) {
      return {MatchOutcomeKind::Hit, i, Value::blank()};
    }
  }
  return {MatchOutcomeKind::Miss, SIZE_MAX, Value::blank()};
}

MatchOutcome match_query(const std::vector<Value>& cells, std::size_t declared_len, const Value& query,
                         XMatchMode match_mode, XSearchMode search_mode, ExcelProfile profile) {
  if (query.is_error()) {
    return {MatchOutcomeKind::Error, SIZE_MAX, query};
  }
  if (match_mode == XMatchMode::Regex) {
    return regex_match_query(cells, query, search_mode);
  }
  const std::size_t offset = xlookup_scan(cells, declared_len, query, match_mode, search_mode, profile);
  if (offset == SIZE_MAX) {
    return {MatchOutcomeKind::Miss, SIZE_MAX, Value::blank()};
  }
  return {MatchOutcomeKind::Hit, offset, Value::blank()};
}

// `match_query` over cells `append_blank_tail` may have extended: searched from the end, the blank tail is hit at
// the last declared lane.
MatchOutcome match_declared(const std::vector<Value>& cells, std::size_t declared_len, const Value& query,
                            XMatchMode match_mode, XSearchMode search_mode, ExcelProfile profile) {
  MatchOutcome match = match_query(cells, declared_len, query, match_mode, search_mode, profile);
  if (match.kind == MatchOutcomeKind::Hit && search_mode == XSearchMode::LastToFirst && cells.size() < declared_len &&
      match.offset + 1U == cells.size() && cells.back().is_blank()) {
    match.offset = declared_len - 1U;
  }
  return match;
}

// The row (vertical lookup) or column (horizontal lookup) `offset` of the one-area reference `ref`, keeping its
// dynamic mark.
Value matched_slice(const Value& ref, bool horizontal, std::uint32_t offset, Arena& arena) {
  const RefArea& a = ref.as_ref().areas[0];
  DeclaredRect rect = ref_area_rect(a);
  if (horizontal) {
    rect.col_first = rect.col_last = a.col_first + offset;
  } else {
    rect.row_first = rect.row_last = a.row_first + offset;
  }
  return derived_area_ref(ref, rect, arena);
}

}  // namespace

/// XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found],
///        [match_mode], [search_mode])
///
/// Modern replacement for VLOOKUP / HLOOKUP. Scans `lookup_array` (a 1-D
/// row or column range) for `lookup_value` using the specified match and
/// search modes, then returns the corresponding cell from `return_array`.
///
/// `if_not_found` is evaluated only when the scan misses (short-circuit),
/// matching Excel's lazy behaviour so `XLOOKUP(...,1/0)` does not raise
/// `#DIV/0!` on a hit. Invalid `match_mode` / `search_mode` codes yield
/// `#VALUE!`.
///
/// A multi-column `return_array` (vertical lookup, e.g. `XLOOKUP(x, A1:A5,
/// B1:D5)`) spills the matched row across all return columns; a multi-row
/// `return_array` (horizontal lookup) spills the matched column. The
/// return_array's match axis must equal the lookup axis length, else
/// `#VALUE!`. When `lookup_value` is an array, each query is matched
/// independently and the result keeps the query array's shape; each hit
/// returns the first cell of its matched return slice.
Value eval_xlookup_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  if (const parser::AstNode* evaluated = evaluate_reference_args(call, 1U, 2U, arena, registry, ctx);
      evaluated != nullptr) {
    WholeAxisScope scope;
    scope.call = evaluated;
    return eval_xlookup_lazy(*evaluated, arena, registry, ctx.with_whole_axis_scope(&scope));
  }
  auto planned = plan_xlookup(call, arena, registry, ctx);
  if (!planned) {
    return planned.error();
  }
  const XlookupPlan& plan = planned.value();
  const Value& lookup = plan.lookup;
  const std::uint32_t r_cols = plan.r_cols;
  const bool horizontal_lookup = plan.horizontal_lookup;
  // Cell `across` of the slice matched at `off`; a reference is read past its walked cells too.
  const auto slice_cell = [&](std::size_t off, std::uint32_t across) -> Value {
    const auto row = horizontal_lookup ? across : static_cast<std::uint32_t>(off);
    const auto col = horizontal_lookup ? static_cast<std::uint32_t>(off) : across;
    if (!plan.return_by_reference) {
      return plan.return_cells[static_cast<std::size_t>(row) * r_cols + col];
    }
    const ReferenceTable& table = plan.return_table;
    return read_table_cell(table, table.walked.row_first - table.declared.row_first + row,
                           table.walked.col_first - table.declared.col_first + col, arena, registry, ctx);
  };

  const auto match_one = [&](const Value& query) {
    return match_declared(plan.lookup_cells, plan.declared_len, query, plan.match_mode, plan.search_mode,
                          ctx.excel_profile());
  };

  // Evaluate if_not_found at most once, and only after the first true miss.
  // A missed lane of an array lookup_value takes the top-left element of an
  // array fallback; a scalar lookup_value returns the array whole.
  std::optional<Value> fallback;
  const auto value_for_miss = [&](bool array_lane) -> Value {
    if (!fallback.has_value()) {
      if (call_arg_supplied(call, 3U)) {
        // A scalar lookup returns the fallback as it is: a `Ref` when it denotes one.
        fallback = eval_node_ref(call.as_call_arg(3), arena, registry, ctx);
      } else {
        fallback = Value::error(ErrorCode::NA);
      }
    }
    // A lane takes a fallback value only: a reference (of a blank, a number, text) is #VALUE!.
    if (array_lane && fallback->is_ref()) {
      return Value::error(ErrorCode::Value);
    }
    return array_lane && fallback->is_array() ? fallback->as_array()->cells[0] : *fallback;
  };

  if (lookup.is_array()) {
    return map_query_lanes(lookup, arena, [&](const Value& query) {
      const MatchOutcome match = match_one(query);
      Value output_value = Value::error(ErrorCode::NA);
      switch (match.kind) {
        case MatchOutcomeKind::Error:
          output_value = match.error;
          break;
        case MatchOutcomeKind::Miss:
          output_value = value_for_miss(/*array_lane=*/true);
          break;
        case MatchOutcomeKind::Hit:
          // One scalar per query lane: the first cell of the matched slice.
          output_value = slice_cell(match.offset, 0U);
          break;
      }
      return output_value;
    });
  }

  const MatchOutcome match = match_one(lookup);
  if (match.kind == MatchOutcomeKind::Error) {
    return match.error;
  }
  if (match.kind == MatchOutcomeKind::Miss) {
    return value_for_miss(/*array_lane=*/false);
  }

  // Translate offset -> return slice. For a scalar lookup_value, preserve
  // the existing multi-cell return behavior: the matched row (vertical
  // lookup) or column (horizontal lookup) spills as an array.
  const std::size_t off = match.offset;
  // A return_array written as a reference returns the matched slice as a reference.
  if (is_reference_token(call.as_call_arg(2))) {
    const Value return_ref = eval_node_ref(call.as_call_arg(2), arena, registry, ctx);
    if (is_one_area_ref(return_ref)) {
      return matched_slice(return_ref, horizontal_lookup, static_cast<std::uint32_t>(off), arena);
    }
  }
  if (plan.slice_extent == 1U) {
    return read_whole_element(slice_cell(off, 0U));
  }
  const std::uint32_t count = plan.slice_extent;
  return build_derived_array_value(horizontal_lookup ? count : 1U, horizontal_lookup ? 1U : count, arena,
                                   [&](Value* buffer) {
                                     for (std::uint32_t i = 0; i < count; ++i) {
                                       buffer[i] = slice_cell(off, i);
                                     }
                                   });
}

/// XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])
///
/// Modern replacement for MATCH. Returns the 1-based position of
/// `lookup_value` in `lookup_array`, or `#N/A` when no match is found.
/// Share the `xlookup_scan` machinery with XLOOKUP; validation of match /
/// search mode codes is identical (invalid codes -> `#VALUE!`).
Value eval_xmatch_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2U || arity > 4U) {
    return Value::error(ErrorCode::Value);
  }

  const Value lookup = eval_lookup_value(call, arena, registry, ctx);
  if (lookup.is_error()) {
    return lookup;
  }

  ASSIGN_OR_RETURN_WITH(auto resolved, resolve_range_arg(call.as_call_arg(1), arena, registry, ctx), Value::error);
  std::uint32_t rows = std::max(resolved.rows, resolved.declared_rows);
  std::uint32_t cols = std::max(resolved.cols, resolved.declared_cols);
  std::vector<Value> cells = std::move(resolved.cells);
  (void)static_reference_shape(call.as_call_arg(1), ctx, &rows, &cols);
  if (rows != 1U && cols != 1U) {
    return Value::error(ErrorCode::Value);
  }

  XMatchMode match_mode = XMatchMode::Exact;
  XSearchMode search_mode = XSearchMode::FirstToLast;
  if (const std::optional<Value> mode_err =
          parse_xmatch_modes(call, 2U, 3U, arena, registry, ctx, &match_mode, &search_mode)) {
    return *mode_err;
  }
  const std::size_t declared_len = std::max(rows, cols);
  append_blank_tail(&cells, declared_len, search_mode);
  if (declared_len == 0U) {
    return Value::error(ErrorCode::NA);
  }

  const auto match_position = [&](const Value& query) -> Value {
    const MatchOutcome match = match_declared(cells, declared_len, query, match_mode, search_mode, ctx.excel_profile());
    if (match.kind == MatchOutcomeKind::Error) {
      return match.error;
    }
    if (match.kind == MatchOutcomeKind::Miss) {
      return Value::error(ErrorCode::NA);
    }
    return Value::number(static_cast<double>(match.offset + 1U));
  };
  if (lookup.is_array()) {
    return map_query_lanes(lookup, arena, match_position);
  }
  return match_position(lookup);
}

}  // namespace eval
}  // namespace formulon
