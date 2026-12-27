//
// Shared helpers for the CF evaluator: comparison primitives, the
// `ColorScalePopulation` cache shape, percentile interpolation, and the
// stateless date / weekday helpers used by `TimePeriod`.
//
// This header is internal to the `cf/` subsystem; callers outside the
// CF evaluator should keep using the public APIs declared in
// `cf/cf_evaluator.h`. The split exists so the rule-match and
// scale-evaluator TUs can share the same primitives without a single
// monolithic `cf_evaluator.cpp`.

#ifndef FORMULON_CF_CF_HELPERS_H_
#define FORMULON_CF_CF_HELPERS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "cf/cf_evaluator.h"
#include "cf/cf_types.h"
#include "excel_profile.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
class Sheet;
namespace parser {
class AstNode;
}  // namespace parser
}  // namespace formulon

namespace formulon::cf {

/// Sorted ascending numeric population gathered from a sqref. The full
/// definition lives here so `CFEvalContext::cached_population` (declared
/// in `cf/cf_evaluator.h` via forward decl) carries a pointer with a
/// known layout to every TU inside the CF subsystem. External callers
/// only see the forward declaration in `cf/cf_evaluator.h`.
struct ColorScalePopulation {
  std::vector<double> sorted;  // ascending
  double min = 0.0;
  double max = 0.0;
  double mean = 0.0;           // computed from `sorted` in ascending order
  double sample_stddev = 0.0;  // Bessel-corrected; 0 for fewer than two samples
};

/// Per-block counts for DuplicateValues / UniqueValues. Keys use the shared
/// typed value identity at `profile`/`kCompare`, so cross-kind equality stays
/// false. NaNs are omitted because a NaN never equals itself under IEEE `==`.
struct DuplicateValuePopulation {
  ExcelProfile profile = default_excel_profile();
  std::unordered_map<std::string, std::size_t> keys;
};

/// Parsed roots reused by one prepared CF walk. A null value records a parse
/// failure so malformed sources do not consume arena space again for each
/// target cell. The map owns source keys and indices; AST nodes remain in the
/// private persistent arena, while shifted trees and evaluation results use
/// the reusable scratch arena.
struct PreparedCfFormulaCache {
  std::unordered_map<std::string, std::size_t> indices;
  std::vector<const parser::AstNode*> roots;
  std::optional<Arena> persistent_arena;
  std::optional<Arena> scratch_arena;
  std::size_t available_bytes = 0;
  std::size_t initial_chunk_bytes = 4096;
  bool resource_failure = false;

  /// Creates the private root arena from the caller's remaining capacity.
  /// The caller arena itself is never used for prepared formula allocations.
  void initialize(const Arena& caller_arena);

  /// Recreates scratch with only the capacity left after persistent roots.
  void create_scratch();

  /// Latches exhaustion before scratch is reset or destroyed.
  void capture_resource_failure(bool state_out_of_memory = false) noexcept;
};

namespace helpers {

/// Divisor turning a percent figure into a fraction.
inline constexpr double kPercentDivisor = 100.0;

// ---------------------------------------------------------------------------
// Literal-operand machinery for `cellIs` rules.
// ---------------------------------------------------------------------------

/// Small literal-only operand used by the `cellIs` evaluator. Owns its
/// text payload (unlike `Value::Text`, which is a non-owning view), so
/// it can survive parse helpers' stack frames without an arena.
struct LiteralOperand {
  enum class Kind : std::uint8_t { Number, Bool, Text };
  Kind kind = Kind::Number;
  double number_value = 0.0;
  bool bool_value = false;
  std::string text_value;

  static LiteralOperand number(double value) {
    LiteralOperand operand;
    operand.kind = Kind::Number;
    operand.number_value = value;
    return operand;
  }
  static LiteralOperand boolean(bool value) {
    LiteralOperand operand;
    operand.kind = Kind::Bool;
    operand.bool_value = value;
    return operand;
  }
  static LiteralOperand text(std::string value) {
    LiteralOperand operand;
    operand.kind = Kind::Text;
    operand.text_value = std::move(value);
    return operand;
  }
};

/// True when `source` is one quoted text literal: it opens and closes with `"`
/// and every quote between is half of a `""` pair. `"a"&"b"` is a formula.
bool is_quoted_text_literal(std::string_view source);

/// Parses a `cellIs` formula source as a literal. Excel emits cellIs
/// `formula1` / `formula2` as either a bare number (`10`, `-3.5`), a
/// boolean keyword (`TRUE` / `FALSE`), or a quoted string with `""`
/// double-quote escapes. Anything else (a reference, an arithmetic
/// expression) returns `nullopt`; the formula evaluator covers those
/// operand shapes via `parse_shift_evaluate`.
std::optional<LiteralOperand> parse_literal(const std::string& source);

/// Three-way compare of `cell` against a literal operand. Returns
/// `nullopt` when the kinds are incompatible (e.g. text rule against a
/// numeric cell, any rule against an error cell).
std::optional<int> compare_cell_to_literal(const Value& cell, const LiteralOperand& operand);

/// Folds an evaluated `Value` into the literal-operand machinery so the
/// existing comparison helpers can stay the only path. Errors, blanks,
/// arrays, refs, and lambdas have no useful CellIs interpretation; they
/// produce `nullopt`.
std::optional<LiteralOperand> value_to_operand(const Value& evaluated);

/// Parses, shifts, and evaluates `source` as the body of a CF formula
/// anchored at `ctx.anchor` and applied at `ctx.target`. Parser errors,
/// arena exhaustion, and out-of-bounds shifts surface as Excel `#NAME?`
/// values so the caller can decide how to interpret them.
Value parse_shift_evaluate(const std::string& source, const CFEvalContext& ctx);

/// Returns the operand for a `cellIs` formula source, preferring the
/// literal-parser fast path (no parser instantiation, no arena traffic)
/// and falling back to the formula evaluator when the source isn't a
/// bare literal.
std::optional<LiteralOperand> cell_is_operand(const std::string& source, const CFEvalContext& ctx);

// ---------------------------------------------------------------------------
// Population gathering / caching.
// ---------------------------------------------------------------------------

/// Cross-kind=false equality used for duplicate detection. Numbers
/// compare by exact IEEE-754 equality. Text uses ASCII case-insensitive
/// equality. Booleans compare by identity. Errors and blanks never
/// participate.
bool cf_values_equal(const Value& lhs, const Value& rhs);

/// Counts how many cells inside `sqref` (read spill-aware via
/// `Sheet::resolve_cell_value`) carry a value equal to `target` under
/// `cf_values_equal`.
std::size_t count_matches_in_sqref(const Value& target, const std::vector<CFCellRange>& sqref, const Sheet& sheet);

/// Collects every numeric value in `sqref`. Booleans and text are
/// skipped — Excel's AboveAverage / Top10 / scale-family rules use the
/// numeric-only population.
std::vector<double> collect_numeric_values(const std::vector<CFCellRange>& sqref, const Sheet& sheet);

double mean_of(const std::vector<double>& values);

/// Sample standard deviation (Bessel-corrected, n-1). Returns 0 when
/// fewer than 2 numeric values are present so the threshold collapses to
/// the mean and the rule still produces a well-defined match.
double sample_stddev(const std::vector<double>& values, double mean);

/// Gathers the numeric population for `sqref` and sorts it ascending.
ColorScalePopulation gather_population(const std::vector<CFCellRange>& sqref, const Sheet& sheet);

/// True for a number (NaN excluded), boolean or text: the kinds DuplicateValues /
/// UniqueValues count.
bool duplicate_eligible(const Value& value);

/// Builds a per-block count cache using the same type separation and text
/// collation as `cf_values_equal`. Every occurrence in every sqref rectangle
/// is counted, including overlaps.
DuplicateValuePopulation gather_duplicate_population(const std::vector<CFCellRange>& sqref, const Sheet& sheet,
                                                     ExcelProfile profile);

/// Looks up a target in a duplicate-value cache. Returns zero for errors,
/// blanks, arrays and other non-scalar kinds.
std::size_t count_matches_in_population(const Value& target, const DuplicateValuePopulation& population);

/// Returns the cached population from `ctx` when present; otherwise
/// gathers from the sheet into `fallback` and returns it. The returned
/// reference is valid for as long as `fallback` (or the cache pointer)
/// outlives the call site. Callers stack-allocate `fallback`.
const ColorScalePopulation& ensure_population(const CFEvalContext& ctx, ColorScalePopulation& fallback);

/// Returns a pointer to the numeric population usable for `cell_value`.
/// Returns `nullptr` when the context lacks a sqref / sheet, when the
/// cell is not numeric, or when the population is empty.
const ColorScalePopulation* numeric_population_for_cell(const Value& cell_value, const CFEvalContext& ctx,
                                                        ColorScalePopulation& fallback);

// ---------------------------------------------------------------------------
// Numeric utilities consumed by the scale evaluators and `Top10` rank
// resolution.
// ---------------------------------------------------------------------------

/// `PERCENTILE.INC`: linear interpolation between sorted points.
/// `percentile` is clamped to `[0, 1]`. For empty populations the caller
/// short-circuits.
double percentile_inc(const std::vector<double>& sorted, double percentile);

/// Fraction of the way from `low` to `high` at `value`. Uses the existing
/// subtraction/division when the span is finite, and scales finite endpoints
/// only when their span overflows.
double interval_fraction(double value, double low, double high);

/// Linear interpolation from `low` to `high`. Uses the existing arithmetic
/// for finite spans and a weighted sum only when finite endpoints overflow.
double interpolate_interval(double low, double high, double fraction);

/// Parses a textual double (full match required, no trailing junk).
/// Used by the CFVO threshold resolver and `parse_literal`.
std::optional<double> parse_double(std::string_view source);

// ---------------------------------------------------------------------------
// Month arithmetic used by the `TimePeriod` `LastMonth` / `NextMonth` buckets.
// ---------------------------------------------------------------------------

struct YearMonth {
  int year;
  unsigned month;  // 1..12

  friend bool operator==(YearMonth lhs, YearMonth rhs) noexcept {
    return lhs.year == rhs.year && lhs.month == rhs.month;
  }
};

YearMonth year_month_from_serial(double serial_floor, bool date1904 = false);

/// Shifts `anchor` by `delta_months`, normalising the result back into
/// the canonical `1..12` month range.
YearMonth shift_year_month(YearMonth anchor, int delta_months);

}  // namespace helpers
}  // namespace formulon::cf

#endif  // FORMULON_CF_CF_HELPERS_H_
