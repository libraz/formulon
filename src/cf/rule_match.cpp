//
// Per-rule-kind matching for the CF evaluator. See rule_match.h /
// cf/cf_evaluator.h for the contract; the public `match_rule(...)`
// overloads are defined here.

#include "cf/rule_match.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "cf/cf_evaluator.h"
#include "cf/cf_helpers.h"
#include "cf/cf_types.h"
#include "cf/scale_evaluator.h"
#include "eval/builtins/text_detail.h"
#include "eval/coerce.h"
#include "eval/collation.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "utils/date_time.h"
#include "utils/strings.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon::cf {

namespace {

// ---------------------------------------------------------------------------
// CellIs — literal-only fast path (value-only overload).
// ---------------------------------------------------------------------------

// Shared cellIs comparison; formula1 / formula2 text resolves through the
// evaluator when `ctx` is given, otherwise as a literal.
bool match_cell_is_with(const CFRule& rule, const Value& cell_value, const CFEvalContext* ctx) {
  const auto resolve_operand = [ctx](const std::string& source) {
    return ctx != nullptr ? helpers::cell_is_operand(source, *ctx) : helpers::parse_literal(source);
  };
  if (!rule.op.has_value() || !rule.formula1.has_value()) {
    return false;
  }

  const auto operand1 = resolve_operand(*rule.formula1);
  if (!operand1.has_value()) {
    return false;
  }

  const CellIsOperator cell_op = *rule.op;
  if (cell_op == CellIsOperator::Between || cell_op == CellIsOperator::NotBetween) {
    if (!rule.formula2.has_value()) {
      return false;
    }
    const auto operand2 = resolve_operand(*rule.formula2);
    if (!operand2.has_value()) {
      return false;
    }
    const auto lo_cmp = helpers::compare_cell_to_literal(cell_value, *operand1);
    const auto hi_cmp = helpers::compare_cell_to_literal(cell_value, *operand2);
    if (!lo_cmp.has_value() || !hi_cmp.has_value()) {
      return false;
    }
    // The bounds are unordered: `between 10 and 1` is `between 1 and 10`.
    const bool inside = (*lo_cmp >= 0 && *hi_cmp <= 0) || (*lo_cmp <= 0 && *hi_cmp >= 0);
    return cell_op == CellIsOperator::Between ? inside : !inside;
  }

  const auto cmp = helpers::compare_cell_to_literal(cell_value, *operand1);
  if (!cmp.has_value()) {
    return false;
  }
  switch (cell_op) {
    case CellIsOperator::LessThan:
      return *cmp < 0;
    case CellIsOperator::LessThanOrEqual:
      return *cmp <= 0;
    case CellIsOperator::Equal:
      return *cmp == 0;
    case CellIsOperator::NotEqual:
      return *cmp != 0;
    case CellIsOperator::GreaterThanOrEqual:
      return *cmp >= 0;
    case CellIsOperator::GreaterThan:
      return *cmp > 0;
    case CellIsOperator::Between:
    case CellIsOperator::NotBetween:
      return false;  // Already handled above; here only for switch coverage.
  }
  return false;
}

bool match_cell_is(const CFRule& rule, const Value& cell_value) {
  return match_cell_is_with(rule, cell_value, nullptr);
}

// ---------------------------------------------------------------------------
// ContainsBlanks / NotContainsBlanks.
// ---------------------------------------------------------------------------

// Excel stores and evaluates a Blanks CF rule as `LEN(TRIM(A1))=0`, so a
// formula-produced empty string or a whitespace-only cell counts as blank,
// not only a truly empty cell. Mirrors TRIM's own trimmable-character set
// (ASCII space; the ideographic space U+3000 under a DBCS profile only) — see text.cpp's `Trim`.
bool is_cf_blank(const Value& cell_value) {
  if (cell_value.is_blank()) {
    return true;
  }
  if (!cell_value.is_text()) {
    return false;
  }
  const std::string_view text = cell_value.as_text();
  for (std::size_t i = 0; i < text.size();) {
    if (text[i] == ' ') {
      ++i;
      continue;
    }
    if (i + 3 <= text.size() && static_cast<unsigned char>(text[i]) == 0xE3u &&
        static_cast<unsigned char>(text[i + 1]) == 0x80u && static_cast<unsigned char>(text[i + 2]) == 0x80u &&
        eval::text_detail::uses_dbcs_profile()) {
      i += 3;
      continue;
    }
    return false;
  }
  return true;
}

// ---------------------------------------------------------------------------
// Text family — containsText / notContainsText / beginsWith / endsWith.
// ---------------------------------------------------------------------------

// Used for a loaded rule that carries no stored formula; with one, the
// formula decides (see the context-aware `match_rule`).
//
// Excel's text-family rules are built on the displayed text of the cell,
// not its raw kind. A number or blank cell is coerced to its General
// rendering (`512`, ``) before the test. Each rule means the formula Excel
// stores with it: `SEARCH(text, cell)` for the contains forms (wildcards
// included), `LEFT(cell, LEN(text)) = text` / `RIGHT(...)` for the others.
//
// The negative form (`NotContainsText`) is the predicate complement: a
// cell that does not contain the needle matches. A non-text cell never
// contains a non-empty needle, so the negation fires on numeric / blank
// cells — Excel highlights them. Error cells follow the stored formulas:
// `ISERROR(SEARCH(..))` is TRUE for an error, so NotContainsText matches,
// while the other three propagate the error and do not match.
bool match_text_rule(const CFRule& rule, const Value& cell_value) {
  if (!rule.text.has_value()) {
    return false;
  }
  if (cell_value.is_error()) {
    return rule.type == RuleType::NotContainsText;
  }
  const auto coerced = eval::coerce_to_text(cell_value);
  if (!coerced.has_value()) {
    // Arrays / refs / lambdas have no scalar rendering; treat as inert.
    return false;
  }
  const std::string& cell_text = coerced.value();
  const std::string& needle = *rule.text;
  const auto contains = [&]() {
    return needle.empty() || eval::text_detail::find_folded(cell_text, needle, 0U,
                                                            eval::text_detail::SearchUnit::Utf16) != std::string::npos;
  };
  const auto edge_equals = [&](bool from_end) {
    const std::uint32_t width = utf16_units_in(needle);
    const std::uint32_t total = utf16_units_in(cell_text);
    const std::uint32_t start = from_end && total > width ? total - width : 0U;
    return eval::collate(utf16_substring(cell_text, start, width), needle, eval::current_eval_profile(),
                         eval::CollationStrength::kCompare) == 0;
  };
  switch (rule.type) {
    case RuleType::ContainsText:
      return contains();
    case RuleType::NotContainsText:
      return !contains();
    case RuleType::BeginsWith:
      return edge_equals(false);
    case RuleType::EndsWith:
      return edge_equals(true);
    default:
      return false;
  }
}

// ---------------------------------------------------------------------------
// CellIs — formula-evaluator fallback (context-aware overload).
// ---------------------------------------------------------------------------

// Same shape as `match_cell_is`, but resolves non-literal formula1 /
// formula2 through the formula evaluator so cellIs rules with
// references or arithmetic operands work end-to-end.
bool match_cell_is_via_evaluator(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  return match_cell_is_with(rule, cell_value, &ctx);
}

// ---------------------------------------------------------------------------
// Expression rules.
// ---------------------------------------------------------------------------

// Excel's expression-rule truthiness: only a non-zero number or
// `TRUE` triggers a match. Text, errors, blanks, and arrays do not.
bool value_is_truthy(const Value& value) {
  if (value.is_boolean()) {
    return value.as_boolean();
  }
  if (value.is_number()) {
    return value.as_number() != 0.0;
  }
  return false;
}

bool match_expression(const CFRule& rule, const CFEvalContext& ctx) {
  if (!rule.formula1.has_value()) {
    return false;
  }
  const Value evaluated = helpers::parse_shift_evaluate(*rule.formula1, ctx);
  return value_is_truthy(evaluated);
}

// ---------------------------------------------------------------------------
// TimePeriod — bucket a date serial against `today_serial`.
//
// Excel's TimePeriod buckets are inclusive day-aligned ranges. The
// helpers floor to the integer serial (drop time-of-day) before any
// bucket comparison so a cell carrying `2024-03-15 13:30` matches the
// bucket for `2024-03-15` regardless of fractional time.
// ---------------------------------------------------------------------------

constexpr int kDaysPerWeek = 7;
constexpr double kLast7DaysSpan = 6.0;       // today - 6 ... today inclusive
constexpr double kWeekLastDayOffset = 6.0;   // Sunday + 6 = Saturday
constexpr double kPriorWeekDayOffset = 1.0;  // Sunday - 1 = prior Saturday

bool match_time_period(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  if (!rule.time_period.has_value() || !ctx.today_serial.has_value()) {
    return false;
  }
  // The workbook's epoch, so `cell_serial`/`today` decode onto the same
  // civil calendar they were stored under; a null `eval_ctx` (no
  // workbook to consult) falls back to the 1900 system, matching
  // `ymd_from_serial`'s own default.
  const bool date1904 = ctx.eval_ctx != nullptr && ctx.eval_ctx->date1904();
  double number = 0.0;
  if (cell_value.is_number()) {
    number = cell_value.as_number();
  } else if (cell_value.is_text()) {
    // A date or number text reads as the type's stored formula coerces it.
    bool from_date_text = false;
    const Expected<double, ErrorCode> parsed = eval::coerce_text_to_number(cell_value.as_text(), &from_date_text);
    if (!parsed.has_value()) {
      return false;
    }
    number = parsed.value() - (from_date_text && date1904 ? date_time::kDate1904EpochGap : 0.0);
  } else {
    return false;
  }
  const double cell_serial = std::floor(number);
  if (cell_serial < 0.0) {
    return false;
  }
  const double today = std::floor(*ctx.today_serial);

  switch (*rule.time_period) {
    case TimePeriod::Today:
      return cell_serial == today;
    case TimePeriod::Yesterday:
      return cell_serial == today - 1.0;
    case TimePeriod::Tomorrow:
      return cell_serial == today + 1.0;
    case TimePeriod::Last7Days:
      return cell_serial >= today - kLast7DaysSpan && cell_serial <= today;
    case TimePeriod::ThisWeek: {
      const double sunday = date_time::sunday_of_week(today, date1904);
      return cell_serial >= sunday && cell_serial <= sunday + kWeekLastDayOffset;
    }
    case TimePeriod::LastWeek: {
      const double sunday = date_time::sunday_of_week(today, date1904);
      return cell_serial >= sunday - kDaysPerWeek && cell_serial <= sunday - kPriorWeekDayOffset;
    }
    case TimePeriod::NextWeek: {
      const double sunday = date_time::sunday_of_week(today, date1904);
      return cell_serial >= sunday + kDaysPerWeek && cell_serial <= sunday + kDaysPerWeek + kWeekLastDayOffset;
    }
    case TimePeriod::ThisMonth:
      return helpers::year_month_from_serial(cell_serial, date1904) == helpers::year_month_from_serial(today, date1904);
    case TimePeriod::LastMonth:
      return helpers::year_month_from_serial(cell_serial, date1904) ==
             helpers::shift_year_month(helpers::year_month_from_serial(today, date1904), -1);
    case TimePeriod::NextMonth:
      return helpers::year_month_from_serial(cell_serial, date1904) ==
             helpers::shift_year_month(helpers::year_month_from_serial(today, date1904), 1);
  }
  return false;
}

// ---------------------------------------------------------------------------
// DuplicateValues / UniqueValues — population statistics over the sqref.
// ---------------------------------------------------------------------------

bool match_duplicate_or_unique(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  if (ctx.sqref == nullptr || ctx.eval_ctx == nullptr || ctx.eval_ctx->current_sheet() == nullptr) {
    return false;
  }
  if (!helpers::duplicate_eligible(cell_value)) {
    return false;
  }
  DuplicateValuePopulation fallback;
  const DuplicateValuePopulation* population = ctx.cached_duplicates;
  if (population == nullptr) {
    fallback =
        helpers::gather_duplicate_population(*ctx.sqref, *ctx.eval_ctx->current_sheet(), ctx.eval_ctx->excel_profile());
    population = &fallback;
  }
  const std::size_t count = helpers::count_matches_in_population(cell_value, *population);
  switch (rule.type) {
    case RuleType::DuplicateValues:
      return count >= 2;
    case RuleType::UniqueValues:
      return count == 1;
    default:
      return false;
  }
}

// ---------------------------------------------------------------------------
// AboveAverage / Top10 — population statistics over the sqref.
//
// Both rules collect the numeric population from `ctx.sqref` (booleans
// and text are excluded — Excel folds them into the rule via SUMPRODUCT
// in the generated formula). Errors and blanks never participate.
// ---------------------------------------------------------------------------

constexpr std::int32_t kDefaultTop10Rank = 10;

bool match_above_average(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  ColorScalePopulation fallback;
  const ColorScalePopulation* pop = helpers::numeric_population_for_cell(cell_value, ctx, fallback);
  if (pop == nullptr) {
    return false;
  }
  double threshold = pop->mean;
  bool inclusive = rule.equal_average;
  if (rule.std_dev.has_value() && *rule.std_dev > 0.0) {
    const double offset = *rule.std_dev * pop->stddev;
    threshold = rule.above_average ? pop->mean + offset : pop->mean - offset;
    // A deviation rule admits a value on its threshold, whatever equalAverage says.
    inclusive = true;
  }

  const double cell = cell_value.as_number();
  if (rule.above_average) {
    return inclusive ? cell >= threshold : cell > threshold;
  }
  return inclusive ? cell <= threshold : cell < threshold;
}

// Resolves the rank index `n` for Top10 — the cell-count to highlight
// before tie-inclusion expands the matched set. Excel clamps to
// `[1, count]` and uses floor-truncation when interpreting `rank` as a
// percent of the population.
std::size_t resolve_top10_rank(const CFRule& rule, std::size_t population) {
  const std::int32_t raw_rank = rule.rank.value_or(kDefaultTop10Rank);
  if (raw_rank <= 0 || population == 0) {
    return 0;
  }
  std::int64_t resolved = raw_rank;
  if (rule.percent) {
    resolved = static_cast<std::int64_t>(
        std::floor(static_cast<double>(population) * static_cast<double>(raw_rank) / helpers::kPercentDivisor));
  }
  if (resolved < 1) {
    resolved = 1;
  }
  if (resolved > static_cast<std::int64_t>(population)) {
    resolved = static_cast<std::int64_t>(population);
  }
  return static_cast<std::size_t>(resolved);
}

bool match_top10(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  ColorScalePopulation fallback;
  const ColorScalePopulation* pop = helpers::numeric_population_for_cell(cell_value, ctx, fallback);
  if (pop == nullptr) {
    return false;
  }
  const std::size_t rank_n = resolve_top10_rank(rule, pop->sorted.size());
  if (rank_n == 0) {
    return false;
  }

  // Sorted ascending: bottom-N threshold is `sorted[rank_n - 1]` (the
  // n-th smallest); top-N threshold is `sorted[count - rank_n]` (the
  // n-th largest). Tie inclusion comes from `<=` / `>=` against the
  // threshold so cells equal to the rank cutoff still match.
  const double cell = cell_value.as_number();
  if (rule.bottom) {
    const double threshold = pop->sorted[rank_n - 1];
    return cell <= threshold;
  }
  const double threshold = pop->sorted[pop->sorted.size() - rank_n];
  return cell >= threshold;
}

}  // namespace

// ---------------------------------------------------------------------------
// Public `match_rule` overloads.
// ---------------------------------------------------------------------------

bool match_rule(const CFRule& rule, const Value& cell_value) {
  switch (rule.type) {
    case RuleType::ContainsBlanks:
      return is_cf_blank(cell_value);
    case RuleType::NotContainsBlanks:
      // An error cell is not blank, so it matches.
      return !is_cf_blank(cell_value);
    case RuleType::ContainsErrors:
      return cell_value.is_error();
    case RuleType::NotContainsErrors:
      return !cell_value.is_error();
    case RuleType::CellIs:
      return match_cell_is(rule, cell_value);
    case RuleType::ContainsText:
    case RuleType::NotContainsText:
    case RuleType::BeginsWith:
    case RuleType::EndsWith:
      return match_text_rule(rule, cell_value);
    // Rule types that need a context-aware evaluation never match in the
    // value-only overload.
    case RuleType::Expression:
    case RuleType::ColorScale:
    case RuleType::DataBar:
    case RuleType::IconSet:
    case RuleType::Top10:
    case RuleType::AboveAverage:
    case RuleType::TimePeriod:
    case RuleType::DuplicateValues:
    case RuleType::UniqueValues:
      return false;
  }
  return false;
}

bool match_rule(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  switch (rule.type) {
    case RuleType::Expression:
      return match_expression(rule, ctx);
    case RuleType::CellIs:
      return match_cell_is_via_evaluator(rule, cell_value, ctx);
    case RuleType::TimePeriod:
      return match_time_period(rule, cell_value, ctx);
    case RuleType::DuplicateValues:
    case RuleType::UniqueValues:
      return match_duplicate_or_unique(rule, cell_value, ctx);
    case RuleType::AboveAverage:
      return match_above_average(rule, cell_value, ctx);
    case RuleType::Top10:
      return match_top10(rule, cell_value, ctx);
    case RuleType::ColorScale:
      return scales::resolve_color_scale(rule, cell_value, ctx).has_value();
    case RuleType::DataBar:
      return scales::resolve_data_bar(rule, cell_value, ctx).has_value();
    case RuleType::IconSet:
      return scales::resolve_icon_set(rule, cell_value, ctx).has_value();
    case RuleType::ContainsText:
    case RuleType::NotContainsText:
    case RuleType::BeginsWith:
    case RuleType::EndsWith:
      // Excel formats by the stored formula; `text` is only the dialog
      // operand, so a rule with no formula formats nothing.
      return match_expression(rule, ctx);
    case RuleType::ContainsBlanks:
    case RuleType::ContainsErrors:
      // Excel draws these by the stored formula; a rule stored without one draws by its type.
      return rule.formula1.has_value() ? match_expression(rule, ctx) : match_rule(rule, cell_value);
    case RuleType::NotContainsBlanks:
    case RuleType::NotContainsErrors:
      return match_rule(rule, cell_value);
  }
  return false;
}

}  // namespace formulon::cf
