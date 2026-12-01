#include "cf/validation_eval.h"

#include <algorithm>
#include <cmath>
#include <cstdlib>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "cf/cf_evaluator.h"
#include "cf/cf_helpers.h"
#include "eval/coerce.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/name_env.h"
#include "eval/number_parse.h"
#include "eval/recalc_engine.h"
#include "eval/text_format/display_text.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/resource_budget.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"
#include "workbook.h"

namespace formulon {
namespace {

// DataValidation::type / ::op encodings (see sheet.h).
constexpr std::uint8_t kTypeNone = 0;
constexpr std::uint8_t kTypeWhole = 1;
constexpr std::uint8_t kTypeDecimal = 2;
constexpr std::uint8_t kTypeList = 3;
constexpr std::uint8_t kTypeDate = 4;
constexpr std::uint8_t kTypeTime = 5;
constexpr std::uint8_t kTypeTextLength = 6;
constexpr std::uint8_t kTypeCustom = 7;

constexpr std::uint8_t kOpBetween = 0;
constexpr std::uint8_t kOpNotBetween = 1;
constexpr std::uint8_t kOpEqual = 2;
constexpr std::uint8_t kOpNotEqual = 3;
constexpr std::uint8_t kOpGreaterThan = 4;
constexpr std::uint8_t kOpLessThan = 5;
constexpr std::uint8_t kOpGreaterThanOrEqual = 6;
constexpr std::uint8_t kOpLessThanOrEqual = 7;

bool contains(const DataValidation& dv, std::uint32_t row, std::uint32_t col) {
  return std::any_of(dv.ranges.begin(), dv.ranges.end(), [&](const MergeRange& r) {
    return row >= r.first_row && row <= r.last_row && col >= r.first_col && col <= r.last_col;
  });
}

// Top-left corner of the bounding box of the rule's sqref.
CellAddress anchor_of(const DataValidation& dv) {
  CellAddress a{0U, 0U};
  bool first = true;
  for (const MergeRange& r : dv.ranges) {
    a.row = first ? r.first_row : std::min(a.row, r.first_row);
    a.col = first ? r.first_col : std::min(a.col, r.first_col);
    first = false;
  }
  return a;
}

/// Evaluation environment shared by every formula of one call.
struct Evaluator {
  const Workbook& wb;
  const Sheet& sheet;
  CellAddress anchor;
  CellAddress target;
  Arena arena{kDefaultArenaChunkBytes, kMaxEvalArenaBytes};
  eval::EvalState state;
  eval::EvalContext eval_ctx;
  const eval::FunctionRegistry* registry;

  Evaluator(const Workbook& w, const Sheet& s, CellAddress anc, CellAddress tgt, const eval::FunctionRegistry* reg)
      : wb(w), sheet(s), anchor(anc), target(tgt), eval_ctx(w, s, state), registry(reg) {
    state.hold_cycle_members();
  }

  Value run(const std::string& source, const eval::EvalContext* scope = nullptr) {
    cf::CFEvalContext ctx;
    ctx.anchor = anchor;
    ctx.target = target;
    ctx.arena = &arena;
    ctx.registry = registry;
    ctx.eval_ctx = scope != nullptr ? scope : &eval_ctx;
    return cf::helpers::parse_shift_evaluate(source, ctx);
  }

  /// Evaluates `source` to a scalar as Excel evaluates a validation formula: as a legacy formula, its `@`s taking
  /// the top-left cell of their areas; an array result is reduced to its first element.
  Value scalar(const std::string& source) {
    const eval::EvalContext top_left = eval_ctx.with_intersection_at_top_left();
    return run(wb.with_legacy_intersections(source, wb.sheet_index_by_name(sheet.name())), &top_left);
  }
};

std::optional<double> as_bound(const Value& v) {
  if (v.is_number()) {
    return v.as_number();
  }
  if (v.is_blank()) {
    return 0.0;
  }
  return std::nullopt;
}

bool compare(std::uint8_t op, double v, double lo, double hi) {
  switch (op) {
    case kOpBetween:
      return v >= lo && v <= hi;
    case kOpNotBetween:
      return v < lo || v > hi;
    case kOpEqual:
      return v == lo;
    case kOpNotEqual:
      return v != lo;
    case kOpGreaterThan:
      return v > lo;
    case kOpLessThan:
      return v < lo;
    case kOpGreaterThanOrEqual:
      return v >= lo;
    case kOpLessThanOrEqual:
      return v <= lo;
    default:
      return false;
  }
}

/// Resolves formula1 (and formula2 for the between operators) and applies the operator.
bool check_operator(Evaluator& ev, const DataValidation& dv, double v) {
  const std::optional<double> lo = as_bound(ev.scalar(dv.formula1));
  if (!lo.has_value()) {
    return false;
  }
  double hi = 0.0;
  if (dv.op == kOpBetween || dv.op == kOpNotBetween) {
    const std::optional<double> h = as_bound(ev.scalar(dv.formula2));
    if (!h.has_value()) {
      return false;
    }
    hi = *h;
  }
  return compare(dv.op, v, *lo, hi);
}

bool check_numeric(Evaluator& ev, const DataValidation& dv, const Value& proposed) {
  double v = 0.0;
  if (proposed.is_number()) {
    v = proposed.as_number();
  } else if (!proposed.is_blank()) {
    return false;
  }
  if (!std::isfinite(v)) {
    return false;
  }
  if (dv.type == kTypeWhole && v != std::floor(v)) {
    return false;
  }
  return check_operator(ev, dv, v);
}

bool check_text_length(Evaluator& ev, const DataValidation& dv, const Value& proposed) {
  auto text = eval::coerce_to_text(proposed);
  if (!text) {
    return false;
  }
  return check_operator(ev, dv, static_cast<double>(utf16_units_in(text.value())));
}

/// Parses an inline list body (`"a,b,c"`, with `""` as an escaped quote) into its items.
std::vector<std::string> inline_items(const std::string& formula) {
  std::string body;
  for (std::size_t i = 1; i + 1 < formula.size(); ++i) {
    body.push_back(formula[i]);
    if (formula[i] == '"' && formula[i + 1] == '"') {
      ++i;
    }
  }
  std::vector<std::string> items;
  std::size_t start = 0;
  for (;;) {
    const std::size_t comma = body.find(',', start);
    items.push_back(body.substr(start, comma == std::string::npos ? std::string::npos : comma - start));
    if (comma == std::string::npos) {
      break;
    }
    start = comma + 1;
  }
  return items;
}

bool is_inline_list(const std::string& f) {
  return f.size() >= 2U && f.front() == '"' && f.back() == '"';
}

/// VALUE's numeric phase; the active eval profile selects separators and full-width folding.
std::optional<double> text_number(std::string_view text) {
  double n = 0.0;
  if (!eval::parse_excel_number(text, &n)) {
    return std::nullopt;
  }
  return n;
}

/// Text Excel shows for `proposed` under the target cell's effective number format.
std::string displayed_text(const Workbook& wb, const Sheet& sheet, std::uint32_t row, std::uint32_t col,
                           const Value& proposed) {
  const std::vector<CellXf>& xfs = wb.styles().cell_xfs;
  const CellXf* xf = nullptr;
  if (!xfs.empty()) {
    const std::uint32_t index = select_effective_xf(sheet, row, col).xf_index;
    xf = &xfs[index < xfs.size() ? index : 0U];
  }
  return text_format::format_value_for_display(
             proposed, text_format::number_format_code_for_xf(wb.styles(), xf, wb.excel_profile()), wb.date1904(),
             wb.excel_profile())
      .text;
}

/// An inline item matches the displayed text exactly (after the space trim) or numerically.
bool inline_list_matches(const std::vector<std::string>& items, const std::string& shown_raw) {
  const std::string_view shown = strings::trim_spaces(shown_raw);
  const std::optional<double> shown_number = text_number(shown);
  for (const std::string& raw : items) {
    const std::string_view item = strings::ltrim_spaces(raw);
    if (shown == item) {
      return true;
    }
    if (shown_number.has_value()) {
      const std::optional<double> n = text_number(item);
      if (n.has_value() && *n == *shown_number) {
        return true;
      }
    }
  }
  return false;
}

/// The MATCH lookup value for `proposed`, or nullopt for kinds a list cannot contain. Text gets
/// `*`, `?` and `~` escaped, since MATCH reads them as wildcards and a list entry is literal;
/// `storage` holds the escaped bytes.
std::optional<Value> match_operand_of(const Value& proposed, std::string* storage) {
  if (proposed.is_number() || proposed.is_boolean()) {
    return proposed;
  }
  if (!proposed.is_text()) {
    return std::nullopt;
  }
  for (const char c : proposed.as_text()) {
    if (c == '*' || c == '?' || c == '~') {
      storage->push_back('~');
    }
    storage->push_back(c);
  }
  return Value::text(*storage);
}

// Name the proposed list value is bound to while its MATCH runs.
constexpr char kProposedName[] = "_fm_proposed";

bool check_list(Evaluator& ev, const DataValidation& dv, const Value& proposed, std::uint32_t row, std::uint32_t col) {
  if (is_inline_list(dv.formula1)) {
    if (proposed.is_blank()) {
      return false;
    }
    eval::ScopedEvalProfile profile_scope(ev.wb.excel_profile(), ev.wb.text_index_unit());
    return inline_list_matches(inline_items(dv.formula1), displayed_text(ev.wb, ev.sheet, row, col, proposed));
  }
  // A range source is tested with an exact MATCH: a spilled range read at the target cell
  // would be blocked by the cells below it, and MATCH gives Excel's case-insensitive,
  // type-strict equality.
  std::string text_storage;
  const std::optional<Value> operand = match_operand_of(proposed, &text_storage);
  if (!operand.has_value()) {
    return false;
  }
  // The value is bound to a name rather than written as a literal, which would keep only 15
  // digits and Excel's typed exponent range.
  const eval::NameEnv scope = eval::NameEnv().extend(kProposedName, *operand, ev.arena);
  const eval::EvalContext scoped_ctx = ev.eval_ctx.with_name_env(&scope);
  const Value found = ev.run(std::string("ISNUMBER(MATCH(") + kProposedName + "," + dv.formula1 + ",0))", &scoped_ctx);
  return found.is_boolean() && found.as_boolean();
}

bool check_custom(Evaluator& ev, const DataValidation& dv) {
  const Value v = ev.scalar(dv.formula1);
  if (v.is_boolean()) {
    return v.as_boolean();
  }
  return v.is_number() && v.as_number() != 0.0;
}

}  // namespace

Expected<ValidationOutcome, Error> validate_value(const Workbook& wb, const Sheet& sheet, std::uint32_t row,
                                                  std::uint32_t col, const Value& proposed,
                                                  const ValidationEvalDeps& deps) {
  using Result = Expected<ValidationOutcome, Error>;
  if (!Sheet::rect_in_grid(row, col, row, col)) {
    return Result::Err(make_error(FormulonErrorCode::kInvalidArgument, "row and col must lie inside the grid"));
  }
  const eval::RecalcEngine::HostFailureLog::Scope host_failures(&wb);
  ValidationOutcome out;
  const std::vector<DataValidation>& rules = sheet.validations();
  for (std::size_t i = 0; i < rules.size(); ++i) {
    if (!contains(rules[i], row, col)) {
      continue;
    }
    const DataValidation& dv = rules[i];
    out.has_rule = true;
    out.rule_index = static_cast<std::uint32_t>(i);
    out.error_style = dv.error_style;
    if (dv.type == kTypeNone || (proposed.is_blank() && dv.allow_blank)) {
      out.valid = true;
      return Result::Ok(out);
    }
    const eval::FunctionRegistry* registry = deps.registry != nullptr ? deps.registry : &eval::default_registry();
    Evaluator ev(wb, sheet, anchor_of(dv), CellAddress{row, col}, registry);
    const eval::CellValueOverlay overlay(sheet, row, col, &proposed);
    ev.eval_ctx = ev.eval_ctx.with_cell_value_overlay(&overlay);
    switch (dv.type) {
      case kTypeWhole:
      case kTypeDecimal:
      case kTypeDate:
      case kTypeTime:
        out.valid = check_numeric(ev, dv, proposed);
        break;
      case kTypeTextLength:
        out.valid = check_text_length(ev, dv, proposed);
        break;
      case kTypeList:
        out.valid = check_list(ev, dv, proposed, row, col);
        break;
      case kTypeCustom:
        out.valid = check_custom(ev, dv);
        break;
      default:
        out.valid = false;
        break;
    }
    return Result::Ok(out);
  }
  return Result::Ok(out);
}

}  // namespace formulon
