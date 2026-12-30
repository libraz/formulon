#include "cf/auto_filter_eval.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_evaluator.h"
#include "cf/cf_helpers.h"
#include "cf/cf_match.h"
#include "color_resolve.h"
#include "eval/collation.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/text_format/display_text.h"
#include "eval/wildcard.h"
#include "sheet.h"
#include "sheet_index_error.h"
#include "sheet_layout_edit.h"
#include "style_resolve.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "utils/double_parse.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

/// Shared state of one evaluation: the sheet, evaluator collaborators, and a
/// reusable conditional-format plan for colour/icon columns.
struct Run {
  const Workbook& wb;
  const Sheet& sheet;
  double today;
  std::uint32_t first_body_row;
  std::uint32_t body_rows;
  cf::PreparedCfEvaluator* cf_evaluator;
};

// --- Text helpers -----------------------------------------------------------

bool is_blank_value(const Value& v) {
  return v.is_blank() || (v.is_text() && v.as_text().empty());
}

/// Text comparison at the operator strength of the active profile (-1 / 0 / +1).
int collate(std::string_view a, std::string_view b) {
  return eval::collate(a, b, eval::current_eval_profile(), eval::CollationStrength::kCompare);
}

struct PreparedCustomCondition {
  const CustomFilter* source;
  std::optional<double> numeric;
  bool has_wildcard;
  /// Holds `*` or `?`, escaped or not: an ordering operator then tests the match.
  bool pattern;
};

std::vector<PreparedCustomCondition> prepare_custom_conditions(const CustomFilters& filters) {
  std::vector<PreparedCustomCondition> prepared;
  prepared.reserve(filters.filters.size());
  for (const CustomFilter& condition : filters.filters) {
    prepared.push_back({&condition, parse_full_double(condition.val), eval::scan_has_wildcard(condition.val),
                        condition.val.find_first_of("*?") != std::string::npos});
  }
  return prepared;
}

// --- Per-kind matchers ------------------------------------------------------

bool match_date_group(const DateGroupItem& g, double serial, bool date1904) {
  if (serial < 0.0) {
    return false;
  }
  const date_time::YMD ymd = date_time::ymd_from_serial(std::floor(serial), date1904);
  const date_time::HMS hms = date_time::hms_from_fraction(serial);
  if (ymd.y != static_cast<int>(g.year)) {
    return false;
  }
  if (g.grouping >= DateTimeGrouping::kMonth && ymd.m != g.month) {
    return false;
  }
  if (g.grouping >= DateTimeGrouping::kDay && ymd.d != g.day) {
    return false;
  }
  if (g.grouping >= DateTimeGrouping::kHour && hms.h != g.hour) {
    return false;
  }
  if (g.grouping >= DateTimeGrouping::kMinute && hms.m != g.minute) {
    return false;
  }
  return g.grouping < DateTimeGrouping::kSecond || hms.s == g.second;
}

/// `wanted` holds the space-trimmed `f.values`, prepared once per column.
bool match_values(const ValueFilters& f, const std::vector<std::string_view>& wanted, const Run& run, std::uint32_t row,
                  std::uint32_t col, const Value& v) {
  const text_format::DisplayText shown = text_format::format_cell_for_display(run.wb, run.sheet, row, col);
  if (shown.status == text_format::DisplayStatus::kOverflow) {
    return false;
  }
  if (shown.text.empty()) {
    return f.blank;
  }
  const std::string_view shown_text = strings::trim_spaces(shown.text);
  for (const std::string_view want : wanted) {
    if (collate(want, shown_text) == 0) {
      return true;
    }
  }
  if (v.is_number()) {
    for (const DateGroupItem& g : f.date_groups) {
      if (match_date_group(g, v.as_number(), run.wb.date1904())) {
        return true;
      }
    }
  }
  return false;
}

/// A literal criterion collates verbatim, `~` included; otherwise wildcard
/// patterns match and a wildcard-free criterion collates without its escapes.
bool text_equals(const CustomFilter& criterion, std::string_view text, bool has_wildcard) {
  if (criterion.literal) {
    return collate(criterion.val, text) == 0;
  }
  if (has_wildcard) {
    return eval::wildcard_match(criterion.val, text);
  }
  return collate(eval::unescape_wildcard_literal(criterion.val), text) == 0;
}

/// Equality of one custom condition: a single space (or nothing) names the
/// blank cell, wildcards apply to text only, and a numeric literal compares
/// numerically against numbers.
bool custom_equals(const PreparedCustomCondition& prepared, const Value& v, const Run& run, std::uint32_t row,
                   std::uint32_t col) {
  const CustomFilter& c = *prepared.source;
  if (c.val.empty() || c.val == " ") {
    return is_blank_value(v);
  }
  if (is_blank_value(v)) {
    return false;
  }
  if (v.is_number()) {
    return prepared.numeric.has_value() && !prepared.has_wildcard && *prepared.numeric == v.as_number();
  }
  if (v.is_text()) {
    return text_equals(c, v.as_text(), prepared.has_wildcard);
  }
  const text_format::DisplayText shown = text_format::format_cell_for_display(run.wb, run.sheet, row, col);
  return text_equals(c, shown.text, prepared.has_wildcard);
}

bool match_custom_one(const PreparedCustomCondition& prepared, const Value& v, const Run& run, std::uint32_t row,
                      std::uint32_t col) {
  const CustomFilter& c = *prepared.source;
  if (c.op == FilterOperator::kEqual) {
    return custom_equals(prepared, v, run, row, col);
  }
  if (c.op == FilterOperator::kNotEqual) {
    return !custom_equals(prepared, v, run, row, col);
  }
  if (prepared.pattern) {
    // Excel orders a text against a pattern by the match alone: a match ranks
    // equal, anything else above, so `<=` keeps matches, `>` the rest, `>=` all
    // text (empty text included) and `<` nothing. Only text passes.
    if (!v.is_text()) {
      return false;
    }
    return filter_operator_holds(c.op, eval::wildcard_match(c.val, v.as_text()) ? 0 : 1);
  }
  if (const std::optional<double>& n = prepared.numeric) {
    if (!v.is_number()) {
      return false;
    }
    const double x = v.as_number();
    return filter_operator_holds(c.op, x < *n ? -1 : (x > *n ? 1 : 0));
  }
  // Empty text collates below every criterion; blanks, booleans and errors never pass.
  if (!v.is_text()) {
    return false;
  }
  return filter_operator_holds(c.op, collate(v.as_text(), c.val));
}

bool match_custom(const CustomFilters& f, const std::vector<PreparedCustomCondition>& prepared, const Value& v,
                  const Run& run, std::uint32_t row, std::uint32_t col) {
  return join_filter_criteria(f.and_join, f.filters.size(),
                              [&](std::size_t i) { return match_custom_one(prepared[i], v, run, row, col); });
}

/// The value a cell must reach to be in the top / bottom set: the k-th
/// number in rank order, so every tie with it is kept. Percent counts round
/// down and keep at least one item.
std::optional<double> top10_threshold(const Top10Filter& f, std::vector<double>& numbers) {
  if (numbers.empty() || !(f.val > 0.0)) {
    return std::nullopt;
  }
  const double n = static_cast<double>(numbers.size());
  double count = f.percent ? std::floor(n * f.val / cf::helpers::kPercentDivisor) : std::floor(f.val);
  count = std::max(1.0, std::min(count, n));
  const auto k = static_cast<std::size_t>(count);
  const std::size_t index = f.top ? numbers.size() - k : k - 1U;
  std::nth_element(numbers.begin(), numbers.begin() + static_cast<std::vector<double>::difference_type>(index),
                   numbers.end());
  return numbers[index];
}

/// Half-open serial interval `[lo, hi)` of a calendar-relative filter.
struct Period {
  double lo;
  double hi;
};

double month_start(int y, int m, bool date1904) {
  // Normalises month offsets outside 1..12 into the neighbouring years.
  int ny = y;
  unsigned nm = 1U;
  date_time::shift_year_month(ny, nm, m - 1);
  return date_time::serial_from_ymd(ny, nm, 1U, date1904);
}

std::optional<Period> relative_period(DynamicFilterType type, double today, bool date1904) {
  const date_time::YMD t = date_time::ymd_from_serial(today, date1904);
  const int y = t.y;
  const int m = static_cast<int>(t.m);
  const double week = date_time::sunday_of_week(today, date1904);
  const int quarter_month = (((m - 1) / 3) * 3) + 1;
  switch (type) {
    case DynamicFilterType::kYesterday:
      return Period{today - 1.0, today};
    case DynamicFilterType::kToday:
      return Period{today, today + 1.0};
    case DynamicFilterType::kTomorrow:
      return Period{today + 1.0, today + 2.0};
    case DynamicFilterType::kLastWeek:
      return Period{week - 7.0, week};
    case DynamicFilterType::kThisWeek:
      return Period{week, week + 7.0};
    case DynamicFilterType::kNextWeek:
      return Period{week + 7.0, week + 14.0};
    case DynamicFilterType::kLastMonth:
      return Period{month_start(y, m - 1, date1904), month_start(y, m, date1904)};
    case DynamicFilterType::kThisMonth:
      return Period{month_start(y, m, date1904), month_start(y, m + 1, date1904)};
    case DynamicFilterType::kNextMonth:
      return Period{month_start(y, m + 1, date1904), month_start(y, m + 2, date1904)};
    case DynamicFilterType::kLastQuarter:
      return Period{month_start(y, quarter_month - 3, date1904), month_start(y, quarter_month, date1904)};
    case DynamicFilterType::kThisQuarter:
      return Period{month_start(y, quarter_month, date1904), month_start(y, quarter_month + 3, date1904)};
    case DynamicFilterType::kNextQuarter:
      return Period{month_start(y, quarter_month + 3, date1904), month_start(y, quarter_month + 6, date1904)};
    case DynamicFilterType::kLastYear:
      return Period{month_start(y - 1, 1, date1904), month_start(y, 1, date1904)};
    case DynamicFilterType::kThisYear:
      return Period{month_start(y, 1, date1904), month_start(y + 1, 1, date1904)};
    case DynamicFilterType::kNextYear:
      return Period{month_start(y + 1, 1, date1904), month_start(y + 2, 1, date1904)};
    case DynamicFilterType::kYearToDate:
      return Period{month_start(y, 1, date1904), today + 1.0};
    default:
      return std::nullopt;
  }
}

/// `period` is the filter's relative period for `run.today`, prepared once per column.
bool match_dynamic(const DynamicFilter& f, const Value& v, const Run& run, std::optional<double> average,
                   const std::optional<Period>& period) {
  if (f.type == DynamicFilterType::kNull) {
    return true;
  }
  if (!v.is_number()) {
    return false;
  }
  const double x = v.as_number();
  const bool date1904 = run.wb.date1904();
  switch (f.type) {
    case DynamicFilterType::kAboveAverage:
      return average.has_value() && x > *average;
    case DynamicFilterType::kBelowAverage:
      return average.has_value() && x < *average;
    default:
      break;
  }
  if (f.type >= DynamicFilterType::kQ1 && f.type <= DynamicFilterType::kQ4) {
    if (x < 0.0) {
      return false;
    }
    const unsigned q = static_cast<unsigned>(f.type) - static_cast<unsigned>(DynamicFilterType::kQ1);
    const unsigned month = date_time::ymd_from_serial(std::floor(x), date1904).m;
    return (month - 1U) / 3U == q;
  }
  if (f.type >= DynamicFilterType::kM1 && f.type <= DynamicFilterType::kM12) {
    if (x < 0.0) {
      return false;
    }
    const unsigned want = static_cast<unsigned>(f.type) - static_cast<unsigned>(DynamicFilterType::kM1) + 1U;
    return date_time::ymd_from_serial(std::floor(x), date1904).m == want;
  }
  return period.has_value() && x >= period->lo && x < period->hi;
}

// --- Colour and icon filters ------------------------------------------------

/// The OOXML `solid` pattern index.
constexpr std::uint8_t kSolidPattern = 1U;

std::uint32_t rgb_of(const Workbook& wb, const ColorSpec& spec, std::uint32_t argb, ColorContext context) {
  return resolve_color(wb, with_literal_fallback(spec, argb, 0U), context).argb & 0x00FFFFFFU;
}

/// Solid colour of a dxf fill: its foreground, else its background.
std::uint32_t dxf_fill_rgb(const Workbook& wb, const FillRecord& fill) {
  if (has_color(fill.fg, fill.fg_argb)) {
    return rgb_of(wb, fill.fg, fill.fg_argb, ColorContext::kFillForeground);
  }
  return rgb_of(wb, fill.bg, fill.bg_argb, ColorContext::kFillBackground);
}

/// The colours a cell shows: its effective style with the first matching
/// conditional format's fill and font colour laid over it.
struct CellColors {
  bool has_fill = false;
  /// False for a pattern other than solid; a rule's fill draws solid.
  bool solid_fill = false;
  std::uint32_t fill_rgb = 0;
  std::uint32_t font_rgb = 0;
  std::optional<cf::IconRender> icon;
};

Expected<CellColors, Error> cell_colors(const Run& run, std::uint32_t row, std::uint32_t col) {
  CellColors out;
  const EffectiveStyle style = effective_style(run.wb, run.sheet, row, col);
  out.has_fill = style.fill_pattern != 0U;
  out.solid_fill = style.fill_pattern == kSolidPattern;
  out.fill_rgb = style.fill_foreground.argb & 0x00FFFFFFU;
  out.font_rgb = style.font_color.argb & 0x00FFFFFFU;
  if (run.sheet.conditional_formats().empty() || run.cf_evaluator == nullptr) {
    return out;
  }
  bool fill_set = false;
  bool font_set = false;
  const auto& dxfs = run.wb.styles().dxfs;
  ASSIGN_OR_RETURN(auto evaluated, run.cf_evaluator->evaluate_checked(CellAddress{row, col}));
  for (const cf::CFMatch& m : evaluated) {
    if (m.icon_render.has_value() && !out.icon.has_value()) {
      out.icon = m.icon_render;
    }
    if (m.resolved_fill_color.has_value() && !fill_set) {
      const cf::Color& c = *m.resolved_fill_color;
      out.fill_rgb = c.is_symbolic()
                         ? rgb_of(run.wb, c.spec, 0U, ColorContext::kFillForeground)
                         : (static_cast<std::uint32_t>(c.r) << 16U) | (static_cast<std::uint32_t>(c.g) << 8U) | c.b;
      out.has_fill = true;
      out.solid_fill = true;
      fill_set = true;
    }
    if (!m.dxf_id.has_value() || *m.dxf_id >= dxfs.size()) {
      continue;
    }
    const DifferentialFormat& dxf = dxfs[*m.dxf_id];
    if (!fill_set && dxf.has_fill &&
        (has_color(dxf.fill.fg, dxf.fill.fg_argb) || has_color(dxf.fill.bg, dxf.fill.bg_argb))) {
      out.fill_rgb = dxf_fill_rgb(run.wb, dxf.fill);
      out.has_fill = true;
      out.solid_fill = true;
      fill_set = true;
    }
    if (!font_set && dxf.has_font && has_color(dxf.font.color, dxf.font.color_argb)) {
      out.font_rgb = rgb_of(run.wb, dxf.font.color, dxf.font.color_argb, ColorContext::kFont);
      font_set = true;
    }
  }
  return out;
}

/// Colour filters name a dxf. A fill filter whose dxf has no solid fill
/// selects unfilled cells, and one whose dxf is solid selects only solid cells
/// of its colour, not a patterned cell of that foreground. Excel stores a
/// font-colour filter's colour as the dxf's fill foreground, so a dxf font
/// colour is used only when present.
Expected<bool, Error> match_color(const ColorFilter& f, const Run& run, std::uint32_t row, std::uint32_t col) {
  ASSIGN_OR_RETURN(auto evaluated_colors, cell_colors(run, row, col));
  const CellColors& colors = evaluated_colors;
  const auto& dxfs = run.wb.styles().dxfs;
  const DifferentialFormat* dxf = (f.dxf_id.has_value() && *f.dxf_id < dxfs.size()) ? &dxfs[*f.dxf_id] : nullptr;
  if (f.cell_color) {
    if (dxf == nullptr || !dxf->has_fill || dxf->fill.pattern == 0U) {
      return !colors.has_fill;
    }
    if (dxf->fill.pattern == kSolidPattern && !colors.solid_fill) {
      return false;
    }
    return colors.has_fill && colors.fill_rgb == dxf_fill_rgb(run.wb, dxf->fill);
  }
  std::uint32_t want = rgb_of(run.wb, ColorSpec{}, 0U, ColorContext::kFont);
  if (dxf != nullptr && dxf->has_font && has_color(dxf->font.color, dxf->font.color_argb)) {
    want = rgb_of(run.wb, dxf->font.color, dxf->font.color_argb, ColorContext::kFont);
  } else if (dxf != nullptr && dxf->has_fill) {
    want = dxf_fill_rgb(run.wb, dxf->fill);
  }
  return colors.font_rgb == want;
}

Expected<bool, Error> match_icon(const IconFilter& f, const Run& run, std::uint32_t row, std::uint32_t col) {
  ASSIGN_OR_RETURN(auto evaluated_colors, cell_colors(run, row, col));
  const CellColors& colors = evaluated_colors;
  if (!f.icon_id.has_value()) {
    return !colors.icon.has_value();
  }
  return colors.icon.has_value() && colors.icon->set_name == f.icon_set && colors.icon->icon_index == *f.icon_id;
}

// --- Column driver ----------------------------------------------------------

/// ANDs one filter column's matches into `visible`; a top 10 column leaves its threshold in `top10_value`.
Expected<void, Error> apply_column(const FilterColumn& column, const Run& run, std::uint32_t col,
                                   std::vector<bool>& visible, std::optional<double>& top10_value) {
  if (column.kind == FilterKind::kNone) {
    return {};
  }
  const std::vector<PreparedCustomCondition> custom_conditions = column.kind == FilterKind::kCustom
                                                                     ? prepare_custom_conditions(column.custom)
                                                                     : std::vector<PreparedCustomCondition>{};
  const bool needs_values = column.kind == FilterKind::kValues || column.kind == FilterKind::kCustom ||
                            column.kind == FilterKind::kTop10 || column.kind == FilterKind::kDynamic;
  const bool needs_numbers = column.kind == FilterKind::kTop10 || column.kind == FilterKind::kDynamic;
  std::vector<Value> values;
  if (needs_values) {
    values.reserve(run.body_rows);
  }
  std::vector<double> numbers;
  if (needs_values) {
    for (std::uint32_t i = 0; i < run.body_rows; ++i) {
      values.push_back(run.sheet.resolve_cell_value(run.first_body_row + i, col));
      if (needs_numbers && values.back().is_number()) {
        numbers.push_back(values.back().as_number());
      }
    }
  }
  std::optional<double> threshold;
  if (column.kind == FilterKind::kTop10) {
    threshold = top10_threshold(column.top10, numbers);
    top10_value = threshold;
  }
  std::optional<double> average;
  if (column.kind == FilterKind::kDynamic && !numbers.empty()) {
    average = cf::helpers::mean_of(numbers);
  }
  std::optional<Period> period;
  if (column.kind == FilterKind::kDynamic) {
    period = relative_period(column.dynamic.type, run.today, run.wb.date1904());
  }
  std::vector<std::string_view> wanted;
  if (column.kind == FilterKind::kValues) {
    wanted.reserve(column.values.values.size());
    for (const std::string& want : column.values.values) {
      wanted.push_back(strings::trim_spaces(want));
    }
  }
  for (std::uint32_t i = 0; i < run.body_rows; ++i) {
    if (!visible[i]) {
      continue;
    }
    const std::uint32_t row = run.first_body_row + i;
    const Value* value = needs_values ? &values[i] : nullptr;
    bool match = true;
    switch (column.kind) {
      case FilterKind::kValues:
        match = match_values(column.values, wanted, run, row, col, *value);
        break;
      case FilterKind::kCustom:
        match = match_custom(column.custom, custom_conditions, *value, run, row, col);
        break;
      case FilterKind::kTop10:
        match = threshold.has_value() && value->is_number() &&
                (column.top10.top ? value->as_number() >= *threshold : value->as_number() <= *threshold);
        break;
      case FilterKind::kDynamic:
        match = match_dynamic(column.dynamic, *value, run, average, period);
        break;
      case FilterKind::kColor:
        if (auto color_match = match_color(column.color, run, row, col); !color_match) {
          return std::move(color_match.error());
        } else {
          match = color_match.value();
        }
        break;
      case FilterKind::kIcon:
        if (auto icon_match = match_icon(column.icon, run, row, col); !icon_match) {
          return std::move(icon_match.error());
        } else {
          match = icon_match.value();
        }
        break;
      case FilterKind::kNone:
        break;
    }
    visible[i] = match;
  }
  return {};
}

double today_serial(const eval::EvalContext& ctx, bool date1904) {
  const date_time::CivilTime now = ctx.wall_clock();
  return date_time::serial_from_ymd(now.date.y, now.date.m, now.date.d, date1904);
}

}  // namespace

Expected<std::vector<bool>, Error> evaluate_auto_filter(const Workbook& wb, const Sheet& sheet,
                                                        const AutoFilter& filter, const AutoFilterEvalDeps& deps,
                                                        std::vector<std::optional<double>>* top10_values) {
  if (filter.is_opaque()) {
    return make_error(FormulonErrorCode::kAutoFilterInvalid, "AutoFilter is opaque");
  }
  RETURN_IF_ERROR(validate_auto_filter(filter));
  // One filter pass is one host-function failure report.
  const eval::RecalcEngine::HostFailureLog::Scope host_failures(&wb);

  // Collaborators the caller did not supply are built here and live for the call.
  std::optional<Arena> own_arena;
  eval::EvalState own_state;
  own_state.hold_cycle_members();
  std::optional<eval::EvalContext> own_ctx;
  Arena* arena = deps.arena;
  if (arena == nullptr) {
    own_arena.emplace(kDefaultArenaChunkBytes, kMaxEvalArenaBytes);
    arena = &*own_arena;
  }
  const eval::EvalContext* ctx = deps.eval_ctx;
  if (ctx == nullptr) {
    own_ctx.emplace(eval::EvalContext(wb, sheet, own_state)
                        .with_pinned_now(wb.pinned_now())
                        .with_excel_profile(wb.excel_profile()));
    ctx = &*own_ctx;
  }
  const eval::ScopedEvalProfile profile_scope(ctx->excel_profile(), ctx->text_index_unit());

  const MergeRange& range = filter.range;
  const std::uint32_t body_rows = range.last_row - range.first_row;
  const eval::FunctionRegistry* registry = deps.registry != nullptr ? deps.registry : &eval::default_registry();
  const double today = today_serial(*ctx, wb.date1904());
  std::optional<cf::PreparedCfEvaluator> cf_evaluator;
  for (const FilterColumn& column : filter.columns) {
    if (column.kind != FilterKind::kColor && column.kind != FilterKind::kIcon) {
      continue;
    }
    cf::CFHost cf_host;
    cf_host.arena = arena;
    cf_host.registry = registry;
    cf_host.eval_ctx = ctx;
    cf_host.today_serial = today;
    cf_evaluator.emplace(sheet, cf_host);
    break;
  }
  Run run{wb, sheet, today, range.first_row + 1U, body_rows, cf_evaluator.has_value() ? &*cf_evaluator : nullptr};
  std::vector<bool> visible(body_rows, true);
  std::vector<std::optional<double>> thresholds(filter.columns.size());
  for (std::size_t i = 0; i < filter.columns.size(); ++i) {
    const FilterColumn& column = filter.columns[i];
    if (auto applied = apply_column(column, run, range.first_col + column.col_id, visible, thresholds[i]); !applied) {
      return std::move(applied.error());
    }
  }
  if (top10_values != nullptr) {
    *top10_values = std::move(thresholds);
  }
  return visible;
}

Expected<void, Error> apply_auto_filter(Workbook& wb, std::size_t sheet_index, const AutoFilter& filter,
                                        const AutoFilterEvalDeps& deps,
                                        std::vector<std::optional<double>>* top10_values) {
  if (sheet_index >= wb.sheet_count()) {
    return sheet_index_out_of_range(sheet_index, wb.sheet_count());
  }
  Sheet& sheet = wb.sheet(sheet_index);
  ASSIGN_OR_RETURN(auto visible, evaluate_auto_filter(wb, sheet, filter, deps, top10_values));
  sheet.keep_used_rows();
  const std::uint32_t first = filter.range.first_row + 1U;
  SheetLayout& layout = sheet.mutable_layout();
  const bool default_hidden = sheet.format_defaults().zero_height;
  const std::vector<bool>& matches = visible;
  std::vector<RowLayout> merged;
  merged.reserve(layout.row_overrides.size() + matches.size());

  // Body rows and overrides are both ordered, so one linear merge rebuilds the overrides.
  std::size_t existing = 0;
  while (existing < layout.row_overrides.size() && layout.row_overrides[existing].row < first) {
    merged.push_back(layout.row_overrides[existing++]);
  }

  bool changed = false;
  for (std::size_t i = 0; i < matches.size(); ++i) {
    const std::uint32_t row = first + static_cast<std::uint32_t>(i);
    const bool hide = !matches[i];
    if (existing < layout.row_overrides.size() && layout.row_overrides[existing].row == row) {
      RowLayout entry = layout.row_overrides[existing++];
      if (entry.hidden != hide) {
        entry.hidden = hide;
        changed = true;
      }
      merged.push_back(std::move(entry));
    } else if (hide || default_hidden) {
      RowLayout entry;
      entry.row = row;
      entry.hidden = hide;
      merged.push_back(entry);
      // A hidden row under a hidden default keeps the filter state without changing visibility.
      changed = changed || hide != default_hidden;
    }
  }

  while (existing < layout.row_overrides.size()) {
    merged.push_back(layout.row_overrides[existing++]);
  }
  layout.row_overrides = std::move(merged);
  if (changed) {
    wb.mark_row_visibility_dependents_dirty();
  }
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
