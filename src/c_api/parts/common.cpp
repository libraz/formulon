
#include "c_api/parts/common.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <initializer_list>
#include <limits>
#include <new>
#include <optional>
#include <string>
#include <string_view>
#include <type_traits>
#include <utility>

#include "c_api/binding_status.h"
#include "c_api/formulon_c.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "cf/cf_types.h"
#include "drawing/drawing_xml.h"
#include "eval/coerce.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry.h"
#include "eval/formula_localize.h"
#include "eval/function_registry.h"
#include "eval/recalc_reentry.h"
#include "eval/text_format/number_format.h"
#include "io/num_fmt_narrow.h"
#include "io/num_fmt_save_plan.h"
#include "num_fmt_locale.h"
#include "parser/formula_prefix.h"
#include "parser/parse_status.h"
#include "parser/reference.h"
#include "parser/structured_ref_spelling.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_name.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/number_text.h"
#include "utils/resource_budget.h"
#include "utils/strings.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "value.h"
#include "workbook.h"

// The binding layers mirror these codes without including utils/error.h.
static_assert(formulon::c_api::kBindingInvalidHandle ==
              static_cast<std::int32_t>(formulon::FormulonErrorCode::kBindingInvalidHandle));
static_assert(formulon::c_api::kBindingCallbackException ==
              static_cast<std::int32_t>(formulon::FormulonErrorCode::kBindingCallbackException));
static_assert(formulon::c_api::kInvalidArgument ==
              static_cast<std::int32_t>(formulon::FormulonErrorCode::kInvalidArgument));

namespace formulon {
namespace c_api {
namespace parts {

// ABI identity: the `FM_VAL_*` discriminators are numerically equal to the
// `formulon::ValueKind` ordinals. `value_to_fm` below maps each ValueKind
// to its `FM_VAL_*` by name; these static_asserts pin the parity so a
// reorder of either enum is a build break rather than a silent wire-format
// drift across the C ABI.
static_assert(FM_VALUE_KIND_BLANK == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Blank),
              "FM_VALUE_KIND_BLANK must match ValueKind::Blank");
static_assert(FM_VALUE_KIND_NUMBER == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Number),
              "FM_VALUE_KIND_NUMBER must match ValueKind::Number");
static_assert(FM_VALUE_KIND_BOOL == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Bool),
              "FM_VALUE_KIND_BOOL must match ValueKind::Bool");
static_assert(FM_VALUE_KIND_TEXT == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Text),
              "FM_VALUE_KIND_TEXT must match ValueKind::Text");
static_assert(FM_VALUE_KIND_ERROR == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Error),
              "FM_VALUE_KIND_ERROR must match ValueKind::Error");
static_assert(FM_VALUE_KIND_ARRAY == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Array),
              "FM_VALUE_KIND_ARRAY must match ValueKind::Array");
static_assert(FM_VALUE_KIND_REF == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Ref),
              "FM_VALUE_KIND_REF must match ValueKind::Ref");
static_assert(FM_VALUE_KIND_LAMBDA == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Lambda),
              "FM_VALUE_KIND_LAMBDA must match ValueKind::Lambda");
static_assert(FM_VALUE_KIND_PICTURE == static_cast<std::underlying_type_t<ValueKind>>(ValueKind::Picture),
              "FM_VALUE_KIND_PICTURE must match ValueKind::Picture");

namespace {

// Thread-local diagnostics for the most recent C API call on this thread.
//
// Both buffers are always non-empty in the sense that they own valid string
// storage, but their `c_str()` may point to an empty string. Returning
// `c_str()` therefore satisfies the public "never NULL" contract.
thread_local std::string g_last_error_message;
thread_local std::string g_last_error_context;

// Position of the current call's formula syntax failure, if it had one.
thread_local ParseErrorRecord g_last_parse_error;
thread_local bool g_has_last_parse_error = false;

// `is out of range (<count> <noun>)`, the noun plural unless `count` is 1: the wording every binding uses.
std::string past_count(std::size_t count, const char* noun) {
  return "is out of range (" + std::to_string(count) + " " + noun + (count == 1U ? ")" : "s)");
}

}  // namespace

const char* store_cstr(TextStore& store, std::string_view text) {
  store.emplace_back(text.data(), text.size());
  return store.back().c_str();
}

const char* store_cstr_or_null(TextStore& store, std::string_view text) {
  return text.empty() ? nullptr : store_cstr(store, text);
}

void copy_owned_bytes(const std::vector<std::uint8_t>& bytes, std::uint8_t** out_bytes, std::size_t* out_len) {
  auto* buffer = new std::uint8_t[bytes.size()];
  if (!bytes.empty()) {
    std::memcpy(buffer, bytes.data(), bytes.size());
  }
  *out_bytes = buffer;
  *out_len = bytes.size();
}

void clear_last_error() {
  g_last_error_message.clear();
  g_last_error_context.clear();
  g_has_last_parse_error = false;
}

ScopedLastErrorState::ScopedLastErrorState() noexcept
    : parse_error_(g_last_parse_error), has_parse_error_(g_has_last_parse_error) {
  message_.swap(g_last_error_message);
  context_.swap(g_last_error_context);
  g_has_last_parse_error = false;
}

ScopedLastErrorState::~ScopedLastErrorState() {
  message_.swap(g_last_error_message);
  context_.swap(g_last_error_context);
  g_last_parse_error = parse_error_;
  g_has_last_parse_error = has_parse_error_;
}

fm_status_t set_last_error(const formulon::Error& err) {
  g_last_error_message = err.message;
  g_last_error_context = err.context;
  return static_cast<fm_status_t>(err.code);
}

fm_status_t finish_status(const formulon::Expected<void, formulon::Error>& r) {
  return r ? 0 : set_last_error(r.error());
}

fm_status_t set_binding_error(formulon::FormulonErrorCode code, const char* message, std::string context) {
  formulon::Error err;
  err.code = code;
  err.message = message != nullptr ? message : "";
  err.context = std::move(context);
  return set_last_error(err);
}

fm_status_t set_binding_error(formulon::FormulonErrorCode code, const char* message) {
  return set_binding_error(code, message, std::string());
}

const char* last_error_message() {
  return g_last_error_message.c_str();
}

const char* last_error_context() {
  return g_last_error_context.c_str();
}

const ParseErrorRecord* last_parse_error() {
  return g_has_last_parse_error ? &g_last_parse_error : nullptr;
}

std::uint32_t utf16_units_to_code_points(std::string_view text, std::uint32_t units) {
  const std::uint32_t total_units = formulon::text_index_length(text, formulon::TextIndexUnit::kUtf16Units);
  const std::uint32_t total_points = formulon::text_index_length(text, formulon::TextIndexUnit::kCodePoints);
  if (units >= total_units) {
    return total_points + (units - total_units);
  }
  return formulon::text_index_length(text.substr(0, formulon::utf16_to_byte_offset(text, units)),
                                     formulon::TextIndexUnit::kCodePoints);
}

std::uint32_t code_points_to_utf16_units(std::string_view text, std::uint32_t code_points) {
  const std::uint32_t total_points = formulon::text_index_length(text, formulon::TextIndexUnit::kCodePoints);
  if (code_points >= total_points) {
    return formulon::text_index_length(text, formulon::TextIndexUnit::kUtf16Units) + (code_points - total_points);
  }
  return formulon::text_index_length(
      text.substr(0, formulon::text_index_to_byte_offset(text, code_points, formulon::TextIndexUnit::kCodePoints)),
      formulon::TextIndexUnit::kUtf16Units);
}

fm_status_t formula_parse_failed(std::string_view text, const formulon::parser::ParseFailure& failure,
                                 std::string context) {
  // Code points in the first `units` UTF-16 units of `span`.
  const auto code_points = [](std::string_view span, std::uint32_t units) {
    return formulon::text_index_length(span.substr(0, formulon::utf16_to_byte_offset(span, units)),
                                       formulon::TextIndexUnit::kCodePoints);
  };
  std::size_t line_begin = 0;
  for (std::uint32_t line = 1; line < failure.range.line; ++line) {
    const std::size_t newline = text.find('\n', line_begin);
    if (newline == std::string_view::npos) {
      break;
    }
    line_begin = newline + 1U;
  }
  g_last_parse_error.code = static_cast<std::int32_t>(failure.code);
  g_last_parse_error.start = failure.range.start;
  g_last_parse_error.end = failure.range.end;
  g_last_parse_error.line = failure.range.line;
  g_last_parse_error.column = failure.range.column;
  g_last_parse_error.start_cp = code_points(text, failure.range.start);
  g_last_parse_error.end_cp = code_points(text, failure.range.end);
  g_last_parse_error.column_cp = code_points(text.substr(line_begin), failure.range.column - 1U) + 1U;
  g_has_last_parse_error = true;
  formulon::Error err;
  err.code = formulon::parser::parse_error_status(failure.code);
  err.message = std::string(failure.message);
  err.context = std::move(context);
  return set_last_error(err);
}

fm_status_t check_struct_size(std::uint32_t got, std::size_t v1_size, const char* type_name) {
  if (got >= v1_size) {
    return 0;
  }
  return invalid_argument("struct_size is smaller than the record it describes",
                          "struct_size=" + std::to_string(got) + " type=" + std::string(type_name));
}

fm_status_t ensure_calculated(const fm_workbook_t* wb) {
  return finish_status(
      const_cast<fm_workbook_t*>(wb)->workbook().ensure_calculated(formulon::eval::default_registry()));
}

namespace {

// The status of an edit's opening step: refused inside an edit batch or inside a recalc or host function callback.
fm_status_t edit_gate_status(const formulon::Expected<void, formulon::Error>& result) {
  if (result) {
    return 0;
  }
  if (result.error().code == FormulonErrorCode::kPreconditionFailed) {
    return precondition_failed("the edit is not available inside an edit batch");
  }
  return set_binding_error(FormulonErrorCode::kGraphRecalcReentrant,
                           "the workbook cannot be edited inside a recalc or a host function callback");
}

}  // namespace

fm_status_t begin_counted_edit(fm_workbook_t* wb, formulon::EditSettle settle) {
  const auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().begin_counted_edit(formulon::eval::default_registry(), settle);
  }();
  return edit_gate_status(result);
}

fm_status_t begin_cell_edit(fm_workbook_t* wb, formulon::EditSettle settle) {
  const auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().begin_cell_edit(formulon::eval::default_registry(), settle);
  }();
  return edit_gate_status(result);
}

namespace {

// An edit failure wins; a calculation failure after an applied edit is reported as such.
fm_status_t applied_edit_status(fm_status_t applied, formulon::Expected<void, formulon::Error> result) {
  if (applied != 0 || result) {
    return applied;
  }
  formulon::Error& error = result.error();
  if (!error.context.empty()) {
    error.context += ' ';
  }
  error.context += "edit=applied";
  return set_last_error(error);
}

}  // namespace

fm_status_t finish_counted_edit(fm_workbook_t* wb, fm_status_t applied, formulon::EditPasses passes) {
  auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().finish_counted_edit(formulon::eval::default_registry(), passes,
                                                                     applied == 0);
  }();
  return applied_edit_status(applied, std::move(result));
}

fm_status_t finish_cell_edit(fm_workbook_t* wb, fm_status_t applied, formulon::EditPasses passes) {
  auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().finish_cell_edit(formulon::eval::default_registry(), passes,
                                                                  applied == 0);
  }();
  return applied_edit_status(applied, std::move(result));
}

fm_status_t end_edit_batch(fm_workbook_t* wb) {
  auto& book = wb->workbook_before_refresh_on_load();
  const bool was_open = book.in_edit_batch();
  auto result = [&] {
    const ScopedLastErrorState saved;
    return book.end_edit_batch(formulon::eval::default_registry());
  }();
  // A refusal leaves the batch as it was; a failure that closed it is the calculation of the batch's writes.
  if (!result && (!was_open || book.in_edit_batch())) {
    return set_last_error(result.error());
  }
  return applied_edit_status(0, std::move(result));
}

fm_status_t finish_formula_entry(fm_workbook_t* wb, fm_status_t applied, std::size_t sheet,
                                 const formulon::MergeRange& anchors) {
  auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().finish_formula_entry(formulon::eval::default_registry(), applied == 0,
                                                                      sheet, anchors);
  }();
  return applied_edit_status(applied, std::move(result));
}

bool formula_edit_probes_closure(fm_workbook_t* wb) {
  auto& book = wb->workbook_before_refresh_on_load();
  // Inside a recalc the edit is refused, and an edit batch settles nothing, so nothing may resolve closure state here.
  return !(formulon::eval::detail::in_engine_reentry_scope() || book.in_edit_batch() ||
           book.calc_mode() == formulon::CalcMode::kManual || !book.has_dirty_cells() || book.counts_edits());
}

namespace {

// `formula_edit_settle` with the formula left to `formula_write_closure`.
template <typename Formula>
formulon::EditSettle settle_formula_edit(fm_workbook_t* wb, std::size_t sheet, std::uint32_t first_row,
                                         std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                         const Formula& formula) {
  if (!formula_edit_probes_closure(wb)) {
    return formulon::EditSettle::kWhenCounting;
  }
  return wb->workbook_before_refresh_on_load().formula_write_closure(sheet, first_row, first_col, last_row, last_col,
                                                                     formula) == formulon::EditClosure::kMay
             ? formulon::EditSettle::kBeforeClosing
             : formulon::EditSettle::kWhenCounting;
}

}  // namespace

formulon::EditSettle formula_edit_settle(fm_workbook_t* wb, std::size_t sheet, std::uint32_t first_row,
                                         std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                         std::string_view formula) {
  return settle_formula_edit(wb, sheet, first_row, first_col, last_row, last_col, formula);
}

formulon::EditSettle formula_edit_settle(fm_workbook_t* wb, std::size_t sheet, std::uint32_t first_row,
                                         std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                         const formulon::PreparedFormula& formula) {
  return settle_formula_edit(wb, sheet, first_row, first_col, last_row, last_col, formula);
}

formulon::EditSettle formula_edit_settle(fm_workbook_t* wb, std::size_t sheet, std::uint32_t anchor_row,
                                         std::uint32_t anchor_col, std::uint32_t first_row, std::uint32_t first_col,
                                         std::uint32_t last_row, std::uint32_t last_col,
                                         const formulon::PreparedFormula& formula) {
  if (!formula_edit_probes_closure(wb)) {
    return formulon::EditSettle::kWhenCounting;
  }
  return wb->workbook_before_refresh_on_load().formula_write_closure(sheet, anchor_row, anchor_col, first_row,
                                                                     first_col, last_row, last_col,
                                                                     formula) == formulon::EditClosure::kMay
             ? formulon::EditSettle::kBeforeClosing
             : formulon::EditSettle::kWhenCounting;
}

void note_cell_in_error(std::uint32_t row, std::uint32_t col) {
  if (g_last_error_context.find("row=") != std::string::npos) {
    return;
  }
  if (!g_last_error_context.empty()) {
    g_last_error_context += ' ';
  }
  g_last_error_context += cell_context(row, col);
}

// These C enums carry the engine ordinals unchanged; pin the last member of each.
// The comparison operator and the date period cross through `enum_map.h`.
static_assert(FM_COLOR_KIND_AUTO == static_cast<int>(formulon::ColorSpec::Kind::kAuto), "fm_color_kind_t drift");
static_assert(FM_CF_RULE_TYPE_UNIQUE_VALUES == static_cast<int>(formulon::cf::RuleType::UniqueValues),
              "fm_cf_rule_type_t drift");
static_assert(FM_CF_VALUE_OBJECT_TYPE_AUTO_MAX == static_cast<int>(formulon::cf::CfvoType::AutoMax),
              "fm_cf_value_object_type_t drift");
static_assert(FM_ICON_SET_NAME_FIVE_BOXES == static_cast<int>(formulon::cf::IconSetName::Five_Boxes),
              "fm_icon_set_name_t drift");

fm_color_t color_spec_to_c(const formulon::ColorSpec& src, std::uint32_t fallback_argb) {
  fm_color_t out{};
  if (src.kind == formulon::ColorSpec::Kind::kNone) {
    if (fallback_argb != 0U) {
      out.kind = FM_COLOR_KIND_RGB;
      out.argb = fallback_argb;
    }
    return out;
  }
  out.tint = src.tint;
  out.argb = src.rgb;
  out.theme = src.theme;
  out.indexed = src.indexed;
  out.kind = static_cast<std::uint8_t>(src.kind);
  return out;
}

formulon::ColorSpec drawing_color_spec_from_c(const fm_color_t& src) {
  formulon::ColorSpec out;
  if (src.kind == FM_COLOR_KIND_NONE) {
    return out;
  }
  out.kind = static_cast<formulon::ColorSpec::Kind>(src.kind);
  out.rgb = src.argb;
  out.theme = src.theme;
  out.tint = src.tint;
  out.indexed = src.indexed;
  return out;
}

formulon::ColorSpec color_spec_from_c(const fm_color_t& src, std::uint32_t* out_argb) {
  if (out_argb != nullptr) {
    *out_argb = src.kind == FM_COLOR_KIND_RGB ? src.argb : 0U;
  }
  formulon::ColorSpec out = drawing_color_spec_from_c(src);
  out.tint = formulon::quantize_tint(out.tint);
  return out;
}

namespace {

fm_status_t check_range_count(std::size_t n) {
  if (n > kMaxRangesPerCApiCall) {
    return set_binding_error(formulon::FormulonErrorCode::kSecurityResourceLimit, "range_count is above the limit",
                             formulon::limit_context("ranges", n, kMaxRangesPerCApiCall));
  }
  return 0;
}

}  // namespace

fm_status_t check_profile_id(const char* profile_id, formulon::ExcelProfile* out) {
  // The id is echoed into the diagnostic context, which must stay UTF-8.
  if (auto rc = check_utf8(profile_id, "field=profile_id"); rc != 0) {
    return rc;
  }
  if (formulon::parse_excel_profile_id(profile_id, out)) {
    return 0;
  }
  return invalid_argument("profile_id is not a profile id", std::string("profile_id=") + profile_id);
}

fm_status_t check_sheet_rect(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                             std::uint32_t last_col) {
  if (formulon::Sheet::rect_in_grid(first_row, first_col, last_row, last_col)) {
    return 0;
  }
  return invalid_argument("range is outside the grid",
                          "first_row=" + std::to_string(first_row) + " first_col=" + std::to_string(first_col) +
                              " last_row=" + std::to_string(last_row) + " last_col=" + std::to_string(last_col));
}

fm_status_t check_sheet_rect(const fm_cell_rect_t& rect) {
  return check_sheet_rect(rect.first_row, rect.first_col, rect.last_row, rect.last_col);
}

fm_status_t check_rect_list(const fm_cell_rect_t* ranges, std::size_t range_count) {
  if (range_count == 0U) {
    return invalid_argument("range_count must be at least 1", "range_count=0");
  }
  if (ranges == nullptr) {
    return set_binding_error(formulon::FormulonErrorCode::kBindingNullPointer, "ranges must not be NULL");
  }
  if (auto rc = check_range_count(range_count); rc != 0) {
    return rc;
  }
  for (std::size_t i = 0; i < range_count; ++i) {
    if (auto rc = check_sheet_rect(ranges[i]); rc != 0) {
      return rc;
    }
  }
  return 0;
}

std::vector<formulon::MergeRange> merge_ranges_from_c(const fm_cell_rect_t* rects, std::size_t count) {
  std::vector<formulon::MergeRange> out;
  out.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    out.push_back(to_merge_range(rects[i]));
  }
  return out;
}

const fm_cell_rect_t* publish_rects(const fm_workbook_t* wb, const std::vector<formulon::MergeRange>& ranges) {
  auto& scratch = fresh_arena(wb, &fm_workbook_t::rect_scratch);
  std::vector<fm_cell_rect_t> block;
  block.reserve(ranges.size());
  for (const formulon::MergeRange& r : ranges) {
    block.push_back(to_cell_rect(r));
  }
  return scratch.adopt(std::move(block));
}

namespace {

// One endpoint of a whole-column / whole-row pair: the text before the `:`
// `format_a1` writes between the two copies of the axis.
std::string whole_axis_endpoint(const formulon::parser::Reference& ref) {
  std::string text = formulon::parser::format_a1(ref);
  text.resize(text.rfind(':'));
  return text;
}

}  // namespace

std::string format_rect_a1(std::string_view sheet_name, const fm_cell_rect_t& rect, bool absolute) {
  formulon::parser::Reference first;
  first.sheet = sheet_name;
  first.row = rect.first_row;
  first.col = rect.first_col;
  first.row_abs = absolute;
  first.col_abs = absolute;
  formulon::parser::Reference second = first;
  second.sheet = std::string_view();
  second.row = rect.last_row;
  second.col = rect.last_col;
  if (rect.first_row == 0U && rect.last_row == formulon::Sheet::kMaxRows - 1U) {
    first.is_full_col = true;
    second.is_full_col = true;
    return whole_axis_endpoint(first) + ":" + whole_axis_endpoint(second);
  }
  if (rect.first_col == 0U && rect.last_col == formulon::Sheet::kMaxCols - 1U) {
    first.is_full_row = true;
    second.is_full_row = true;
    return whole_axis_endpoint(first) + ":" + whole_axis_endpoint(second);
  }
  if (rect.first_row == rect.last_row && rect.first_col == rect.last_col) {
    return formulon::parser::format_a1(first);
  }
  return formulon::parser::format_a1(first) + ":" + formulon::parser::format_a1(second);
}

fm_status_t check_column_span(std::uint32_t first, std::uint32_t last) {
  if (first <= last && last < formulon::Sheet::kMaxCols) {
    return 0;
  }
  return invalid_argument("column span is outside the grid",
                          "first=" + std::to_string(first) + " last=" + std::to_string(last) +
                              " last_col=" + std::to_string(formulon::Sheet::kMaxCols - 1U));
}

fm_status_t check_row_span(std::uint32_t first, std::uint32_t last) {
  if (first <= last && last < formulon::Sheet::kMaxRows) {
    return 0;
  }
  return invalid_argument("row span is outside the grid",
                          "first=" + std::to_string(first) + " last=" + std::to_string(last) +
                              " last_row=" + std::to_string(formulon::Sheet::kMaxRows - 1U));
}

fm_status_t check_row_index(std::uint32_t row) {
  if (row < formulon::Sheet::kMaxRows) {
    return 0;
  }
  return invalid_argument(("row " + std::to_string(row) + " is outside the grid").c_str(),
                          "row=" + std::to_string(row) + " last_row=" + std::to_string(formulon::Sheet::kMaxRows - 1U));
}

fm_status_t check_column_index(std::uint32_t col) {
  if (col < formulon::Sheet::kMaxCols) {
    return 0;
  }
  return invalid_argument(("col " + std::to_string(col) + " is outside the grid").c_str(),
                          "col=" + std::to_string(col) + " last_col=" + std::to_string(formulon::Sheet::kMaxCols - 1U));
}

fm_status_t check_finite_non_negative(double value, const char* field) {
  if (std::isfinite(value) && value >= 0.0) {
    return 0;
  }
  return invalid_argument((std::string(field) + " must be finite and not negative").c_str(),
                          std::string(field) + "=" + formulon::fixed_string(value, 6));
}

fm_status_t check_finite(double value, const char* field) {
  if (std::isfinite(value)) {
    return 0;
  }
  return invalid_argument((std::string(field) + " must be finite").c_str(),
                          std::string(field) + "=" + formulon::fixed_string(value, 6));
}

fm_status_t value_from_fm(const fm_value_t& in, formulon::Value* out) {
  switch (in.kind) {
    case FM_VALUE_KIND_BLANK:
      *out = formulon::Value::blank();
      return 0;
    case FM_VALUE_KIND_NUMBER:
      if (auto rc = check_finite(in.u.number, "value"); rc != 0) {
        return rc;
      }
      *out = formulon::Value::number(in.u.number);
      return 0;
    case FM_VALUE_KIND_BOOL:
      *out = formulon::Value::boolean(in.u.boolean != 0);
      return 0;
    case FM_VALUE_KIND_TEXT:
      if (in.u.text == nullptr) {
        return null_field("text");
      }
      if (auto rc = check_utf8(in.u.text, "field=value"); rc != 0) {
        return rc;
      }
      *out = formulon::Value::text(in.u.text);
      return 0;
    case FM_VALUE_KIND_ERROR:
      if (!is_valid_error_code(in.u.error_code)) {
        return invalid_error_code(in.u.error_code);
      }
      *out = formulon::Value::error(static_cast<formulon::ErrorCode>(in.u.error_code));
      return 0;
    default:
      return invalid_argument("value kind is not accepted here", "kind=" + std::to_string(static_cast<int>(in.kind)));
  }
}

fm_status_t check_enum_domain(std::int64_t value, std::int64_t min, std::int64_t max, const char* field) {
  if (value >= min && value <= max) {
    return 0;
  }
  return invalid_argument(
      (std::string(field) + " " + std::to_string(value) + " is out of range").c_str(),
      std::string(field) + "=" + std::to_string(value) + " min=" + std::to_string(min) + " max=" + std::to_string(max));
}

fm_status_t check_color_kind(const fm_color_t& color, const char* field) {
  return check_enum_domain(color.kind, FM_COLOR_KIND_NONE, FM_COLOR_KIND_AUTO, field);
}

fm_status_t check_flag(std::int32_t value, const char* field) {
  return check_enum_domain(value, 0, 1, field);
}

fm_status_t check_tristate(std::int32_t value, const char* field) {
  return check_enum_domain(value, FM_TRISTATE_DEFAULT, FM_TRISTATE_TRUE, field);
}

bool is_held_setting(std::int32_t value, std::optional<std::uint32_t> held) {
  return held.has_value() && saturate_int32(*held) == value;
}

fm_status_t check_bounded_setting(std::int32_t value, std::int32_t min, std::int32_t max,
                                  std::optional<std::uint32_t> held, const char* field) {
  if ((value >= min && value <= max) || is_held_setting(value, held)) {
    return 0;
  }
  return invalid_argument(
      (std::string(field) + " must be in " + std::to_string(min) + ".." + std::to_string(max)).c_str(),
      std::string(field) + "=" + std::to_string(value));
}

bool num_fmt_id_known(const formulon::StylesTable& styles, std::uint32_t id) {
  if (id > std::numeric_limits<std::uint16_t>::max()) {
    return false;
  }
  if (formulon::is_builtin_num_fmt_id(static_cast<std::uint16_t>(id))) {
    return true;
  }
  for (const formulon::NumFmtRecord& record : styles.num_fmts) {
    if (record.id == id) {
      return true;
    }
  }
  return false;
}

std::optional<std::uint16_t> builtin_num_fmt_id_for_code(const formulon::StylesTable& styles,
                                                         formulon::ExcelProfile profile, std::string_view code) {
  const std::optional<std::uint16_t> id = formulon::builtin_num_fmt_id_for_entry(code, profile);
  if (!id.has_value()) {
    return std::nullopt;
  }
  // A record on the id replaces the code Excel reads for it, unless Excel reads that record as the id.
  const formulon::NumFmtRecord* record = formulon::custom_num_fmt_record(styles, *id);
  if (record != nullptr && !formulon::num_fmt_record_reads_as_builtin(styles, *record, profile)) {
    return std::nullopt;
  }
  return id;
}

std::uint32_t largest_num_fmt_id_in_use(const formulon::Workbook& wb, const formulon::StylesTable& styles) {
  std::uint32_t largest = kLastBuiltinNumFmtId;
  const auto note = [&largest](std::uint32_t id) { largest = std::max(largest, id); };
  const auto note_text = [&note](const std::string& text) {
    if (const std::optional<std::uint16_t> id = formulon::pivot::parse_num_fmt_id(text)) {
      note(*id);
    }
  };
  for (const formulon::NumFmtRecord& n : styles.num_fmts) {
    note(n.id);
  }
  for (const formulon::CellXf& xf : styles.cell_xfs) {
    note(xf.num_fmt_id);
  }
  for (const formulon::CellXf& xf : styles.cell_style_xfs) {
    note(xf.num_fmt_id);
  }
  for (const formulon::DifferentialFormat& dxf : styles.dxfs) {
    if (dxf.has_num_fmt) {
      note(dxf.num_fmt_id);
    }
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const auto& table : wb.sheet(i).pivot_tables()) {
      if (table == nullptr) {
        continue;
      }
      for (const formulon::pivot::PivotField& field : table->fields()) {
        note_text(field.number_format);
      }
      for (const formulon::pivot::PivotDataField& field : table->data_fields()) {
        note_text(field.number_format);
      }
    }
  }
  for (const auto& cache : wb.pivot_caches()) {
    if (cache == nullptr) {
      continue;
    }
    for (const formulon::pivot::PivotCacheField& field : cache->fields()) {
      if (field.num_fmt_id.has_value() && *field.num_fmt_id <= formulon::kMaxNumFmtId) {
        note(*field.num_fmt_id);
      }
    }
  }
  return largest;
}

namespace {

// kPreconditionFailed when `styles` has no room for a custom number format after `next_id`.
fm_status_t check_custom_num_fmt_room(const formulon::StylesTable& styles, std::uint32_t next_id) {
  const auto customs =
      std::count_if(styles.num_fmts.begin(), styles.num_fmts.end(),
                    [](const formulon::NumFmtRecord& r) { return r.id >= formulon::kFirstCustomNumFmtId; });
  if (static_cast<std::size_t>(customs) >= formulon::kMaxCustomNumFmts) {
    return precondition_failed("the workbook already holds 206 custom number formats");
  }
  if (next_id >= std::numeric_limits<std::uint16_t>::max()) {
    return precondition_failed("custom numFmtId space exhausted",
                               "max_num_fmt_id=" + std::to_string(std::numeric_limits<std::uint16_t>::max()));
  }
  return 0;
}

}  // namespace

fm_status_t append_custom_num_fmt(formulon::StylesTable& styles, const TypedNumFmtCode& code, std::uint32_t& next_id,
                                  std::uint16_t* out_id) {
  if (auto rc = check_custom_num_fmt_room(styles, next_id); rc != 0) {
    return rc;
  }
  ++next_id;
  formulon::NumFmtRecord rec;
  rec.id = static_cast<std::uint16_t>(next_id);
  rec.format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  styles.num_fmt_strings.push_back(code.effective);
  if (code.entered != code.effective) {
    rec.entered_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
    styles.num_fmt_strings.push_back(code.entered);
  }
  styles.num_fmts.push_back(rec);
  *out_id = rec.id;
  return 0;
}

bool entry_accepts_num_fmt(const formulon::Workbook& wb, const std::string& code) {
  const formulon::eval::ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  return formulon::text_format::entry_accepts_format(code);
}

TypedNumFmtCode typed_num_fmt_code(const formulon::Workbook& wb, std::string_view code) {
  const formulon::ExcelProfile profile = wb.excel_profile();
  const std::string narrowed =
      formulon::io::narrow_num_fmt_literals(formulon::text_format::entry_quote_reading(code, profile.locale),
                                            profile.locale, formulon::io::NumFmtReading::kEntry);
  formulon::text_format::EntryCurrencyReading reading =
      formulon::text_format::entry_currency_reading(narrowed, profile);
  return TypedNumFmtCode{std::move(reading.entered), std::move(reading.effective)};
}

namespace {

// Whether two codes may save alike: a save only inserts `\` and `"` and drops a trailing `;General`, so codes that
// differ once those are set aside never do. Rejects most records without escaping them.
bool MaySaveAlike(std::string_view a, std::string_view b) {
  constexpr std::string_view kGeneralSection = ";General";
  for (std::string_view* code : {&a, &b}) {
    if (code->size() >= kGeneralSection.size() &&
        code->substr(code->size() - kGeneralSection.size()) == kGeneralSection) {
      code->remove_suffix(kGeneralSection.size());
    }
  }
  std::size_t i = 0;
  std::size_t j = 0;
  for (;;) {
    while (i < a.size() && (a[i] == '\\' || a[i] == '"')) {
      ++i;
    }
    while (j < b.size() && (b[j] == '\\' || b[j] == '"')) {
      ++j;
    }
    if (i == a.size() || j == b.size()) {
      return i == a.size() && j == b.size();
    }
    if (a[i++] != b[j++]) {
      return false;
    }
  }
}

// Whether `held` equals `typed` or saves alike with it, `saved` being `typed` as a save writes it.
bool SavesAlike(std::string_view typed, const std::string& saved, std::string_view held, formulon::ExcelLocale locale) {
  return typed == held || (MaySaveAlike(typed, held) && saved == formulon::io::escape_num_fmt_literals(held, locale));
}

}  // namespace

std::optional<std::uint16_t> find_num_fmt_id(const formulon::Workbook& wb, const formulon::StylesTable& styles,
                                             const TypedNumFmtCode& typed) {
  const formulon::ExcelProfile profile = wb.excel_profile();
  // The built-in id the entered code selects; the locale's rendering of a built-in never selects it.
  if (const std::optional<std::uint16_t> builtin = builtin_num_fmt_id_for_code(styles, profile, typed.entered)) {
    return builtin;
  }
  // A held record, one read from a file included (a save maps every use of its id), that its id resolves to: a
  // shadowed duplicate is skipped. Both views must agree: a currency `$0` and a held `"¥"0` or `\$0` are distinct.
  const std::string entered_saved = formulon::io::escape_num_fmt_literals(typed.entered, profile.locale);
  const std::string effective_saved = typed.effective == typed.entered
                                          ? entered_saved
                                          : formulon::io::escape_num_fmt_literals(typed.effective, profile.locale);
  for (const formulon::NumFmtRecord& n : styles.num_fmts) {
    std::optional<std::string_view> effective = formulon::num_fmt_record_code(styles, n);
    std::optional<std::string_view> read_back = formulon::num_fmt_record_read_back(styles, n, profile);
    const bool own_code = effective.has_value();
    if (!own_code) {
      // A record with no code resolves as its id does.
      effective = effective_num_fmt(styles, n.id);
      read_back = formulon::read_back_num_fmt(styles, n.id, profile);
    }
    if (effective.has_value() && read_back.has_value() &&
        SavesAlike(typed.entered, entered_saved, *read_back, profile.locale) &&
        SavesAlike(typed.effective, effective_saved, *effective, profile.locale) &&
        (!own_code || formulon::custom_num_fmt_record(styles, n.id) == &n)) {
      return n.id;
    }
  }
  return std::nullopt;
}

fm_status_t prepare_num_fmt_code(const formulon::Workbook& wb, const std::string& given, PreparedNumFmt* out) {
  out->code = typed_num_fmt_code(wb, given);
  out->id = find_num_fmt_id(wb, wb.styles(), out->code);
  if (out->id.has_value()) {
    return 0;
  }
  // A new custom entry one past every id in use.
  if (!entry_accepts_num_fmt(wb, out->code.entered)) {
    return invalid_argument("number_format is not a number format code Excel accepts", "field=number_format");
  }
  return check_custom_num_fmt_room(wb.styles(), largest_num_fmt_id_in_use(wb, wb.styles()));
}

fm_status_t register_num_fmt_code(formulon::Workbook& wb, const PreparedNumFmt& prepared, std::uint32_t* out_id) {
  if (prepared.id.has_value()) {
    *out_id = *prepared.id;
    return 0;
  }
  formulon::StylesTable& styles = wb.mutable_styles();
  std::uint32_t next_id = largest_num_fmt_id_in_use(wb, styles);
  std::uint16_t id = 0;
  if (auto rc = append_custom_num_fmt(styles, prepared.code, next_id, &id); rc != 0) {
    return rc;
  }
  *out_id = id;
  return 0;
}

fm_status_t add_num_fmt_code(formulon::Workbook& wb, const std::string& given, std::uint32_t* out_id) {
  PreparedNumFmt prepared;
  if (auto rc = prepare_num_fmt_code(wb, given, &prepared); rc != 0) {
    return rc;
  }
  return register_num_fmt_code(wb, prepared, out_id);
}

fm_status_t pivot_num_fmt_id_text(formulon::Workbook& wb, const char* code, std::string* out) {
  out->clear();
  if (code == nullptr || code[0] == '\0') {
    return 0;
  }
  if (auto rc = check_utf8(code, "field=number_format"); rc != 0) {
    return rc;
  }
  const std::string_view text(code);
  std::uint32_t id = 0;
  if (auto rc = add_num_fmt_code(wb, std::string(text), &id); rc != 0) {
    return rc;
  }
  *out = std::to_string(id);
  return 0;
}

std::optional<std::string_view> resolve_num_fmt_code(const formulon::Workbook& wb, std::uint16_t id) {
  return formulon::read_back_num_fmt(wb.styles(), id, wb.excel_profile());
}

const char* pivot_num_fmt_code(const formulon::Workbook& wb, std::string_view id_text) {
  if (id_text.empty()) {
    return nullptr;
  }
  std::uint32_t id = 0;
  for (const char c : id_text) {
    if (c < '0' || c > '9') {
      return nullptr;
    }
    id = id * 10U + static_cast<std::uint32_t>(c - '0');
    if (id > std::numeric_limits<std::uint16_t>::max()) {
      return nullptr;
    }
  }
  const std::optional<std::string_view> resolved = resolve_num_fmt_code(wb, static_cast<std::uint16_t>(id));
  return resolved.has_value() ? resolved->data() : nullptr;
}

void value_to_fm(const formulon::Value& v, TextStore& store, fm_value_t* out) {
  switch (v.kind()) {
    case formulon::ValueKind::Blank:
      out->kind = FM_VALUE_KIND_BLANK;
      out->u.number = 0.0;
      return;
    case formulon::ValueKind::Number:
      out->kind = FM_VALUE_KIND_NUMBER;
      out->u.number = v.as_number();
      return;
    case formulon::ValueKind::Bool:
      out->kind = FM_VALUE_KIND_BOOL;
      out->u.boolean = v.as_boolean() ? 1 : 0;
      return;
    case formulon::ValueKind::Text: {
      const std::string_view text = v.as_text();
      out->kind = FM_VALUE_KIND_TEXT;
      out->u.text = store_cstr(store, text);
      return;
    }
    case formulon::ValueKind::Error:
      out->kind = FM_VALUE_KIND_ERROR;
      // The C-ABI wire format for errors is the raw `ErrorCode` ordinal
      // (Null=0, Div0=1, Value=2, ...), NOT the OOXML wire code. This is
      // the single source of truth for the boundary; see the
      // `fm_value_t::u.error_code` contract in `formulon_c.h`.
      out->u.error_code = static_cast<int32_t>(v.as_error());
      return;
    case formulon::ValueKind::Array:
      // Array passthrough is reserved; the kind is reported but no
      // payload is exposed across the boundary in this bundle.
      out->kind = FM_VALUE_KIND_ARRAY;
      out->u.number = 0.0;
      return;
    case formulon::ValueKind::Ref:
      out->kind = FM_VALUE_KIND_REF;
      out->u.number = 0.0;
      return;
    case formulon::ValueKind::Lambda:
      out->kind = FM_VALUE_KIND_LAMBDA;
      out->u.number = 0.0;
      return;
    case formulon::ValueKind::Picture:
      out->kind = FM_VALUE_KIND_PICTURE;
      out->u.picture_id = v.as_picture().picture_id;
      return;
  }
  // Defensive default: surface as Blank rather than leaving uninitialised
  // bytes on the boundary. The switch above is exhaustive over every
  // `ValueKind` enumerator, so this branch is unreachable in practice.
  out->kind = FM_VALUE_KIND_BLANK;
  out->u.number = 0.0;
}

fm_status_t check_sheet_index(const fm_workbook_t* wb, std::size_t sheet_index) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const std::size_t count = wb->workbook().sheet_count();
  if (sheet_index >= count) {
    return set_binding_error(formulon::FormulonErrorCode::kSheetIndexOutOfRange,
                             ("sheet_index " + std::to_string(sheet_index) + " " + past_count(count, "sheet")).c_str(),
                             "sheet_index=" + std::to_string(sheet_index) + " sheet_count=" + std::to_string(count));
  }
  return 0;
}

namespace {

const char* sheet_kind_word(formulon::SheetKind kind) {
  switch (kind) {
    case formulon::SheetKind::kWorksheet:
      return "worksheet";
    case formulon::SheetKind::kChartsheet:
      return "chartsheet";
    case formulon::SheetKind::kDialogsheet:
      return "dialogsheet";
    case formulon::SheetKind::kMacrosheet:
      return "macrosheet";
    default:
      return "sheet of another type";
  }
}

}  // namespace

fm_status_t check_sheet_use(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use) {
  const formulon::SheetKind kind = wb->workbook().sheet(sheet_index).kind();
  const bool chartsheet = kind == formulon::SheetKind::kChartsheet;
  if (use == SheetUse::kChartsheet
          ? chartsheet
          : (kind == formulon::SheetKind::kWorksheet || (chartsheet && use == SheetUse::kWorksheetOrChartsheet))) {
    return 0;
  }
  const char* word = sheet_kind_word(kind);
  const char* need = use == SheetUse::kWorksheet    ? "a worksheet"
                     : use == SheetUse::kChartsheet ? "a chartsheet"
                                                    : "a worksheet or chartsheet";
  return invalid_argument(("sheet_index is a " + std::string(word) + ", but this call needs " + need).c_str(),
                          "sheet_index=" + std::to_string(sheet_index) + " kind=" + word);
}

fm_status_t refuse_opaque_change(const char* param, const char* what, std::size_t sheet_index) {
  return invalid_argument((std::string(param) + " changes " + what + " of a sheet that is not a worksheet").c_str(),
                          "sheet_index=" + std::to_string(sheet_index));
}

TextStore& fresh_read_scratch(const fm_workbook_t* wb) {
  TextStore& store = const_cast<TextStore&>(wb->read_scratch);
  formulon::c_api::release_text(store, const_cast<TextStore&>(wb->read_scratch_retired));
  return store;
}

const char* publish_scratch(const fm_workbook_t* wb, std::string text) {
  TextStore& store = fresh_read_scratch(wb);
  store.emplace_back(std::move(text));
  return store.back().c_str();
}

fm_status_t check_cell_coord(std::uint32_t row, std::uint32_t col) {
  if (formulon::Sheet::coord_in_grid(row, col)) {
    return 0;
  }
  return invalid_argument(formulon::Sheet::kMaxRows > row
                              ? ("col " + std::to_string(col) + " is outside the grid").c_str()
                              : ("row " + std::to_string(row) + " is outside the grid").c_str(),
                          cell_context(row, col));
}

std::string cell_context(std::uint32_t row, std::uint32_t col) {
  return "row=" + std::to_string(row) + " col=" + std::to_string(col);
}

fm_status_t read_notation(const fm_reference_notation_spec_t* spec, formulon::eval::FormulaNotation* out) {
  const fm_reference_notation_spec_t plain = FM_STRUCT_INIT(fm_reference_notation_spec_t);
  if (spec == nullptr) {
    spec = &plain;
  } else if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(spec->r1c1, "r1c1"); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(spec->has_base, "has_base"); rc != 0) {
    return rc;
  }
  if (spec->has_base == 1) {
    if (auto rc = check_cell_coord(spec->base_row, spec->base_col); rc != 0) {
      return rc;
    }
  }
  out->r1c1 = spec->r1c1 == FM_TRISTATE_TRUE;
  out->has_base = spec->has_base == 1;
  out->base_row = spec->base_row;
  out->base_col = spec->base_col;
  return 0;
}

fm_status_t check_index(std::size_t index, std::size_t size, const char* field) {
  if (index < size) {
    return 0;
  }
  return set_binding_error(formulon::FormulonErrorCode::kIndexOutOfRange,
                           (std::string(field) + " " + std::to_string(index) + " " + past_count(size, "item")).c_str(),
                           std::string(field) + "=" + std::to_string(index) + " count=" + std::to_string(size));
}

fm_status_t check_limit(std::size_t value, std::size_t bound, const char* field) {
  if (value < bound) {
    return 0;
  }
  return invalid_argument((std::string(field) + " " + std::to_string(value) + " is out of range (maximum " +
                           std::to_string(bound - 1U) + ")")
                              .c_str(),
                          std::string(field) + "=" + std::to_string(value) + " max=" + std::to_string(bound - 1U));
}

fm_status_t null_argument() {
  return set_binding_error(formulon::FormulonErrorCode::kBindingNullPointer, "a required argument must not be NULL");
}

fm_status_t null_argument(const char* what) {
  return set_binding_error(formulon::FormulonErrorCode::kBindingNullPointer,
                           (std::string(what) + " must not be NULL").c_str());
}

fm_status_t null_field(const std::string& field) {
  return set_binding_error(formulon::FormulonErrorCode::kInvalidArgument, (field + " must not be NULL").c_str(),
                           field + "=NULL");
}

fm_status_t empty_field(const char* field) {
  return invalid_argument((std::string(field) + " must not be empty").c_str(), std::string("field=") + field);
}

fm_status_t check_no_empty_text(std::initializer_list<OptionalText> texts) {
  for (const OptionalText& t : texts) {
    if (t.value != nullptr && t.value[0] == '\0') {
      return empty_field(t.field);
    }
  }
  return 0;
}

fm_status_t invalid_argument(const char* what, std::string context) {
  return set_binding_error(formulon::FormulonErrorCode::kInvalidArgument, what, std::move(context));
}

bool is_valid_error_code(int32_t error) {
  return error >= 0 && error <= static_cast<int32_t>(formulon::ErrorCode::Unknown);
}

fm_status_t invalid_error_code(int32_t error) {
  return invalid_argument(("error " + std::to_string(error) + " is not an error code").c_str(),
                          "error=" + std::to_string(error));
}

fm_status_t not_found(const char* what, std::string context) {
  return set_binding_error(formulon::FormulonErrorCode::kNotFound, what, std::move(context));
}

fm_status_t precondition_failed(const char* what, std::string context) {
  return set_binding_error(formulon::FormulonErrorCode::kPreconditionFailed, what, std::move(context));
}

fm_status_t check_sheet(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use) {
  if (auto rc = check_sheet_index(wb, sheet_index); rc != 0) {
    return rc;
  }
  return check_sheet_use(wb, sheet_index, use);
}

fm_status_t check_sheet_cell(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use, std::uint32_t row,
                             std::uint32_t col) {
  if (auto rc = check_sheet(wb, sheet_index, use); rc != 0) {
    return rc;
  }
  return check_cell_coord(row, col);
}

fm_status_t check_sheet_area(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use,
                             const fm_cell_rect_t& rect) {
  if (auto rc = check_sheet(wb, sheet_index, use); rc != 0) {
    return rc;
  }
  return check_sheet_rect(rect);
}

namespace {

fm_status_t utf8_error(std::string context) {
  return set_binding_error(formulon::FormulonErrorCode::kBindingUtf8EncodingError, "text is not valid UTF-8",
                           std::move(context));
}

}  // namespace

fm_status_t check_utf8(std::string_view text, std::string_view context) {
  return formulon::sheet_names::valid_utf8(text) ? 0 : utf8_error(std::string(context));
}

fm_status_t check_utf8(std::string_view text, std::string_view key, std::string_view value) {
  if (formulon::sheet_names::valid_utf8(text)) {
    return 0;
  }
  std::string context(key);
  context.append("=").append(value);
  return utf8_error(std::move(context));
}

fm_status_t check_utf8(std::string_view text, std::string_view key, std::size_t index) {
  return formulon::sheet_names::valid_utf8(text) ? 0 : utf8_error(std::string(key) + "=" + std::to_string(index));
}

fm_status_t check_cell_text_length(std::string_view text, const char* field) {
  constexpr std::uint64_t kCap = formulon::eval::kExcelTextCapUnits;
  // A UTF-8 sequence of at most 4 bytes yields at least one unit, so a longer
  // byte string is over the cap without walking it (or wrapping the count).
  if (text.size() <= kCap) {
    return 0;
  }
  const std::uint64_t units = text.size() > 4U * kCap ? (text.size() + 3U) / 4U : formulon::utf16_units_in(text);
  if (units <= kCap) {
    return 0;
  }
  return invalid_argument((std::string(field) + " must be at most " + std::to_string(kCap) + " UTF-16 units").c_str(),
                          std::string(field) + "_units=" + std::to_string(units));
}

fm_status_t check_utf8(std::initializer_list<const char*> texts) {
  std::size_t index = 0;
  for (const char* text : texts) {
    if (text != nullptr) {
      if (auto rc = check_utf8(text, "text_index", index); rc != 0) {
        return rc;
      }
    }
    ++index;
  }
  return 0;
}

fm_status_t check_cell_xf_index(const fm_workbook_t* wb, std::size_t xf_index) {
  return check_index(xf_index, wb->workbook().styles().cell_xfs.size(), "xf_index");
}

fm_status_t check_keeps_visible_sheet(const formulon::Workbook& workbook, std::uint32_t index) {
  if (workbook.sheet(index).view().visibility() != formulon::SheetVisibility::kVisible ||
      workbook.nearest_visible_sheet(index) != index) {
    return 0;
  }
  return precondition_failed("workbook needs a visible sheet", "sheet_index=" + std::to_string(index));
}

namespace {

// `formula`'s entry outcome as a status: 0 when stored, else the refusal located in `formula`.
fm_status_t entry_status(formulon::eval::EntryResult result, std::string_view formula,
                         const formulon::parser::ParseFailure& failure, std::string_view context) {
  switch (result) {
    case formulon::eval::EntryResult::kStored:
      return 0;
    case formulon::eval::EntryResult::kInvalidUtf8:
      return check_utf8(formula, context);
    case formulon::eval::EntryResult::kRefused:
      break;
  }
  return formula_parse_failed(formula, failure, std::string(context));
}

}  // namespace

namespace {

template <typename Check>
formulon::eval::EntryResult check_entry_spelling(const fm_workbook_t* wb, Check check) {
  if (formulon::eval::detail::in_engine_reentry_scope()) {
    // A refused edit must not change the spelling used by a later formula.
    auto spellings = wb->entered_spellings;
    return check(wb->workbook_before_refresh_on_load(), spellings);
  }
  return check(wb->workbook(), wb->entered_spellings);
}

template <typename Enter>
fm_status_t check_stored_entry(const fm_workbook_t* wb, std::string_view formula, std::string_view context,
                               std::string* out, Enter enter) {
  if (formula.empty()) {
    out->clear();
    return 0;
  }
  std::string stored;
  formulon::parser::ParseFailure failure;
  const auto result = check_entry_spelling(
      wb, [&](const auto& book, auto& spellings) { return enter(book, spellings, formula, &stored, &failure); });
  if (auto rc = entry_status(result, formula, failure, context); rc != 0) {
    return rc;
  }
  *out = std::string(strip_formula_prefix(stored));
  return 0;
}

}  // namespace

fm_status_t check_stored_formula(const fm_workbook_t* wb, std::string_view formula, std::string_view context,
                                 std::string* out) {
  return check_stored_entry(wb, formula, context, out, &formulon::eval::enter_stored_formula);
}

fm_status_t check_stored_name_body(const fm_workbook_t* wb, std::string_view formula, std::string_view context,
                                   std::string* out) {
  return check_stored_entry(wb, formula, context, out, &formulon::eval::enter_name_body);
}

std::string ingest_entered_formula(fm_workbook_t* wb, std::string_view formula) {
  if (formula.empty()) {
    return std::string();
  }
  std::string text(formula);
  wb->workbook().ingest_entered_formula(text);
  return std::string(strip_formula_prefix(text));
}

std::string format_runtime_id(std::uint32_t id) {
  return std::to_string(id);
}

bool parse_runtime_id(std::string_view text, std::uint32_t* out) {
  if (text.empty() || text.size() > 10U || text.front() == '0') {
    return false;
  }
  std::uint64_t value = 0;
  for (const char c : text) {
    if (c < '0' || c > '9') {
      return false;
    }
    value = value * 10U + static_cast<std::uint64_t>(c - '0');
  }
  if (value > std::numeric_limits<std::uint32_t>::max()) {
    return false;
  }
  *out = static_cast<std::uint32_t>(value);
  return true;
}

fm_status_t check_entered_cell_formula(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col,
                                       std::string_view formula, std::string_view context, std::string* bound,
                                       formulon::PreparedFormula* parsed) {
  formulon::parser::ParseFailure failure;
  const auto result = check_entry_spelling(wb, [&](const auto& book, auto& spellings) {
    return formulon::eval::enter_cell_formula(book, spellings, sheet, row, col, formula, bound, &failure, parsed);
  });
  return entry_status(result, formula, failure, context);
}

const formulon::parser::AstNode* parse_evaluated_formula(std::string_view formula, std::string_view bound,
                                                         formulon::Arena& arena, fm_status_t* rc) {
  formulon::parser::ParseFailure failure;
  const formulon::parser::AstNode* root = formulon::eval::parse_evaluated_formula(formula, bound, arena, &failure);
  *rc = root == nullptr ? formula_parse_failed(formula, failure, std::string()) : 0;
  return root;
}

std::string_view table_display_name_at(const formulon::Workbook& book, std::size_t sheet, std::uint32_t row,
                                       std::uint32_t col) {
  const std::optional<std::size_t> table = book.table_containing(sheet, row, col);
  return table ? std::string_view(book.tables()[*table].display_name) : std::string_view();
}

std::string display_formula_text(const formulon::Workbook& book, std::string_view model, std::string_view own_table) {
  if (!may_respell_formula(model)) {
    return std::string(model);
  }
  const std::optional<formulon::sheet_names::NameList> table_list =
      own_table.empty()
          ? std::nullopt
          : std::optional<formulon::sheet_names::NameList>(formulon::sheet_names::table_name_list(book.tables()));
  std::string shown = formulon::parser::display_structured_refs(model, own_table, table_list ? &*table_list : nullptr);
  if (book.spells_book_qualifiers(shown)) {
    shown = book.spell_book_qualifiers(shown);
  }
  return formulon::parser::spell_names_for_display(shown);
}

const char* display_formula(const formulon::Workbook& book, const std::string& model, TextStore& store,
                            std::string_view own_table) {
  if (!may_respell_formula(model)) {
    return model.c_str();
  }
  std::string shown = display_formula_text(book, model, own_table);
  return shown == model ? model.c_str() : store.emplace_back(std::move(shown)).c_str();
}

fm_status_t resolve_sheet_table(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t table_index,
                                std::size_t* out_global) {
  if (auto rc = check_sheet_index(wb, sheet_index); rc != 0) {
    return rc;
  }
  const auto& tables = wb->workbook().tables();
  std::size_t local = 0;
  for (std::size_t i = 0; i < tables.size(); ++i) {
    if (tables[i].sheet_index != sheet_index) {
      continue;
    }
    if (local == table_index) {
      *out_global = i;
      return 0;
    }
    ++local;
  }
  return check_index(table_index, local, "table_index");
}

std::size_t local_table_index(const formulon::Workbook& book, std::size_t global) {
  const auto& tables = book.tables();
  std::size_t local = 0;
  for (std::size_t i = 0; i < global; ++i) {
    if (tables[i].sheet_index == tables[global].sheet_index) {
      ++local;
    }
  }
  return local;
}

fm_status_t check_patch_op(fm_patch_op_t op, const char* field, bool clearable) {
  const bool ok = clearable ? patch_op_ok(op) : patch_op_ok_without_clear(op);
  return ok ? 0 : patch_op_refusal(op, field);
}

fm_status_t check_patch_ops(std::initializer_list<PatchOpField> fields) {
  for (const PatchOpField& f : fields) {
    if (auto rc = check_patch_op(f.op, f.field, f.clearable); rc != 0) {
      return rc;
    }
  }
  return 0;
}

fm_status_t patch_op_refusal(fm_patch_op_t op, const std::string& field) {
  const std::string context = field + "_op=" + std::to_string(static_cast<int>(op));
  return patch_op_ok(op) ? invalid_argument((field + " must not be null").c_str(), context)
                         : invalid_argument((field + "_op is not a patch op").c_str(), context);
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

void fm_workbook::settle_pivot_refresh_on_load() {
  if (!formulon::eval::detail::in_engine_reentry_scope()) {
    wb->settle_pivot_refresh_on_load(formulon::eval::default_registry());
  }
}
