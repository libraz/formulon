
#include "c_api/parts/common.h"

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
#include "eval/formula_entry.h"
#include "eval/formula_localize.h"
#include "eval/function_registry.h"
#include "eval/recalc_reentry.h"
#include "index_error.h"
#include "io/xml_utils.h"
#include "parser/formula_prefix.h"
#include "parser/parse_status.h"
#include "parser/reference.h"
#include "parser/structured_ref_spelling.h"
#include "sheet.h"
#include "sheet_index_error.h"
#include "sheet_name.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/heap_budget.h"
#include "utils/number_text.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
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

}  // namespace

const char* store_cstr(TextStore& store, std::string_view text) {
  store.emplace_back(text.data(), text.size());
  return store.back().c_str();
}

const char* store_cstr_or_null(TextStore& store, std::string_view text) {
  return text.empty() ? nullptr : store_cstr(store, text);
}

fm_status_t copy_owned_bytes(const std::vector<std::uint8_t>& bytes, std::uint8_t** out_bytes, std::size_t* out_len) {
  RETURN_IF_ERROR_WITH(formulon::check_heap({bytes.size()}), set_last_error);
  auto* buffer = new std::uint8_t[bytes.size()];
  if (!bytes.empty()) {
    std::memcpy(buffer, bytes.data(), bytes.size());
  }
  *out_bytes = buffer;
  *out_len = bytes.size();
  return 0;
}

void clear_last_error() {
  formulon::io::begin_xml_call();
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
  if (const auto memory = formulon::io::check_xml_memory(); !memory && err.code != FormulonErrorCode::kOutOfMemory) {
    return set_last_error(memory.error());
  }
  g_last_error_message = err.message();
  g_last_error_context = err.context();
  return static_cast<fm_status_t>(err.code);
}

fm_status_t finish_status(const formulon::Expected<void, formulon::Error>& r) {
  return r ? 0 : set_last_error(r.error());
}

fm_status_t finish_xml_edit(const formulon::Expected<void, formulon::Error>& r) {
  return r ? finish_status(formulon::io::check_xml_memory()) : set_last_error(r.error());
}

fm_status_t set_binding_error(formulon::FormulonErrorCode code, const char* message, std::string context) {
  return set_last_error(formulon::make_error(code, message != nullptr ? message : "", std::move(context)));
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
  return set_last_error(formulon::make_error(formulon::parser::parse_error_status(failure.code),
                                             std::string(failure.message), std::move(context)));
}

fm_status_t check_reference_whitespace(const fm_workbook_t* wb, std::string_view text, const std::string& path,
                                       formulon::FormulonErrorCode code) {
  const std::optional<formulon::parser::ParseFailure> failure =
      formulon::eval::refused_entry_whitespace(wb->workbook(), text);
  return failure.has_value() ? set_binding_error(code, std::string(failure->message).c_str(), "field=" + path) : 0;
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

// An edit failure wins; a part the applied edit had no memory to rebuild (`memory`, taken before the calculation
// could call the host) comes next, then a calculation failure.
fm_status_t applied_edit_status(fm_status_t applied, formulon::Expected<void, formulon::Error> memory,
                                formulon::Expected<void, formulon::Error> calculated) {
  formulon::Expected<void, formulon::Error>& result = memory ? calculated : memory;
  if (applied != 0 || result) {
    return applied;
  }
  formulon::Error& error = result.error();
  if (!error.context().empty()) {
    error.append_context(" ");
  }
  error.append_context("edit=applied");
  return set_last_error(error);
}

}  // namespace

fm_status_t finish_counted_edit(fm_workbook_t* wb, fm_status_t applied, formulon::EditPasses passes) {
  auto memory = formulon::io::check_xml_memory();
  auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().finish_counted_edit(formulon::eval::default_registry(), passes,
                                                                     applied == 0);
  }();
  return applied_edit_status(applied, std::move(memory), std::move(result));
}

fm_status_t finish_cell_edit(fm_workbook_t* wb, fm_status_t applied, formulon::EditPasses passes) {
  auto memory = formulon::io::check_xml_memory();
  auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().finish_cell_edit(formulon::eval::default_registry(), passes,
                                                                  applied == 0);
  }();
  return applied_edit_status(applied, std::move(memory), std::move(result));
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
  return applied_edit_status(0, formulon::Expected<void, formulon::Error>::Ok(), std::move(result));
}

fm_status_t finish_formula_entry(fm_workbook_t* wb, fm_status_t applied, std::size_t sheet,
                                 const formulon::MergeRange& anchors) {
  auto memory = formulon::io::check_xml_memory();
  auto result = [&] {
    const ScopedLastErrorState saved;
    return wb->workbook_before_refresh_on_load().finish_formula_entry(formulon::eval::default_registry(), applied == 0,
                                                                      sheet, anchors);
  }();
  return applied_edit_status(applied, std::move(memory), std::move(result));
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

fm_status_t check_range_count(std::size_t n, const std::string& path) {
  if (n > kMaxRangesPerCApiCall) {
    return set_binding_error(formulon::FormulonErrorCode::kSecurityResourceLimit,
                             (member_path(path, "range_count") + " is above the limit").c_str(),
                             formulon::limit_context("ranges", n, kMaxRangesPerCApiCall));
  }
  return 0;
}

}  // namespace

fm_status_t check_profile_id(const char* profile_id, const std::string& path, formulon::ExcelProfile* out) {
  // The id is echoed into the diagnostic context, which must stay UTF-8.
  if (auto rc = check_utf8(profile_id, "field", path); rc != 0) {
    return rc;
  }
  if (formulon::parse_excel_profile_id(profile_id, out)) {
    return 0;
  }
  return invalid_argument_at(path, " is not a profile id", quoted_context(path, profile_id));
}

namespace {

fm_status_t outside_grid(const std::string& path, std::uint32_t first_row, std::uint32_t first_col,
                         std::uint32_t last_row, std::uint32_t last_col) {
  return invalid_argument_at(path, " is outside the grid",
                             "first_row=" + std::to_string(first_row) + " first_col=" + std::to_string(first_col) +
                                 " last_row=" + std::to_string(last_row) + " last_col=" + std::to_string(last_col));
}

}  // namespace

fm_status_t check_grid_cell(std::uint32_t row, std::uint32_t col, const std::string& row_path,
                            const std::string& col_path) {
  if (formulon::Sheet::rect_in_grid(row, col, row, col)) {
    return 0;
  }
  return outside_grid(row < formulon::Sheet::kMaxRows ? col_path : row_path, row, col, row, col);
}

fm_status_t check_sheet_rect(const fm_cell_rect_t& rect, const std::string& path) {
  if (formulon::Sheet::rect_in_grid(rect.first_row, rect.first_col, rect.last_row, rect.last_col)) {
    return 0;
  }
  return outside_grid(path, rect.first_row, rect.first_col, rect.last_row, rect.last_col);
}

fm_status_t check_rect_list(const fm_cell_rect_t* ranges, std::size_t range_count, const std::string& path) {
  if (range_count == 0U) {
    const std::string list = member_path(path, "ranges");
    return invalid_argument_at(list, " needs at least one range", list + "=[] count=0");
  }
  if (ranges == nullptr) {
    return set_binding_error(formulon::FormulonErrorCode::kBindingNullPointer,
                             (member_path(path, "ranges") + " must not be NULL").c_str());
  }
  if (auto rc = check_range_count(range_count, path); rc != 0) {
    return rc;
  }
  const std::string list_path = member_path(path, "ranges");
  for (std::size_t i = 0; i < range_count; ++i) {
    if (auto rc = check_sheet_rect(ranges[i], element_path(list_path, i)); rc != 0) {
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

std::string quoted_context(std::string_view key, std::string_view value) {
  std::string out(key);
  out += '=';
  if (!value.empty()) {
    out += '"';
    out.append(value);
    out += '"';
  }
  return out;
}

std::string context_number(double value) {
  if (std::isnan(value)) {
    return "NaN";
  }
  if (std::isinf(value)) {
    return value > 0.0 ? "Infinity" : "-Infinity";
  }
  return formulon::fixed_string(value, 6);
}

fm_status_t check_finite_non_negative(double value, const char* field) {
  if (std::isfinite(value) && value >= 0.0) {
    return 0;
  }
  return invalid_argument_at(std::string(field), " must be finite and not negative",
                             std::string(field) + "=" + context_number(value));
}

fm_status_t check_finite_non_negative(double value, const std::string& path, const char* member, MemberNamer namer) {
  if (std::isfinite(value) && value >= 0.0) {
    return 0;
  }
  return check_finite_non_negative(value, namer(path, member).c_str());
}

fm_status_t check_finite(double value, const char* field) {
  if (std::isfinite(value)) {
    return 0;
  }
  return invalid_argument_at(std::string(field), " must be finite", std::string(field) + "=" + context_number(value));
}

fm_status_t check_finite(double value, const std::string& path, const char* member, MemberNamer namer) {
  if (std::isfinite(value)) {
    return 0;
  }
  return check_finite(value, namer(path, member).c_str());
}

fm_status_t check_top_amount(double* amount, const TopAmountBounds& bounds, std::optional<double> held,
                             const std::string& path, const std::string& detail) {
  if (held.has_value() && *amount == *held) {
    return 0;
  }
  const double value = bounds.truncates ? std::trunc(*amount) : *amount;
  if (value >= bounds.min && (!bounds.max.has_value() || value <= *bounds.max)) {
    *amount = value;
    return 0;
  }
  const std::string what = path +
                           (bounds.max.has_value() ? " must be in " + formulon::fixed_string(bounds.min, 0) + ".." +
                                                         formulon::fixed_string(*bounds.max, 0)
                                                   : " must be at least " + formulon::fixed_string(bounds.min, 0)) +
                           " for this filter type";
  return invalid_argument(what.c_str(), path + "=" + formulon::fixed_string(*amount, 6) + " " + detail);
}

fm_status_t value_from_fm(const fm_value_t& in, formulon::Value* out, const char* param,
                          std::optional<std::size_t> index) {
  const std::string path = index ? element_path(param, *index) : std::string(param);
  switch (in.kind) {
    case FM_VALUE_KIND_BLANK:
      *out = formulon::Value::blank();
      return 0;
    case FM_VALUE_KIND_NUMBER:
      if (auto rc = check_finite(in.u.number, path, "u.number"); rc != 0) {
        return rc;
      }
      *out = formulon::Value::number(in.u.number);
      return 0;
    case FM_VALUE_KIND_BOOL:
      *out = formulon::Value::boolean(in.u.boolean != 0);
      return 0;
    case FM_VALUE_KIND_TEXT:
      if (in.u.text == nullptr) {
        return null_field(member_path(path, "u.text"));
      }
      if (auto rc = check_utf8(in.u.text, "field", member_path(path, "u.text")); rc != 0) {
        return rc;
      }
      *out = formulon::Value::text(in.u.text);
      return 0;
    case FM_VALUE_KIND_ERROR:
      if (!is_valid_error_code(in.u.error_code)) {
        return invalid_error_code(in.u.error_code, member_path(path, "u.error_code"));
      }
      *out = formulon::Value::error(static_cast<formulon::ErrorCode>(in.u.error_code));
      return 0;
    default:
      return invalid_argument_at(member_path(path, "kind"), " is not accepted here",
                                 "kind=" + std::to_string(static_cast<int>(in.kind)));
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

fm_status_t check_enum_domain(std::int64_t value, std::int64_t min, std::int64_t max, const std::string& path,
                              const char* member, MemberNamer namer) {
  if (value >= min && value <= max) {
    return 0;
  }
  return check_enum_domain(value, min, max, namer(path, member).c_str());
}

fm_status_t check_color(const fm_color_t& color, const std::string& path) {
  const std::string kind = member_path(path, "kind");
  if (auto rc = check_enum_domain(color.kind, FM_COLOR_KIND_NONE, FM_COLOR_KIND_AUTO, kind.c_str()); rc != 0) {
    return rc;
  }
  return check_color_tint(color, path);
}

fm_status_t check_color(const fm_color_t& color, const std::string& path, const char* member, MemberNamer namer) {
  if (color.kind >= FM_COLOR_KIND_NONE && color.kind <= FM_COLOR_KIND_AUTO && std::isfinite(color.tint)) {
    return 0;
  }
  return check_color(color, namer(path, member));
}

fm_status_t check_color_tint(const fm_color_t& color, const std::string& path) {
  return check_finite(color.tint, path, "tint");
}

fm_status_t check_flag(std::int32_t value, const char* field) {
  return check_enum_domain(value, 0, 1, field);
}

fm_status_t check_flag(std::int32_t value, const std::string& path, const char* member, MemberNamer namer) {
  return check_enum_domain(value, 0, 1, path, member, namer);
}

fm_status_t check_tristate(std::int32_t value, const char* field) {
  return check_enum_domain(value, FM_TRISTATE_DEFAULT, FM_TRISTATE_TRUE, field);
}

fm_status_t check_tristate(std::int32_t value, const std::string& path, const char* member, MemberNamer namer) {
  return check_enum_domain(value, FM_TRISTATE_DEFAULT, FM_TRISTATE_TRUE, path, member, namer);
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
    const formulon::Error err = formulon::sheet_index_out_of_range(sheet_index, count);
    return set_binding_error(err.code, err.message().c_str(), err.context());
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

fm_status_t check_record_coord(std::uint32_t row, std::uint32_t col, const std::string& row_path,
                               const std::string& col_path) {
  if (formulon::Sheet::coord_in_grid(row, col)) {
    return 0;
  }
  return invalid_argument(formulon::Sheet::kMaxRows > row
                              ? (col_path + " " + std::to_string(col) + " is outside the grid").c_str()
                              : (row_path + " " + std::to_string(row) + " is outside the grid").c_str(),
                          cell_context(row, col));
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

fm_status_t read_notation(const fm_reference_notation_spec_t* spec, const std::string& path,
                          formulon::eval::FormulaNotation* out) {
  const fm_reference_notation_spec_t plain = FM_STRUCT_INIT(fm_reference_notation_spec_t);
  if (spec == nullptr) {
    spec = &plain;
  } else if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(spec->r1c1, path, "r1c1"); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(spec->has_base, path, "has_base"); rc != 0) {
    return rc;
  }
  if (spec->has_base == 1) {
    if (auto rc = check_record_coord(spec->base_row, spec->base_col, member_path(path, "base_row"),
                                     member_path(path, "base_col"));
        rc != 0) {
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
  const formulon::Error err = formulon::index_out_of_range(field, index, size);
  return set_binding_error(err.code, err.message().c_str(), err.context());
}

fm_status_t check_index(std::size_t index, std::size_t size, const std::string& path, const char* member,
                        MemberNamer namer) {
  if (index < size) {
    return 0;
  }
  return check_index(index, size, namer(path, member).c_str());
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

fm_status_t check_wb_pointers(const fm_workbook_t* wb, std::initializer_list<const void*> args) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  for (const void* arg : args) {
    if (arg == nullptr) {
      return null_argument();
    }
  }
  return 0;
}

fm_status_t check_wb_args(const fm_workbook_t* wb, std::initializer_list<NamedArgument> args) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  for (const NamedArgument& arg : args) {
    if (arg.pointer == nullptr) {
      return null_argument(arg.name);
    }
  }
  return 0;
}

fm_status_t null_field(const std::string& field) {
  return set_binding_error(formulon::FormulonErrorCode::kBindingNullPointer, (field + " must not be NULL").c_str(),
                           field + "=NULL");
}

std::string member_path(std::string_view path, std::string_view member) {
  std::string out(path);
  if (!out.empty()) {
    out += '.';
  }
  out.append(member);
  return out;
}

std::string element_path(std::string_view path, std::size_t index) {
  return std::string(path) + "[" + std::to_string(index) + "]";
}

fm_status_t empty_field(const char* field) {
  return empty_field(std::string_view(field));
}

fm_status_t empty_field(std::string_view field) {
  const std::string name(field);
  return invalid_argument_at(name, " must not be empty", "field=" + name);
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

fm_status_t invalid_argument_at(const std::string& subject, const char* constraint, std::string context) {
  return invalid_argument((subject + constraint).c_str(), std::move(context));
}

bool is_valid_error_code(int32_t error) {
  return error >= 0 && error <= static_cast<int32_t>(formulon::ErrorCode::Unknown);
}

fm_status_t invalid_error_code(int32_t error, const std::string& path) {
  return invalid_argument((path + " " + std::to_string(error) + " is not an error code").c_str(),
                          "error=" + std::to_string(error));
}

fm_status_t not_found(const char* what, std::string context) {
  return set_binding_error(formulon::FormulonErrorCode::kNotFound, what, std::move(context));
}

fm_status_t not_found_at(const std::string& subject, const char* constraint, std::string context) {
  return not_found((subject + constraint).c_str(), std::move(context));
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

fm_status_t check_sheet_area(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use, const fm_cell_rect_t& rect,
                             const std::string& path) {
  if (auto rc = check_sheet(wb, sheet_index, use); rc != 0) {
    return rc;
  }
  return check_sheet_rect(rect, path);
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
    if (!strings::is_ascii_digit(c)) {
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
  return patch_op_ok(op) ? invalid_argument_at(field, " must not be null", context)
                         : invalid_argument_at(field, "_op is not a patch op", context);
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

void fm_workbook::settle_pivot_refresh_on_load() {
  if (!formulon::eval::detail::in_engine_reentry_scope()) {
    wb->settle_pivot_refresh_on_load(formulon::eval::default_registry());
  }
}
