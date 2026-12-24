#include "eval/text_format/display_text.h"

#include <cmath>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "eval/locale_text.h"
#include "eval/text_format/number_format.h"
#include "num_fmt_locale.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "workbook.h"

namespace formulon {
namespace text_format {
namespace {

constexpr std::string_view kOverflowText = "########";

DisplayText render_text(std::string_view text, std::string_view code) {
  DisplayText result;
  if (apply_text_format(text, code, result.text, FormatDialect::kStored) != FormatStatus::kOk) {
    result.text = std::string(text);
    result.status = DisplayStatus::kInvalidFormat;
  }
  return result;
}

DisplayText render_number(double number, std::string_view code, bool date1904, CodeOrigin origin) {
  DisplayText result;
  if (!std::isfinite(number)) {
    result.text = std::string(kOverflowText);
    result.status = DisplayStatus::kOverflow;
    return result;
  }
  const std::string_view effective = code.empty() ? std::string_view("General") : code;
  std::string out;
  switch (apply_format(number, effective, out, date1904, FormatDialect::kStored, false, origin)) {
    case FormatStatus::kOk:
      result.text = std::move(out);
      break;
    case FormatStatus::kOverflow:
      result.text = std::string(kOverflowText);
      result.status = DisplayStatus::kOverflow;
      break;
    case FormatStatus::kValueError:
      apply_format(number, "General", result.text, date1904, FormatDialect::kStored);
      result.status = DisplayStatus::kInvalidFormat;
      break;
  }
  return result;
}

DisplayText format_value(const Value& value, std::string_view code, bool date1904, ExcelProfile profile,
                         CodeOrigin origin) {
  eval::ScopedEvalProfile profile_scope(profile);
  switch (value.kind()) {
    case ValueKind::Number:
      return render_number(value.as_number(), code, date1904, origin);
    case ValueKind::Text:
      return render_text(value.as_text(), code);
    case ValueKind::Bool:
      return render_text(eval::locale_bool_text(value.as_boolean()), code);
    case ValueKind::Error: {
      DisplayText result;
      result.text = std::string(eval::locale_error_text(value.as_error()));
      return result;
    }
    default:
      return DisplayText{};
  }
}

CodeOrigin builtin_code_origin(std::uint16_t id) {
  return id == 18U || id == 19U ? CodeOrigin::kBuiltinTime : CodeOrigin::kBuiltin;
}

}  // namespace

DisplayText format_value_for_display(const Value& value, std::string_view code, bool date1904, ExcelProfile profile) {
  return format_value(value, code, date1904, profile, CodeOrigin::kRecord);
}

DisplayText format_value_for_builtin_id(const Value& value, std::uint16_t id, bool date1904, ExcelProfile profile) {
  return format_value(value, localized_builtin_num_fmt(id, profile), date1904, profile, builtin_code_origin(id));
}

DisplayText format_value_for_xf(const Value& value, const StylesTable& styles, const CellXf* xf, bool date1904,
                                ExcelProfile profile) {
  const CodeOrigin origin = xf == nullptr || custom_num_fmt_record(styles, xf->num_fmt_id) != nullptr
                                ? CodeOrigin::kRecord
                                : builtin_code_origin(xf->num_fmt_id);
  return format_value(value, number_format_code_for_xf(styles, xf, profile), date1904, profile, origin);
}

std::string_view number_format_code_for_xf(const StylesTable& styles, const CellXf* xf, ExcelProfile profile) {
  if (xf == nullptr) {
    return {};
  }
  const std::optional<std::string_view> code = effective_num_fmt(styles, xf->num_fmt_id, profile);
  return code ? *code : std::string_view{};
}

DisplayText format_cell_for_display(const Workbook& workbook, const Sheet& sheet, std::uint32_t row,
                                    std::uint32_t col) {
  const EffectiveXf choice = select_effective_xf(sheet, row, col);
  const std::vector<CellXf>& xfs = workbook.styles().cell_xfs;
  const CellXf* xf = nullptr;
  if (!xfs.empty()) {
    const std::uint32_t xf_index = choice.xf_index < xfs.size() ? choice.xf_index : 0U;
    xf = &xfs[xf_index];
  }
  eval::ScopedEvalProfile profile_scope(workbook.excel_profile(), workbook.text_index_unit());
  return format_value_for_xf(sheet.resolve_cell_value(row, col), workbook.styles(), xf, workbook.date1904(),
                             workbook.excel_profile());
}

}  // namespace text_format
}  // namespace formulon
