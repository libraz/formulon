#include "chart/chart_source.h"

#include <algorithm>
#include <optional>
#include <string>

#include "eval/reference_areas.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "utils/a1_ref.h"
#include "utils/formula_text.h"
#include "utils/number_text.h"
#include "utils/resource_budget.h"
#include "workbook.h"

namespace formulon {
namespace {

Error invalid(std::string_view formula, std::string_view why) {
  return make_error(FormulonErrorCode::kIoChartInvalidReference, "Chart reference is invalid",
                    std::string(formula) + ": " + std::string(why));
}

}  // namespace

Expected<ResolvedSource, Error> resolve_chart_source(const Workbook& wb, std::size_t host_sheet,
                                                     std::string_view formula, const eval::FunctionRegistry& registry) {
  const std::optional<std::size_t> host =
      host_sheet == kChartNoHostSheet ? std::nullopt : std::optional<std::size_t>(host_sheet);
  auto areas = eval::resolve_reference_areas(wb, host, formula, registry);
  if (!areas) {
    return invalid(strip_formula_prefix(formula), areas.error());
  }
  ResolvedSource out;
  out.areas = std::move(areas.value());
  return out;
}

SheetRect trim_to_populated(const Workbook& wb, SheetRect r) {
  const bool whole_col = a1::spans_all_rows(r.top, r.bottom);
  const bool whole_row = a1::spans_all_cols(r.left, r.right);
  if (!whole_col && !whole_row) {
    return r;
  }
  const auto extent = wb.sheet(r.sheet).populated_extent(0, 0, Sheet::kMaxRows - 1, Sheet::kMaxCols - 1);
  if (!extent.has_value()) {
    r.top = 1;
    r.bottom = 0;
    return r;
  }
  if (whole_col) {
    r.bottom = std::min(r.bottom, extent->last_row);
  }
  if (whole_row) {
    r.right = std::min(r.right, extent->last_col);
  }
  return r;
}

bool row_hidden(const Sheet& sheet, std::uint32_t row) {
  if (const RowLayout* entry = find_row_override(sheet.layout(), row); entry != nullptr) {
    return entry->hidden;
  }
  return sheet.format_defaults().zero_height;
}

std::uint64_t visible_row_count(const Sheet& sheet, std::uint32_t first, std::uint32_t last) {
  const SheetLayout& layout = sheet.layout();
  std::uint64_t overrides = 0;
  std::uint64_t hidden = 0;
  for (auto it = row_override_lower_bound(layout, first); it != layout.row_overrides.end() && it->row <= last; ++it) {
    ++overrides;
    hidden += it->hidden ? 1U : 0U;
  }
  const std::uint64_t total = static_cast<std::uint64_t>(last) - first + 1U;
  if (sheet.format_defaults().zero_height) {
    hidden += total - overrides;
  }
  return total - hidden;
}

bool col_hidden(const Sheet& sheet, std::uint32_t col) {
  for (const ColumnLayout& span : sheet.layout().columns) {
    if (col >= span.first && col <= span.last) {
      return span.hidden;
    }
  }
  return false;
}

Error chart_cell_budget_error(std::uint64_t cells) {
  return make_error(FormulonErrorCode::kSecurityResourceLimit, "Source exceeds materialization limit",
                    limit_context("chart_range_cells", cells, kMaxRangeExpansionCells));
}

Error chart_point_limit_error(std::uint64_t points) {
  return make_error(FormulonErrorCode::kInvalidArgument, "Point count exceeds Excel row limit",
                    limit_context("chart_points", points, Sheet::kMaxRows));
}

std::string count_text(std::uint64_t n) {
  char buf[24];
  const int len = format_unsigned(buf, sizeof(buf), n);
  return std::string(buf, len > 0 ? static_cast<std::size_t>(len) : 0U);
}

}  // namespace formulon
