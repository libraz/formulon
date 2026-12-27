#include "chart/chart_source.h"

#include <algorithm>
#include <cstdint>
#include <optional>
#include <string>

#include "chart/chart_template.h"
#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/reference_areas.h"
#include "parser/ast.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/number_text.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace {

Error invalid(std::string_view formula, std::string_view why) {
  return make_error(FormulonErrorCode::kIoChartInvalidReference, "Chart reference is invalid",
                    std::string(formula) + ": " + std::string(why));
}

/// Whether a reference is made only of A1 areas (a union included), and whether one of them omits its sheet.
enum class AreaForm : std::uint8_t { kOther, kQualified, kUnqualified };

AreaForm area_form(const Workbook& wb, std::string_view formula) {
  const eval::ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  Arena arena{kDefaultArenaChunkBytes, kMaxEvalArenaBytes};
  const parser::AstNode* root = eval::parse_formula_entry(strip_formula_prefix(formula), arena);
  if (root == nullptr) {
    return AreaForm::kOther;
  }
  // An area's sheet is its first endpoint's: `Sheet1!B2:B5` qualifies `B5` too.
  const auto form = [](const parser::AstNode& n) {
    const bool range = n.kind() == parser::NodeKind::RangeOp;
    if (!range && n.kind() != parser::NodeKind::Ref) {
      return AreaForm::kOther;
    }
    for (std::uint32_t i = 0; range && i < n.as_range_arity(); ++i) {
      if (n.as_range_operand(i).kind() != parser::NodeKind::Ref) {
        return AreaForm::kOther;
      }
    }
    const parser::AstNode& first = range ? n.as_range_operand(0) : n;
    return first.as_ref().sheet.empty() ? AreaForm::kUnqualified : AreaForm::kQualified;
  };
  if (root->kind() != parser::NodeKind::UnionOp) {
    return form(*root);
  }
  AreaForm out = AreaForm::kQualified;
  for (std::uint32_t i = 0; i < root->as_union_arity(); ++i) {
    const AreaForm f = form(root->as_union_child(i));
    if (f == AreaForm::kOther) {
      return f;
    }
    out = f == AreaForm::kUnqualified ? f : out;
  }
  return out;
}

/// Whether a reference leaf of `n` (an area's first endpoint, or a defined name) names no sheet; `[0]!Name` names
/// its own book and counts as qualified.
bool has_unqualified_leaf(const parser::AstNode& n) {
  switch (n.kind()) {
    case parser::NodeKind::Ref:
      return n.as_ref().sheet.empty();
    case parser::NodeKind::NameRef:
      return n.as_name_sheet().empty();
    case parser::NodeKind::RangeOp:
      return has_unqualified_leaf(n.as_range_operand(0));
    case parser::NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < n.as_union_arity(); ++i) {
        if (has_unqualified_leaf(n.as_union_child(i))) {
          return true;
        }
      }
      return false;
    default:
      return false;
  }
}

/// Whether a stored chart reference names no sheet for one of its areas or names: Excel resolves a stored c:f only
/// when each is sheet-qualified or `[0]!`-qualified.
bool stored_ref_unqualified(const Workbook& wb, std::string_view formula) {
  const eval::ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  Arena arena{kDefaultArenaChunkBytes, kMaxEvalArenaBytes};
  const parser::AstNode* root = eval::parse_formula_entry(strip_formula_prefix(formula), arena);
  return root != nullptr && has_unqualified_leaf(*root);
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

Expected<ResolvedSource, Error> resolve_stored_chart_ref(const Workbook& wb, std::size_t host_sheet,
                                                         std::string_view formula,
                                                         const eval::FunctionRegistry& registry) {
  if (stored_ref_unqualified(wb, formula)) {
    return invalid(strip_formula_prefix(formula), "a stored reference names its sheet or book");
  }
  return resolve_chart_source(wb, host_sheet, formula, registry);
}

Expected<void, Error> check_chart_title_ref(const Workbook& wb, std::size_t host_sheet, std::string_view formula,
                                            const eval::FunctionRegistry& registry) {
  RETURN_IF_ERROR(resolve_chart_source(wb, host_sheet, formula, registry));
  if (area_form(wb, formula) == AreaForm::kUnqualified) {
    return invalid(strip_formula_prefix(formula), "a title reference names its sheet");
  }
  return Expected<void, Error>::Ok();
}

std::string chart_ref_storage(const Workbook& wb, std::size_t host_sheet, std::string_view formula,
                              const eval::FunctionRegistry& registry) {
  if (area_form(wb, formula) == AreaForm::kOther) {
    return std::string(formula);
  }
  auto src = resolve_chart_source(wb, host_sheet, formula, registry);
  if (!src) {
    return std::string(formula);
  }
  const std::vector<SheetRect>& areas = src.value().areas;
  std::string out = areas.size() > 1 ? "(" : "";
  for (std::size_t i = 0; i < areas.size(); ++i) {
    const SheetRect& r = areas[i];
    out += i == 0 ? "" : ",";
    out += chart_rect_ref(wb.sheet(r.sheet).name(), r.top, r.left, r.bottom, r.right);
  }
  return areas.size() > 1 ? out + ")" : out;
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

SheetRect chart_format_cell(const std::vector<SheetRect>& areas) {
  const SheetRect& a = areas[0];
  if (a.bottom > a.top) {
    return SheetRect{a.sheet, a.top + 1U, a.left, a.top + 1U, a.left};
  }
  if (a.right > a.left) {
    return SheetRect{a.sheet, a.top, a.left + 1U, a.top, a.left + 1U};
  }
  const SheetRect& b = areas.size() > 1 ? areas[1] : a;
  return SheetRect{b.sheet, b.top, b.left, b.top, b.left};
}

SheetRect category_points(const Workbook& wb, const SheetRect& area, bool square_across) {
  SheetRect r = area;
  const auto extent = wb.sheet(area.sheet).populated_extent(area.top, area.left, area.bottom, area.right);
  if (!extent.has_value()) {
    r.top = 1;
    r.bottom = 0;
  } else if (category_axis(area, area, square_across).down) {
    r.bottom = extent->last_row;
  } else {
    r.right = extent->last_col;
  }
  return r;
}

bool values_run_across(const std::vector<SheetRect>& values) {
  return values.size() == 1U && values[0].right - values[0].left > values[0].bottom - values[0].top;
}

Value chart_cell_value(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  return picture_read_as_value_error(sheet.resolve_cell_value(row, col));
}

bool row_hidden(const Sheet& sheet, std::uint32_t row) {
  if (const RowLayout* entry = find_row_override(sheet.layout(), row); entry != nullptr) {
    return entry->hidden;
  }
  return sheet.format_defaults().zero_height;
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
