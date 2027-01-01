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

namespace {

// Whole-column / whole-row rectangles stop at the sheet's populated extent; an
// empty extent yields an inverted rectangle (`top > bottom`).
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

// The orientation is decided on `area`, the untrimmed reference (a whole-column
// pair stays down however few rows hold data), with `square_across` settling a
// square one; the indices span `r`, the part read.
CategoryAxis category_axis(const SheetRect& area, const SheetRect& r, bool square_across) {
  const std::uint32_t height = area.bottom - area.top;
  const std::uint32_t width = area.right - area.left;
  const bool down = height > width || (height == width && !square_across);
  return {down, down ? r.top : r.left, down ? r.bottom : r.right, down ? r.left : r.top, down ? r.right : r.bottom};
}

// The part of 2-D category reference `area` that holds points: it keeps every level and the leading points, and
// ends at the last point with a populated cell, however far `area` reaches, as Excel caches it; an inverted
// rectangle (`top > bottom`) when `area` holds no cell.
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

// Whether `row` / `col` is hidden by the sheet's layout.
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

}  // namespace

Expected<CategoryCells, Error> category_cells(const Workbook& wb, const SheetRect& area, bool square_across,
                                              bool hide) {
  const SheetRect r = category_points(wb, area, square_across);
  CategoryCells out{r.sheet, category_axis(area, r, square_across), r.top <= r.bottom && r.left <= r.right, {}};
  if (!out.populated) {
    return out;
  }
  if (const std::uint64_t cells = cell_count(r); cells > kMaxRangeExpansionCells) {
    return chart_cell_budget_error(cells);
  }
  const Sheet& sheet = wb.sheet(r.sheet);
  for (std::uint32_t i = out.axis.first; i <= out.axis.last; ++i) {
    if (!hide || !(out.axis.down ? row_hidden(sheet, i) : col_hidden(sheet, i))) {
      out.points.push_back(i);
    }
  }
  return out;
}

Expected<std::vector<SheetRect>, Error> populated_areas(const Workbook& wb, const std::vector<SheetRect>& areas) {
  std::vector<SheetRect> trimmed;
  trimmed.reserve(areas.size());
  ResourceBudget cells(kMaxRangeExpansionCells, "chart_range_cells");
  for (const SheetRect& area : areas) {
    trimmed.push_back(trim_to_populated(wb, area));
    const std::uint64_t area_cells = cell_count(trimmed.back());
    if (!cells.consume(area_cells)) {
      return chart_cell_budget_error(cells.used() + area_cells);
    }
  }
  return trimmed;
}

SourceCells source_cells(const Workbook& wb, const std::vector<SheetRect>& areas, const std::vector<SheetRect>& trimmed,
                         bool hide) {
  SourceCells out;
  for (std::size_t a = 0; a < areas.size(); ++a) {
    const SheetRect& r = trimmed[a];
    const Sheet& sheet = wb.sheet(r.sheet);
    for (std::uint32_t col = r.left; col <= r.right && r.top <= r.bottom; ++col) {
      if (hide && col_hidden(sheet, col)) {
        continue;
      }
      for (std::uint32_t row = r.top; row <= r.bottom; ++row) {
        if (!hide || !row_hidden(sheet, row)) {
          out.cells.push_back(SourceCells::Cell{out.point_count++, ChartCellPos{r.sheet, row, col}});
        }
      }
    }
    const std::uint64_t seen = cell_count(r);
    out.had_cells = out.had_cells || seen > 0;
    out.point_count += cell_count(areas[a]) - seen;
  }
  return out;
}

bool values_run_across(const std::vector<SheetRect>& values) {
  return values.size() == 1U && values[0].right - values[0].left > values[0].bottom - values[0].top;
}

Value chart_cell_value(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  return picture_read_as_value_error(sheet.resolve_cell_value(row, col));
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
