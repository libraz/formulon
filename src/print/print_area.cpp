
#include "print/print_area.h"

#include <cstddef>
#include <string>
#include <string_view>
#include <utility>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/function_registry.h"
#include "eval/reference_areas.h"
#include "sheet_rect.h"
#include "utils/a1_ref.h"
#include "workbook.h"

namespace formulon {
namespace print {
namespace {

using a1::kLastCol;
using a1::kLastRow;

/// The `formula` of the defined name `name` resolves to in the scope of
/// `sheet_index` (`DefinedNameIndex::resolve`), or `nullptr`.
const std::string* FindSheetScopedFormula(const Workbook& wb, std::uint32_t sheet_index, std::string_view name) {
  const std::size_t found =
      wb.defined_name_table().index().resolve(name, NameScope::only(static_cast<std::int32_t>(sheet_index)));
  return found == DefinedNameIndex::kNotFound ? nullptr : &wb.defined_names()[found].formula;
}

/// The areas the sheet-scoped name `defined_name` yields on `sheet_index`, evaluated as a reference in the sheet's
/// scope. Empty when the name is absent or its body does not yield areas all on the sheet (another sheet in any
/// area, 3-D, `#REF!`, an undefined name, an empty OFFSET, a body that does not parse or spans past the grid):
/// Excel then has no print area or titles, and the name is kept verbatim.
std::vector<SheetRect> HostAreas(const Workbook& wb, std::uint32_t sheet_index, std::string_view defined_name) {
  const std::string* formula = FindSheetScopedFormula(wb, sheet_index, defined_name);
  if (formula == nullptr) {
    return std::vector<SheetRect>();
  }
  auto areas = eval::resolve_name_body_areas(wb, sheet_index, *formula, eval::default_registry());
  if (!areas) {
    return std::vector<SheetRect>();
  }
  for (const SheetRect& area : areas.value()) {
    if (area.sheet != sheet_index) {
      return std::vector<SheetRect>();
    }
  }
  return std::move(areas.value());
}

}  // namespace

Expected<std::vector<CellRange>, Error> resolve_print_area(const Workbook& wb, std::uint32_t sheet_index) {
  // An absent print area is not an error (empty result): callers fall back to
  // the sheet's used range.
  const std::vector<SheetRect> areas = HostAreas(wb, sheet_index, kPrintAreaName);
  std::vector<CellRange> ranges;
  ranges.reserve(areas.size());
  for (const SheetRect& area : areas) {
    ranges.push_back(CellRange{area.top, area.left, area.bottom, area.right});
  }
  return ranges;
}

Expected<PrintTitles, Error> resolve_print_titles(const Workbook& wb, std::uint32_t sheet_index) {
  const std::vector<SheetRect> areas = HostAreas(wb, sheet_index, kPrintTitlesName);
  // Measured on Excel: more than two areas, or an area that is neither whole rows nor whole columns, sets no
  // titles; a repeated span keeps the later one.
  PrintTitles titles;
  if (areas.size() > 2U) {
    return titles;
  }
  for (const SheetRect& area : areas) {
    const bool whole_rows = area.left == 0U && area.right == kLastCol;
    const bool whole_cols = area.top == 0U && area.bottom == kLastRow;
    if (whole_rows == whole_cols) {
      return PrintTitles{};
    }
    if (whole_rows) {
      titles.repeat_rows = std::make_pair(area.top, area.bottom);
    } else {
      titles.repeat_cols = std::make_pair(area.left, area.right);
    }
  }
  return titles;
}

}  // namespace print
}  // namespace formulon
