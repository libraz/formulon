//
// The fonts of a cell's formatted text runs under a cell format edit.
//
// @size-budget: 4 KB

#ifndef FORMULON_CELL_RUN_FONTS_H_
#define FORMULON_CELL_RUN_FONTS_H_

#include <cstdint>
#include <vector>

#include "excel_profile.h"
#include "style_region.h"

namespace formulon {

class Sheet;
struct StylesTable;

/// Carries a cell format edit of a rectangle into the formatted runs of its cells, as Excel does: construct it before
/// the edit, call `apply` after. An edit writes each font property it changed on the cell into every run that states a
/// font; a named style that includes the font replaces those fonts whole. Neighbouring runs left with equal fonts
/// become one. A run without a font stays without, and an edit that leaves the cell's font alone changes no run.
class CellRunFontEdit {
 public:
  CellRunFontEdit(Sheet& sheet, const StylesTable& styles, const StyleRect& rect);

  /// `locale` decides the family of a theme-linked style font (`completion_family`).
  void apply(ExcelLocale locale) const;

 private:
  struct EditedCell {
    StyleCell at;
    std::uint32_t xf_before;
  };
  Sheet& sheet_;
  const StylesTable& styles_;
  std::vector<EditedCell> cells_;
};

}  // namespace formulon

#endif  // FORMULON_CELL_RUN_FONTS_H_
