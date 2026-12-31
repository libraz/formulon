//
// The fonts of a cell's formatted text runs under a cell format edit, and their part of a style capture.
//
// @size-budget: 6 KB

#ifndef FORMULON_CELL_RUN_FONTS_H_
#define FORMULON_CELL_RUN_FONTS_H_

#include <cstdint>
#include <vector>

#include "excel_profile.h"
#include "style_region.h"
#include "text_run.h"

namespace formulon {

class ByteReader;
class Sheet;
struct StylesTable;

/// The formatted text runs of one cell.
struct CellRuns {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::vector<TextRun> runs;
};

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

/// The formatted runs of every cell of `rect` that has some, row-major.
std::vector<CellRuns> capture_cell_runs(const Sheet& sheet, const StyleRect& rect);

/// Appends `cells` in the form `read_cell_runs` reads.
void append_cell_runs(std::vector<std::uint8_t>& out, const std::vector<CellRuns>& cells);

/// Reads what `append_cell_runs` wrote. False on malformed bytes, on cells out of order or outside `rect`, and on a run
/// list no cell can hold.
bool read_cell_runs(ByteReader& in, const StyleRect& rect, std::vector<CellRuns>& out);

/// Puts each cell's runs back where the cell still has runs over the same text.
void restore_cell_runs(Sheet& sheet, std::vector<CellRuns> cells);

}  // namespace formulon

#endif  // FORMULON_CELL_RUN_FONTS_H_
