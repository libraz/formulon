//
// Print_Area / Print_Titles resolution.
//
// Excel stores a sheet's print area and repeat-rows/columns as the
// built-in sheet-scoped defined names `_xlnm.Print_Area` and
// `_xlnm.Print_Titles`. This module evaluates those names' bodies as
// references in the sheet's scope and exposes the areas they yield on the
// sheet as plain 0-based inclusive rectangles for the pagination engine.

#ifndef FORMULON_PRINT_PRINT_AREA_H_
#define FORMULON_PRINT_PRINT_AREA_H_

#include <cstdint>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

namespace print {

/// Built-in sheet-scoped defined names Excel stores the print settings under.
inline constexpr std::string_view kPrintAreaName = "_xlnm.Print_Area";
inline constexpr std::string_view kPrintTitlesName = "_xlnm.Print_Titles";

/// A rectangular cell range, 0-based and inclusive on both corners.
///
/// `first_row <= last_row` and `first_col <= last_col` hold for every
/// range returned by this module; the parser normalises swapped corners.
struct CellRange {
  std::uint32_t first_row = 0;
  std::uint32_t first_col = 0;
  std::uint32_t last_row = 0;
  std::uint32_t last_col = 0;
};

/// The repeat-rows / repeat-columns encoded by `_xlnm.Print_Titles`.
///
/// `repeat_rows` is a 0-based inclusive `[first_row, last_row]` span;
/// `repeat_cols` is a 0-based inclusive `[first_col, last_col]` span.
/// Either may be absent when the defined name only encodes one axis.
struct PrintTitles {
  std::optional<std::pair<std::uint32_t, std::uint32_t>> repeat_rows;
  std::optional<std::pair<std::uint32_t, std::uint32_t>> repeat_cols;
};

/// Resolves the print area for sheet `sheet_index` (0-based).
///
/// Evaluates the sheet's `_xlnm.Print_Area` body as a reference (names,
/// OFFSET / INDEX ranges, unions and whole rows / columns all resolve) into
/// one rectangle per area. Empty when the name is absent or its body does not
/// yield areas all on this sheet (another sheet in any area, 3-D, `#REF!`, an
/// undefined name, an empty range, a body that does not parse or spans past
/// the grid), as Excel then has no print area. Never fails.
Expected<std::vector<CellRange>, Error> resolve_print_area(const Workbook& wb, std::uint32_t sheet_index);

/// Resolves the repeat-rows / repeat-columns for sheet `sheet_index`.
///
/// Evaluates the sheet's `_xlnm.Print_Titles` body like the print area: a
/// whole-row area is the repeat rows, a whole-column area the repeat
/// columns, and a repeated span keeps the later one. Empty when the name is
/// absent, its body does not yield areas all on this sheet, or it yields more
/// than two areas or one that is neither whole rows nor whole columns.
/// Never fails.
Expected<PrintTitles, Error> resolve_print_titles(const Workbook& wb, std::uint32_t sheet_index);

}  // namespace print
}  // namespace formulon

#endif  // FORMULON_PRINT_PRINT_AREA_H_
