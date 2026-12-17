//
// Excel's name syntax, shared by defined names and table display names.
//
// A name is 1-255 UTF-16 units. Its first character is a letter, `_` or
// `\`; later ones may also be digits, `.` and `?`. Any non-ASCII code point
// counts as a letter except full-width ASCII and U+3000, which are read as
// their ASCII counterparts first. TRUE / FALSE, an A1 cell inside the grid
// and any name opening with an R1C1 reference (`R`, `C`, `RC`, `R2...`,
// `C3...`, `RC3...`) are refused; a row or column number off the grid
// (`R0`, `C16385` as R1C1) is no reference. A defined name additionally
// refuses `\` followed by exactly one character.

#ifndef FORMULON_UTILS_NAME_SYNTAX_H_
#define FORMULON_UTILS_NAME_SYNTAX_H_

#include <cstdint>
#include <string_view>

namespace formulon {

/// Longest defined or table name, in UTF-16 units.
// @limit: excel
inline constexpr std::uint32_t kMaxDefinedNameUnits = 255U;

/// True when `name` is a valid table display name.
bool is_valid_table_name(std::string_view name);

/// True when `name` is a valid defined name.
bool is_valid_defined_name(std::string_view name);

/// True when `name` reads as a cell by the rule names are refused by: an A1
/// cell inside the grid or an R1C1 opening, after the full-width fold.
bool names_cell_reference(std::string_view name);

/// True when `name` is, or opens with, an R1C1 reference spelled with the
/// given row and column letters (a locale's R1C1 tokens), by the rule that
/// refuses `R` / `C` names. Full-width ASCII folds first.
bool opens_with_r1c1(std::string_view name, char row_letter, char col_letter);

/// True when `name` opens with such an R1C1 reference and goes on past it with
/// anything but a `.`: `R1X`, `R1C1X`, `RC1C`, but not `R1`, `R1C1` or `R1.X`
/// (a field of cell R1). Excel refuses such a name typed into an A1 formula.
bool opens_with_r1c1_run(std::string_view name, char row_letter, char col_letter);

}  // namespace formulon

#endif  // FORMULON_UTILS_NAME_SYNTAX_H_
