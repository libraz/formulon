//
// Name generation for a sheet copy: the default copy name of a worksheet and
// the renamed tables it carries.

#ifndef FORMULON_SHEET_COPY_NAMES_H_
#define FORMULON_SHEET_COPY_NAMES_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

namespace formulon {

/// Returns the default name of a copy of the worksheet `source_name`.
///
/// A trailing " (<digits>)" is stripped from the source (when something
/// remains) to form the base; the result is the first "base (N)", N >= 2, that
/// matches no entry of `existing_names` under worksheet-name identity. A name
/// over 31 UTF-16 units has its base truncated on a code-point boundary, then
/// trailing spaces and apostrophes are dropped (a base that would become empty
/// keeps its truncated form).
std::string copy_sheet_default_name(std::string_view source_name, const std::vector<std::string_view>& existing_names);

/// Returns the name of the copy of a table named `source_table_name`.
///
/// The candidate is the source name followed by N, where N starts at
/// `tables_in_workbook + 2`; an underscore separates them when the source
/// name is at most three UTF-16 units. A candidate that reads as a cell
/// (`names_cell_reference`) moves N past the last grid row; while
/// `name_taken(ctx, candidate)` holds, N advances by one. `name_taken` owns the
/// case-insensitive comparison against table and defined names. A function
/// pointer plus context rather than `std::function`, which would cost binary
/// size for one call site.
std::string copy_table_name(std::string_view source_table_name, std::size_t tables_in_workbook,
                            bool (*name_taken)(void* ctx, std::string_view candidate), void* ctx);

}  // namespace formulon

#endif  // FORMULON_SHEET_COPY_NAMES_H_
