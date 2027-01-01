#ifndef FORMULON_IO_PACKAGE_READER_COMMON_H_
#define FORMULON_IO_PACKAGE_READER_COMMON_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <tuple>
#include <unordered_set>
#include <vector>

#include "io/read_options.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {

/// Marks as dynamic the formulas of sheet `sheet_index` whose `(row, col, entry)` in `cell_metadata` names
/// `dynamic_array_entry`, and clears the mark on the others; 0 marks none.
void mark_sheet_dynamic_arrays(
    Workbook& wb, std::size_t sheet_index, std::uint32_t dynamic_array_entry,
    const std::vector<std::tuple<std::uint32_t, std::uint32_t, std::uint32_t>>& cell_metadata);

/// The error a failed `Workbook::add_sheet_validated` surfaces: an invalid or colliding name becomes
/// `kIoSheetCorrupt` with `message` and `context`, any other error passes through.
Error sheet_add_error(Error error, std::string_view message, std::string context);

/// Tags the parts derived from modelled content: the legacy drawing a sheet's `comment_vml_path()` names, the binary
/// index a sheet relationship names, and the part of each external-book link with its relationships part.
void mark_model_derived_parts(const Workbook& wb, std::vector<PassthroughPart>& parts);

/// Reads the person list the threaded comments name from the first internal person relationship in `unknown_rels`
/// whose part the package carries; that relationship leaves the list and its part is marked consumed.
Expected<void, Error> consume_persons_part(const ZipReader& zip, Workbook& wb,
                                           std::unordered_set<std::string>& consumed_parts,
                                           std::vector<UnknownRelationship>& unknown_rels);

/// The profile a package read assigns: the one in `options`, else the workbook's.
ExcelProfile load_profile(const Workbook& wb, const ReadOptions& options);

/// The locale of the profile a package read assigns (`load_profile`).
ExcelLocale load_locale(const Workbook& wb, const ReadOptions& options);

/// The host of the profile a package read assigns, as `load_locale`.
ExcelHost load_host(const Workbook& wb, const ReadOptions& options);

/// A loaded cell, row or column style index: kept when it names an entry of `wb`'s cellXfs, else the default xf, so a
/// save does not re-emit a dangling index. Without a styles part there is no table and the index is kept.
std::uint32_t loaded_cell_xf(const Workbook& wb, std::uint32_t xf_index);

/// Completes the styles just read from a package under the profile the load assigns (`load_locale`), before anything
/// fingerprints them: the cell fonts, the characters Excel narrows in each number-format code read from the file, and
/// the custom table styles named like a built-in one, which Excel discards.
void complete_loaded_styles(StylesTable& styles, const Workbook& wb, const ReadOptions& options);

/// Refuses with `kOutOfMemory` when the heap cannot hold the list of formula cells of any sheet from `first_sheet` on.
Expected<void, Error> check_room_for_formula_lists(const Workbook& wb, std::size_t first_sheet = 0U);

/// Final steps of a package read, once every part is in the workbook: legacy implicit intersections,
/// phonetic fonts, pivot refresh, the requested profile, the scheme font names (the theme is in place by now), the
/// column widths that are only the sheet default, then the recalc marks. A marked formula opens uncalculated since
/// entry unless it anchors an array formula saved without `aca` (`arrays_without_aca`), as Excel reads it. Refuses with
/// `kOutOfMemory` when the heap cannot hold the walks over the formulas.
Expected<void, Error> finish_loaded_workbook(Workbook& wb, const ReadOptions& options,
                                             const std::vector<std::vector<CellAddress>>& recalc_marked,
                                             const std::vector<std::vector<CellAddress>>& arrays_without_aca);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_PACKAGE_READER_COMMON_H_
