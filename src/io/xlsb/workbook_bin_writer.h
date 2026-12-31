//
// Writer of the `xl/workbook.bin` stream: workbook globals, the sheet
// bundle, the supporting-book and `BrtExternSheet` tables and the `BrtName`
// table. The name and sheet-range tables are built once per workbook and
// shared with every sheet's cell encoder so `ilbl` / `ixti` assignments stay
// consistent.

#ifndef FORMULON_IO_XLSB_WORKBOOK_BIN_WRITER_H_
#define FORMULON_IO_XLSB_WORKBOOK_BIN_WRITER_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/xlsb/ptg_writer.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

/// One `BrtName` slot: the record's name and scope (`-1`: workbook, else
/// the 0-based sheet it is scoped to).
struct OrderedName {
  std::string name;
  std::int32_t itab = -1;
  /// True for a workbook-scope unknown-function stub.
  bool user_function_stub = false;
  /// The slot's entry in `Workbook::defined_names()`; empty for a placeholder or stub.
  std::optional<std::size_t> defined_index;
  /// A placeholder's `fCalcExp` bit as its first occurrence in save order creates it; empty when none recorded it.
  std::optional<bool> calc_exp;
};

/// Builds the workbook's `BrtName` records in Excel's order: by the record
/// text under the profile's collation, equal text by scope (sheets by name,
/// the workbook last). Slot `i` is the record `ilbl == i + 1` reaches.
void BuildOrderedNames(const Workbook& wb, std::vector<OrderedName>& ordered_names);

/// Builds the `name -> ilbl` map `encode_ptgs` consults for a formula that
/// lives in `scope_sheet_id` (`-1` for a workbook-scoped defined name).
NameTable BuildNameTableForScope(const Workbook& wb, const std::vector<OrderedName>& ordered_names,
                                 std::int32_t scope_sheet_id);

/// The `name -> ilbl` map of the `_xlfn.` records alone, for a calculated formula of a pivot cache: its other names are
/// the cache's own fields and items.
NameTable BuildLaterFunctionTable(const std::vector<OrderedName>& ordered_names);

/// Builds the `BrtExternSheet` table for the whole workbook, with the
/// external links its entries can name, and fills `ordered_names` as
/// `BuildOrderedNames` does, over one walk of the sheet formulas.
Expected<SheetRangeTable, Error> BuildNameAndSheetRangeTables(const Workbook& wb,
                                                              const std::vector<std::string>& sheet_names,
                                                              std::vector<OrderedName>& ordered_names);

/// Attributes of `name.extra_attrs` its BrtName has no field for; the
/// record carries publishToServer, workbookParameter, functionGroupId and a
/// one-character ASCII shortcutKey.
std::uint32_t unwritten_name_attrs(const DefinedName& name);

/// Emits the whole `xl/workbook.bin` record stream. `link_rel_ids` holds
/// the workbook relationship id of each external link part, in
/// `sheet_ranges.links` order; `shapes` is `defined_name_shapes(wb)`.
Expected<std::vector<std::uint8_t>, Error> BuildWorkbookBin(const Workbook& wb,
                                                            const std::vector<OrderedName>& ordered_names,
                                                            const std::vector<NameShape>& shapes,
                                                            const SheetRangeTable& sheet_ranges,
                                                            const std::vector<std::string>& sheet_names,
                                                            const std::vector<std::string>& link_rel_ids);

/// The `[N]` a chart part of the saved `.xlsb` spells for each link number, indexed by it: the 1-based place of the
/// book in the list `BuildWorkbookBin` writes, this workbook's own entry (link number 0) included.
std::vector<std::uint32_t> chart_book_places(const SheetRangeTable& sheet_ranges);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_WORKBOOK_BIN_WRITER_H_
