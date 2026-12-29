//
// Internal seam between the table part codec, the worksheet-tail LISTPARTS
// handling (`table_list_parts.cpp`) and the package-level table parts
// (`table_parts.cpp`). Not part of the public API.

#ifndef FORMULON_IO_XLSB_TABLE_RECORDS_INTERNAL_H_
#define FORMULON_IO_XLSB_TABLE_RECORDS_INTERNAL_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/xlsb/record.h"
#include "merge_range.h"
#include "sheet.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

/// The LISTPARTS block of a tail slot: record index range and its ids.
struct ListPartsBlock {
  std::size_t begin = 0;  // index of BrtBeginListParts
  std::size_t end = 0;    // index of BrtEndListParts
  std::vector<std::string> rel_ids;
};

/// The LISTPARTS block among `recs`, or nullopt when there is none or it is
/// malformed.
std::optional<ListPartsBlock> FindListParts(const std::vector<FramedRecord>& recs);

/// Removes the BrtListPart records naming `rel_ids` from the sheet (see the
/// definition).
void ReleaseSheetTables(Sheet& sheet, const std::vector<std::string>& rel_ids);

/// `bytes` re-framed with every BrtBeginListCol's header dxf and header cell
/// style cleared (see the definition).
std::optional<std::vector<std::uint8_t>> ClearColumnHeaders(const std::vector<std::uint8_t>& bytes,
                                                            std::uint32_t* cleared);

/// The cells the formulas of a table part name.
struct TableFormulaCells {
  struct Operand {
    /// Index into the source `BrtExternSheet` table; unset for the table's own sheet.
    std::optional<std::uint16_t> ixti;
    MergeRange rect;
  };
  std::vector<Operand> operands;
  /// A formula holds a token that cannot be stepped over or located, so it may name any cell.
  bool unknown = false;
};

/// Id, names and column captions of a table part, read without the checks that
/// make it model-readable (see the definition). Adds the cells its formulas
/// name to `cells` when non-null.
std::optional<TableMetadata> ReadRetainedIdentity(const std::vector<std::uint8_t>& bytes,
                                                  TableFormulaCells* cells = nullptr);

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_TABLE_RECORDS_INTERNAL_H_
