//
// Internal seam between the name / sheet-range table builders (`name_xti_tables.cpp`) and the `xl/workbook.bin`
// stream writer (`workbook_bin_writer.cpp`). Not part of the public API.

#ifndef FORMULON_IO_XLSB_WORKBOOK_BIN_WRITER_INTERNAL_H_
#define FORMULON_IO_XLSB_WORKBOOK_BIN_WRITER_INTERNAL_H_

#include <string_view>

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

/// The text a name's `BrtName` record stores: a built-in drops `_xlnm.`.
std::string_view RecordNameText(std::string_view name);

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_WORKBOOK_BIN_WRITER_INTERNAL_H_
