//
// The one wording for refusing a sheet index, sheet position or defined-name scope past the sheet count.

#ifndef FORMULON_SHEET_INDEX_ERROR_H_
#define FORMULON_SHEET_INDEX_ERROR_H_

#include <cstddef>
#include <cstdint>
#include <string>

#include "utils/error.h"

namespace formulon {

namespace detail {

/// `kSheetIndexOutOfRange` naming `param` in the text and `key` in the context.
inline Error sheet_count_refusal(const char* param, const std::string& value, const char* key,
                                 std::size_t sheet_count) {
  const std::string count = std::to_string(sheet_count);
  return make_error(
      FormulonErrorCode::kSheetIndexOutOfRange,
      std::string(param) + " " + value + " is out of range (" + count + (sheet_count == 1U ? " sheet)" : " sheets)"),
      std::string(key) + "=" + value + " sheet_count=" + count);
}

}  // namespace detail

/// `kSheetIndexOutOfRange` naming the parameter `param`, for a sheet position that is not `sheet_index`.
inline Error sheet_position_out_of_range(const char* param, std::size_t position, std::size_t sheet_count) {
  return detail::sheet_count_refusal(param, std::to_string(position), param, sheet_count);
}

/// The refusal of a `sheet_index` at or past `sheet_count`.
inline Error sheet_index_out_of_range(std::size_t sheet_index, std::size_t sheet_count) {
  return sheet_position_out_of_range("sheet_index", sheet_index, sheet_count);
}

/// The refusal of a defined-name scope that is neither workbook scope (-1) nor a sheet of the workbook.
inline Error local_sheet_id_out_of_range(std::int32_t local_sheet_id, std::size_t sheet_count) {
  return detail::sheet_count_refusal("local_sheet_id", std::to_string(local_sheet_id), "scope", sheet_count);
}

}  // namespace formulon

#endif  // FORMULON_SHEET_INDEX_ERROR_H_
