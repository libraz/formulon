//
// The one wording for refusing a sheet index or sheet position past the sheet count.

#ifndef FORMULON_SHEET_INDEX_ERROR_H_
#define FORMULON_SHEET_INDEX_ERROR_H_

#include <cstddef>
#include <string>

#include "utils/error.h"

namespace formulon {

/// `kSheetIndexOutOfRange` naming the parameter `param`, for a sheet position that is not `sheet_index`.
inline Error sheet_position_out_of_range(const char* param, std::size_t position, std::size_t sheet_count) {
  const std::string value = std::to_string(position);
  const std::string count = std::to_string(sheet_count);
  return make_error(
      FormulonErrorCode::kSheetIndexOutOfRange,
      std::string(param) + " " + value + " is out of range (" + count + (sheet_count == 1U ? " sheet)" : " sheets)"),
      std::string(param) + "=" + value + " sheet_count=" + count);
}

/// The refusal of a `sheet_index` at or past `sheet_count`.
inline Error sheet_index_out_of_range(std::size_t sheet_index, std::size_t sheet_count) {
  return sheet_position_out_of_range("sheet_index", sheet_index, sheet_count);
}

}  // namespace formulon

#endif  // FORMULON_SHEET_INDEX_ERROR_H_
