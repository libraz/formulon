//
// The one wording for refusing a collection index past its count, and an empty pivot-table slot.

#ifndef FORMULON_INDEX_ERROR_H_
#define FORMULON_INDEX_ERROR_H_

#include <cstddef>
#include <string>

#include "utils/error.h"

namespace formulon {

/// `kIndexOutOfRange` for `field` = `index` at or past `count` items.
inline Error index_out_of_range(const char* field, std::size_t index, std::size_t count) {
  const std::string i = std::to_string(index);
  const std::string n = std::to_string(count);
  return make_error(FormulonErrorCode::kIndexOutOfRange,
                    std::string(field) + " " + i + " is out of range (" + n + (count == 1U ? " item)" : " items)"),
                    std::string(field) + "=" + i + " count=" + n);
}

/// `kEvalPivotInvalid` for a pivot index inside the sheet's pivots whose slot holds no table.
inline Error pivot_slot_empty(std::size_t sheet_index, std::size_t pivot_index) {
  return make_error(FormulonErrorCode::kEvalPivotInvalid, "pivot table entry is NULL",
                    "sheet_index=" + std::to_string(sheet_index) + " pivot_index=" + std::to_string(pivot_index));
}

}  // namespace formulon

#endif  // FORMULON_INDEX_ERROR_H_
