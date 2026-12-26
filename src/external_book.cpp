
#include "external_book.h"

#include <cstddef>
#include <cstdint>
#include <string_view>

#include "sheet_name.h"
#include "utils/index_sort.h"
#include "value.h"

namespace formulon {

std::vector<std::uint64_t> ExternalBook::sorted_cell_keys() const {
  std::vector<std::uint64_t> keys;
  keys.reserve(cells.size());
  for (const auto& entry : cells) {
    keys.push_back(entry.first);
  }
  sort_by_index(keys, [](std::uint64_t lhs, std::uint64_t rhs) { return lhs < rhs; });
  return keys;
}

std::uint32_t ExternalBook::sheet_index(std::string_view sheet) const noexcept {
  const std::size_t index = ::formulon::sheet_names::resolve(sheet_names, sheet);
  return index == ::formulon::sheet_names::kNotFound ? kNoSheet : static_cast<std::uint32_t>(index);
}

const ExternalBookName* ExternalBook::find_name(std::string_view name, std::uint32_t scope_sheet) const noexcept {
  const std::size_t index =
      ::formulon::sheet_names::resolve_by(names.size(), [&](std::size_t i, ::formulon::sheet_names::Fold fold) {
        return names[i].scope_sheet == scope_sheet && ::formulon::sheet_names::same(names[i].name, name, fold);
      });
  return index == ::formulon::sheet_names::kNotFound ? nullptr : &names[index];
}

bool ExternalBook::cached_extent(std::uint32_t sheet, std::uint32_t* last_row, std::uint32_t* last_col) const noexcept {
  bool any = false;
  for (const auto& entry : cells) {
    if ((entry.first >> kSheetShift) != sheet) {
      continue;
    }
    const auto row = static_cast<std::uint32_t>((entry.first >> kRowShift) & kRowMask);
    const auto col = static_cast<std::uint32_t>(entry.first & kColMask);
    *last_row = any && *last_row > row ? *last_row : row;
    *last_col = any && *last_col > col ? *last_col : col;
    any = true;
  }
  return any;
}

bool ExternalBook::sheet_readable(std::uint32_t sheet) const noexcept {
  if (!sheet_has_data(sheet)) {
    return false;
  }
  if (!sheet_refresh_failed(sheet)) {
    return true;
  }
  // A refresh-failed sheet stays readable while it keeps any cached cell.
  for (const auto& entry : cells) {
    if ((entry.first >> kSheetShift) == sheet) {
      return true;
    }
  }
  return false;
}

Value ExternalBook::referenced_cell(std::uint32_t sheet, std::uint32_t row, std::uint32_t col) const noexcept {
  const auto found = cells.find(cell_key(sheet, row, col));
  if (found == cells.end()) {
    return sheet_refresh_failed(sheet) ? Value::error(ErrorCode::Ref)
                                       : Value::blank(BlankGridProjection::kReferenceGridZero);
  }
  return found->second.resolved();
}

Value ExternalBook::cached_cell(std::uint32_t sheet, std::uint32_t row, std::uint32_t col) const noexcept {
  const auto found = cells.find(cell_key(sheet, row, col));
  if (found == cells.end()) {
    return Value::blank(BlankGridProjection::kReferenceGridZero);
  }
  return found->second.resolved();
}

}  // namespace formulon
