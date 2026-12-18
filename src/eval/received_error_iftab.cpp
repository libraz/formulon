// @size-budget: 6 KB
//
// The measured (function, argument position) iftab table and its lookup. See
// received_error_iftab.h.

#include "eval/received_error_iftab.h"

#include <algorithm>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string_view>

#include "parser/func_id_table.h"

namespace formulon::eval {

namespace {

struct RichValueIftabRow {
  std::uint16_t id;
  std::uint16_t iftab_mask;
  std::uint16_t plain_mask;
  std::uint8_t tail_start;
  std::uint8_t group;
};

#include "eval/generated/rich_value_iftab.inc"

// Ids at or above this are table keys only; those functions never carry iftab.
constexpr std::uint16_t kSyntheticIdBase = 0x8000U;

// The function id the measured table is keyed by, or 0 when the function is in neither table.
std::uint16_t FunctionId(std::string_view name) {
  if (const parser::XlsbFuncEntry* entry = parser::lookup_func_by_name(name)) {
    return entry->id;
  }
  const std::uint16_t* begin = std::begin(kRichValueIftabNameOffsets);
  const std::uint16_t* end = std::end(kRichValueIftabNameOffsets);
  const std::uint16_t* it = std::lower_bound(begin, end, name, [](std::uint16_t offset, std::string_view key) {
    return std::string_view(kRichValueIftabNameText + offset) < key;
  });
  if (it != end && name == std::string_view(kRichValueIftabNameText + *it)) {
    return kRichValueIftabNameIds[it - begin];
  }
  return 0;
}

// The measured row of function `id`; false when it has none.
bool IftabRow(std::uint16_t id, RichValueIftabRow* out) {
  const std::uint16_t* ids_end = std::end(kRichValueIftabFirstOnlyIds);
  const std::uint16_t* first = std::lower_bound(std::begin(kRichValueIftabFirstOnlyIds), ids_end, id);
  if (first != ids_end && *first == id) {
    *out = RichValueIftabRow{id, 1U, 0U, 0U, 0U};
    return true;
  }
  const auto* end = std::end(kRichValueIftabRows);
  const auto* row = std::lower_bound(std::begin(kRichValueIftabRows), end, id,
                                     [](const RichValueIftabRow& r, std::uint16_t key) { return r.id < key; });
  if (row == end || row->id != id) {
    return false;
  }
  *out = *row;
  return true;
}

}  // namespace

std::optional<std::uint32_t> received_error_iftab(std::string_view name, std::uint32_t argpos, bool by_reference) {
  const std::uint16_t id = FunctionId(name);
  if (id == 0U) {
    return 0U;
  }
  if (!by_reference) {
    return id < kSyntheticIdBase ? id : 0U;
  }
  RichValueIftabRow row{};
  if (argpos == 0U || !IftabRow(id, &row)) {
    return 0U;
  }
  const std::uint32_t tail = row.tail_start;
  const std::uint32_t group = row.group;
  if (group != 0U && argpos >= tail + group) {
    argpos = tail + (argpos - tail) % group;
  }
  const std::uint32_t bit = argpos <= 16U ? 1U << (argpos - 1U) : 0U;
  if ((row.plain_mask & bit) != 0U) {
    return std::nullopt;
  }
  return (row.iftab_mask & bit) != 0U && id < kSyntheticIdBase ? id : 0U;
}

}  // namespace formulon::eval
