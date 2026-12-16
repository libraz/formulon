#include "sheet_copy_names.h"

#include <cstdint>

#include "sheet_name.h"
#include "utils/a1_ref.h"
#include "utils/name_syntax.h"
#include "utils/strings.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace {

// Longest table name whose copy separates its number with an underscore.
// @limit: excel
constexpr std::uint32_t kShortTableNameUnits = 3U;

/// Strips a trailing " (<digits>)" and returns the base, or the whole name
/// when nothing would remain or the suffix is absent.
std::string_view strip_copy_suffix(std::string_view name) {
  if (name.size() < 2 || name.back() != ')') {
    return name;
  }
  std::size_t pos = name.size() - 1;
  std::size_t digits_end = pos;
  while (pos > 0 && strings::is_ascii_digit(name[pos - 1])) {
    --pos;
  }
  if (pos == digits_end || pos < 2 || name[pos - 1] != '(' || name[pos - 2] != ' ') {
    return name;
  }
  const std::size_t base_len = pos - 2;
  return base_len == 0 ? name : name.substr(0, base_len);
}

}  // namespace

std::string copy_sheet_default_name(std::string_view source_name, const std::vector<std::string_view>& existing_names) {
  const std::string_view base = strip_copy_suffix(source_name);
  for (std::size_t n = 2;; ++n) {
    const std::string suffix = " (" + std::to_string(n) + ")";
    std::string candidate(base);
    candidate += suffix;
    if (utf16_units_in(candidate) > sheet_names::kMaxNameUnits) {
      const std::uint32_t room = sheet_names::kMaxNameUnits - utf16_units_in(suffix);
      std::string_view cut = base.substr(0, utf16_to_byte_offset_floor(base, room));
      std::string_view trimmed = cut;
      while (!trimmed.empty() && (trimmed.back() == ' ' || trimmed.back() == '\'')) {
        trimmed.remove_suffix(1);
      }
      if (!trimmed.empty()) {
        cut = trimmed;
      }
      candidate.assign(cut);
      candidate += suffix;
    }
    bool taken = false;
    for (const std::string_view existing : existing_names) {
      if (sheet_names::write_collides(existing, candidate)) {
        taken = true;
        break;
      }
    }
    if (!taken) {
      return candidate;
    }
  }
}

std::string copy_table_name(std::string_view source_table_name, std::size_t tables_in_workbook,
                            bool (*name_taken)(void* ctx, std::string_view candidate), void* ctx) {
  // A source name of at most three units always takes the underscore.
  const bool separated = utf16_units_in(source_table_name) <= kShortTableNameUnits;
  for (std::size_t n = tables_in_workbook + 2;; ++n) {
    std::string candidate(source_table_name);
    if (separated) {
      candidate += '_';
    }
    candidate += std::to_string(n);
    if (names_cell_reference(candidate) && n <= a1::kMaxRows) {
      // A valid source reads as a cell only with a zero-padded row, which is N itself:
      // the first N past the grid is the first that does not.
      n = a1::kMaxRows;
      continue;
    }
    if (!name_taken(ctx, candidate)) {
      return candidate;
    }
  }
}

}  // namespace formulon
