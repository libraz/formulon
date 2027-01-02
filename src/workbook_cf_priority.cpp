#include "workbook_cf_priority.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <limits>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "io/cf_overlay.h"
#include "io/xlsb/cf_records.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/index_sort.h"
#include "workbook.h"

namespace formulon {

namespace {

// `floor` raised to the highest priority a modelled rule of `sheet` holds.
std::int32_t cf_highest_priority(const Sheet& sheet, std::int32_t floor) noexcept {
  for (const cf::ConditionalFormat& format : sheet.conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      floor = std::max(floor, rule.priority);
    }
  }
  return floor;
}

}  // namespace

std::int64_t renumber_cf_priorities(Workbook& wb, std::size_t sheet_index, const std::vector<std::int64_t>& wanted,
                                    FunctionRef<std::int64_t(std::int64_t)> retained, std::int64_t headroom) {
  Sheet& sheet = wb.sheet(sheet_index);
  // A retained list that cannot be read holds no priority the edit can move, as `io::retained_cf_priority` reads it.
  const std::optional<std::vector<std::int64_t>> x14 = io::x14_cf_priorities(sheet.ext_lst_xml());
  std::vector<std::int64_t> tail;
  const bool has_tail = io::xlsb::retained_cf_priorities(wb, sheet_index, &tail);
  std::vector<std::int64_t> values = wanted;
  const std::vector<std::int64_t>* const lists[] = {x14.has_value() ? &*x14 : nullptr, has_tail ? &tail : nullptr};
  for (const std::vector<std::int64_t>* list : lists) {
    if (list != nullptr) {
      for (const std::int64_t priority : *list) {
        values.push_back(retained(priority));
      }
    }
  }
  std::vector<std::int64_t> ranks;
  // A loaded file can hold a priority below 1, which the retained lists do not take as a new number.
  if (std::any_of(values.begin(), values.end(), [headroom](std::int64_t value) {
        return value < 1 || value > std::numeric_limits<std::int32_t>::max() - headroom;
      })) {
    ranks = values;
    sort_by_index(ranks, std::less<std::int64_t>());
    ranks.erase(std::unique(ranks.begin(), ranks.end()), ranks.end());
  }
  const auto number = [&](std::int64_t priority) -> std::int64_t {
    return ranks.empty() ? priority : std::lower_bound(ranks.begin(), ranks.end(), priority) - ranks.begin() + 1;
  };
  const auto retained_number = [&](std::int64_t priority) { return number(retained(priority)); };
  if (x14.has_value()) {
    std::optional<std::string> xml = io::remap_x14_cf_priorities(sheet.ext_lst_xml(), retained_number);
    // Absent only when the list, read above, got no memory to be parsed again.
    if (xml.has_value() && *xml != sheet.ext_lst_xml()) {
      sheet.set_ext_lst_xml(std::move(*xml));
    }
  }
  if (has_tail) {
    [[maybe_unused]] const bool remapped = io::xlsb::remap_retained_cf_priorities(wb, sheet_index, retained_number);
    assert(remapped);
  }
  std::int64_t highest = 0;
  std::size_t next = 0;
  for (cf::ConditionalFormat& format : sheet.mutable_conditional_formats()) {
    for (cf::CFRule& rule : format.rules) {
      rule.priority = static_cast<std::int32_t>(number(wanted[next++]));
    }
  }
  for (const std::int64_t value : values) {
    highest = std::max(highest, number(value));
  }
  return highest;
}

std::int32_t cf_first_new_priority(Workbook& wb, std::size_t sheet_index, std::int64_t count) {
  std::int32_t highest = io::retained_cf_priority(wb, sheet_index);
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    highest = cf_highest_priority(wb.sheet(i), highest);
  }
  if (std::int64_t{highest} + count <= std::numeric_limits<std::int32_t>::max()) {
    return highest + 1;
  }
  std::vector<std::int64_t> own;
  for (const cf::ConditionalFormat& format : wb.sheet(sheet_index).conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      own.push_back(rule.priority);
    }
  }
  const auto unchanged = [](std::int64_t priority) { return priority; };
  const std::int64_t sheet_highest = renumber_cf_priorities(wb, sheet_index, own, unchanged, count);
  return static_cast<std::int32_t>(sheet_highest + 1);
}

}  // namespace formulon
