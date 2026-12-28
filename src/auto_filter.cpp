#include "auto_filter.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "sheet.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {

namespace {

Error invalid(std::string message) {
  return make_error(FormulonErrorCode::kAutoFilterInvalid, std::move(message));
}

bool in_grid_rect(const MergeRange& rect) {
  return well_formed(rect) && rect.last_row < a1::kMaxRows && rect.last_col < a1::kMaxCols;
}

}  // namespace

bool AutoFilter::has_criteria() const noexcept {
  for (const FilterColumn& col : columns) {
    if (col.kind != FilterKind::kNone) {
      return true;
    }
  }
  return false;
}

std::optional<MergeRange> parse_a1_rectangle(std::string_view text) noexcept {
  const std::size_t colon = text.find(':');
  MergeRange rect;
  if (!a1::parse_a1_ref(text.substr(0, colon), &rect.first_row, &rect.first_col)) {
    return std::nullopt;
  }
  if (colon == std::string_view::npos) {
    rect.last_row = rect.first_row;
    rect.last_col = rect.first_col;
  } else if (!a1::parse_a1_ref(text.substr(colon + 1U), &rect.last_row, &rect.last_col)) {
    return std::nullopt;
  }
  if (!well_formed(rect)) {
    return std::nullopt;
  }
  return rect;
}

bool append_a1_rectangle(std::string& out, const MergeRange& rect) {
  const auto append_cell = [&out](std::uint32_t row, std::uint32_t col) { return a1::append_a1(out, row, col); };
  if (!append_cell(rect.first_row, rect.first_col)) {
    return false;
  }
  if (rect.first_row == rect.last_row && rect.first_col == rect.last_col) {
    return true;
  }
  out += ':';
  return append_cell(rect.last_row, rect.last_col);
}

Expected<void, Error> validate_auto_filter(const AutoFilter& filter) {
  if (filter.is_opaque()) {
    return invalid("filter holds an unparsed fragment");
  }
  if (!in_grid_rect(filter.range)) {
    return invalid("filter.range is not an in-grid rectangle");
  }
  // Both file formats refuse a sort range or a sort key range outside the grid.
  if (filter.sort.has_value()) {
    if (!in_grid_rect(filter.sort->ref)) {
      return invalid("filter.sort_ref is not an in-grid rectangle");
    }
    for (const SortCondition& condition : filter.sort->conditions) {
      if (!in_grid_rect(condition.ref)) {
        return invalid("filter.conditions ref is not an in-grid rectangle");
      }
    }
  }
  const std::uint64_t width = static_cast<std::uint64_t>(filter.range.last_col) - filter.range.first_col + 1U;
  for (std::size_t i = 0; i < filter.columns.size(); ++i) {
    const FilterColumn& col = filter.columns[i];
    if (col.col_id >= width || (i > 0U && col.col_id <= filter.columns[i - 1U].col_id)) {
      return invalid("filter.columns must have ascending col_id values inside the range");
    }
    if (col.kind == FilterKind::kCustom && (col.custom.filters.empty() || col.custom.filters.size() > 2U)) {
      return invalid("filter.columns custom filter must hold one or two conditions");
    }
    for (const DateGroupItem& item : col.values.date_groups) {
      if (const char* field = date_group_fault(item); field != nullptr) {
        return invalid(std::string("filter.columns date_groups.") + field + " is out of range");
      }
    }
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> validate_auto_filter_entry(const AutoFilter& filter) {
  RETURN_IF_ERROR(validate_auto_filter(filter));
  for (const FilterColumn& col : filter.columns) {
    const ValueFilters& values = col.values;
    if (col.kind == FilterKind::kValues && !values.date_groups.empty() && !values.plain_date_groups &&
        std::find(values.values.begin(), values.values.end(), std::string()) != values.values.end()) {
      return invalid("filter.columns values must not hold an empty string beside date groups");
    }
  }
  return Expected<void, Error>::Ok();
}

const char* date_group_fault(const DateGroupItem& item) noexcept {
  const auto level = static_cast<std::size_t>(item.grouping);
  if (level > static_cast<std::size_t>(DateTimeGrouping::kSecond)) {
    return "grouping";
  }
  struct Bound {
    const char* name;
    std::int64_t value;
    std::int64_t min;
    std::int64_t max;
  };
  const std::array<Bound, 6> stated = {{{"year", item.year, 0, kMaxDateGroupYear},
                                        {"month", item.month, 1, 12},
                                        {"day", item.day, 1, 31},
                                        {"hour", item.hour, 0, 23},
                                        {"minute", item.minute, 0, 59},
                                        {"second", item.second, 0, 59}}};
  for (std::size_t i = 0; i <= level; ++i) {
    if (stated[i].value < stated[i].min || stated[i].value > stated[i].max) {
      return stated[i].name;
    }
  }
  return nullptr;
}

const char* make_date_group_item(std::int64_t grouping, const DateGroupFields& fields, DateGroupItem* out) noexcept {
  constexpr std::array<const char*, 6> kNames = {"year", "month", "day", "hour", "minute", "second"};
  constexpr std::int64_t kU16 = 65535;
  constexpr std::int64_t kU32 = 4294967295;
  constexpr std::array<std::int64_t, 6> kWidth = {kMaxDateGroupYear, kU16, kU32, kU16, kU16, kU16};
  if (grouping < 0 || grouping > static_cast<std::int64_t>(DateTimeGrouping::kSecond)) {
    return "grouping";
  }
  for (std::size_t i = 0; i < fields.size(); ++i) {
    if (fields[i] < 0 || fields[i] > kWidth[i]) {
      return kNames[i];
    }
  }
  out->year = static_cast<std::uint16_t>(fields[0]);
  out->month = static_cast<std::uint16_t>(fields[1]);
  out->day = static_cast<std::uint32_t>(fields[2]);
  out->hour = static_cast<std::uint16_t>(fields[3]);
  out->minute = static_cast<std::uint16_t>(fields[4]);
  out->second = static_cast<std::uint16_t>(fields[5]);
  out->grouping = static_cast<DateTimeGrouping>(grouping);
  return date_group_fault(*out);
}

bool custom_filter_entry_literal(FilterOperator op, std::string_view val) noexcept {
  return op != FilterOperator::kEqual && val.find_first_of("*?") == std::string_view::npos;
}

bool custom_filter_xlsx_literal(FilterOperator op, std::string_view val) noexcept {
  return op != FilterOperator::kNotEqual && custom_filter_entry_literal(op, val);
}

bool filter_operator_holds(FilterOperator op, int cmp) noexcept {
  switch (op) {
    case FilterOperator::kLessThan:
      return cmp < 0;
    case FilterOperator::kLessThanOrEqual:
      return cmp <= 0;
    case FilterOperator::kGreaterThanOrEqual:
      return cmp >= 0;
    case FilterOperator::kGreaterThan:
      return cmp > 0;
    case FilterOperator::kEqual:
      return cmp == 0;
    case FilterOperator::kNotEqual:
      return cmp != 0;
  }
  return false;
}

bool sheet_has_filter_criteria(const Workbook* wb, const Sheet& sheet) noexcept {
  if (const AutoFilter* own = sheet.auto_filter(); own != nullptr && own->has_criteria()) {
    return true;
  }
  if (wb == nullptr) {
    return false;
  }
  for (const TableMetadata& table : wb->tables()) {
    const AutoFilter* f = table.auto_filter_xml.get();
    if (f == nullptr || !f->has_criteria() || table.sheet_index >= wb->sheet_count()) {
      continue;
    }
    if (&wb->sheet(table.sheet_index) == &sheet) {
      return true;
    }
  }
  return false;
}

}  // namespace formulon
