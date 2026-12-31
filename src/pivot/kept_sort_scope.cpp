#include "pivot/kept_sort_scope.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "utils/a1_ref.h"

namespace formulon::pivot {
namespace {

constexpr std::string_view kSortScopeOpen = "<autoSortScope";
constexpr std::string_view kSortScopeClose = "</autoSortScope>";

// Excel's scope of a sort by one item, around its data field, field and item numbers.
constexpr std::string_view kItemSortText[] = {
    "<autoSortScope><pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><references count=\"2\">"
    "<reference field=\"4294967294\" count=\"1\" selected=\"0\"><x v=\"",
    "\"/></reference><reference field=\"", "\" count=\"1\" selected=\"0\"><x v=\"",
    "\"/></reference></references></pivotArea></autoSortScope>"};

std::string item_sort_text(const ItemSort& sort) {
  std::string out(kItemSortText[0]);
  out.append(std::to_string(sort.data_field)).append(kItemSortText[1]);
  out.append(std::to_string(sort.field)).append(kItemSortText[2]);
  out.append(std::to_string(sort.item)).append(kItemSortText[3]);
  return out;
}

}  // namespace

std::optional<ItemSort> kept_item_sort(const PivotField& field) {
  if (field.sort.manual || !field.sort.by_field.empty()) {
    return std::nullopt;
  }
  const std::string_view xml = field.raw_children_xml;
  std::size_t pos = xml.find(kItemSortText[0]);
  if (pos == std::string_view::npos) {
    return std::nullopt;
  }
  ItemSort sort;
  std::uint32_t* const numbers[] = {&sort.data_field, &sort.field, &sort.item};
  for (std::size_t i = 0; i < 3U; ++i) {
    pos += kItemSortText[i].size();
    const std::string_view next = kItemSortText[i + 1U];
    if (!a1::parse_uint(xml, &pos, numbers[i]) || xml.substr(pos, next.size()) != next) {
      return std::nullopt;
    }
  }
  return sort;
}

void set_kept_item_sort_field(PivotField& field, std::uint32_t index) {
  const std::optional<ItemSort> sort = kept_item_sort(field);
  if (!sort.has_value() || sort->field == index) {
    return;
  }
  const std::string old = item_sort_text(*sort);
  if (const std::size_t at = field.raw_children_xml.find(old); at != std::string::npos) {
    field.raw_children_xml.replace(at, old.size(), item_sort_text(ItemSort{sort->data_field, index, sort->item}));
  }
}

void erase_kept_sort_scope(PivotField& field) {
  const std::size_t scope = field.raw_children_xml.find(kSortScopeOpen);
  const std::size_t scope_end = field.raw_children_xml.find(kSortScopeClose, scope);
  if (scope != std::string::npos && scope_end != std::string::npos) {
    field.raw_children_xml.erase(scope, scope_end + kSortScopeClose.size() - scope);
  }
}

bool remap_kept_sort_scope(PivotField& field, const std::vector<std::size_t>& new_index, std::size_t gone) {
  constexpr std::string_view kValuesReference = "field=\"4294967294\"";
  constexpr std::string_view kIndexOpen = " v=\"";
  std::string& xml = field.raw_children_xml;
  const std::size_t scope = xml.find(kSortScopeOpen);
  const std::size_t reference = xml.find(kValuesReference, scope);
  const std::size_t open = xml.find(kIndexOpen, reference);
  const std::size_t begin = open == std::string::npos ? open : open + kIndexOpen.size();
  const std::size_t end = xml.find('"', begin);
  if (scope == std::string::npos || reference == std::string::npos || end == std::string::npos ||
      end > xml.find(kSortScopeClose, scope)) {
    return false;
  }
  for (std::size_t i = 0; i < new_index.size(); ++i) {
    if (std::string_view(xml).substr(begin, end - begin) == std::to_string(i)) {
      if (new_index[i] == gone) {
        return true;
      }
      xml.replace(begin, end - begin, std::to_string(new_index[i]));
      return false;
    }
  }
  return false;
}

void end_value_sort(PivotField& field) {
  field.sort = SortSpec{};
  field.sort.manual = true;
  erase_kept_sort_scope(field);
}

void end_item_sorts_by(PivotTable& table, std::size_t field_index) {
  for (PivotField& field : table.mutable_fields()) {
    if (const std::optional<ItemSort> sort = kept_item_sort(field); sort.has_value() && sort->field == field_index) {
      end_value_sort(field);
    }
  }
}

}  // namespace formulon::pivot
