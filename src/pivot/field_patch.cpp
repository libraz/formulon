#include "pivot/field_patch.h"

#include <cstddef>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/collation.h"
#include "pivot/field_lookup.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_errors.h"
#include "pivot/pivot_index.h"
#include "utils/status_macros.h"
#include "utils/utf8_length.h"
#include "workbook.h"

namespace formulon::pivot {
namespace {

Expected<void, Error> ok() {
  return Expected<void, Error>::Ok();
}

constexpr std::string_view kSortScopeOpen = "<autoSortScope";
constexpr std::string_view kSortScopeClose = "</autoSortScope>";

// Removes the sort scope `field` keeps as read.
void erase_kept_sort_scope(PivotField& field) {
  const std::size_t scope = field.raw_children_xml.find(kSortScopeOpen);
  const std::size_t scope_end = field.raw_children_xml.find(kSortScopeClose, scope);
  if (scope != std::string::npos && scope_end != std::string::npos) {
    field.raw_children_xml.erase(scope, scope_end + kSortScopeClose.size() - scope);
  }
}

// Points the sort scope `field` keeps as read at `new_index` of the data field it names; true when that is `gone`.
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

// Puts `field`, sorted by a data field nothing names any more, in manual order.
void end_value_sort(PivotField& field) {
  field.sort = SortSpec{};
  field.sort.manual = true;
  erase_kept_sort_scope(field);
}

// True when `a` and `b` are one item under the profile's pivot collation.
bool same_label(const Workbook& wb, std::string_view a, std::string_view b) {
  return eval::collate(a, b, wb.excel_profile(), eval::CollationStrength::kDynamic) == 0;
}

constexpr std::size_t kNoField = static_cast<std::size_t>(-1);

// The first field other than `skip` whose source or custom name is `name`.
std::optional<std::size_t> field_named(const Workbook& wb, const PivotTable& table, std::string_view name,
                                       std::size_t skip) {
  const auto taken = [&](const std::string& existing) { return !existing.empty() && same_label(wb, name, existing); };
  for (std::size_t i = 0; i < table.fields().size(); ++i) {
    if (i != skip && (taken(table.fields()[i].source_name) || taken(table.fields()[i].custom_name))) {
      return i;
    }
  }
  return std::nullopt;
}

// The label `item` takes from its value alone: its own name, else the bound cache value's text.
std::string value_label(const Workbook& wb, const PivotTable& table, std::size_t field_index, const PivotItem& item) {
  if (const PivotCache* cache = wb.find_pivot_cache(table.pivot_cache_id()); cache != nullptr) {
    return pivot_item_label(*cache, field_index, item);
  }
  return item.name;
}

// True when `caption` is the one `item` already holds, which a patch leaves as it is.
bool holds_caption(const PivotItem& item, std::string_view caption) {
  return item_has_caption(item) && item.caption == caption;
}

// True when a caption equal to the item's own label removes the caption instead.
bool caption_clears(const Workbook& wb, const PivotTable& table, std::size_t field_index, const PivotItem& item,
                    std::string_view caption) {
  return same_label(wb, caption, value_label(wb, table, field_index, item));
}

// The label `item` shows: its caption (an empty one included), else its own label.
std::string shown_label(const Workbook& wb, const PivotTable& table, std::size_t field_index, const PivotItem& item) {
  return item_has_caption(item) ? item.caption : value_label(wb, table, field_index, item);
}

}  // namespace

bool field_show_detail(const PivotField& field) noexcept {
  for (const PivotItem& item : field.items) {
    if (!item.show_detail) {
      return false;
    }
  }
  for (const PivotMarkerItem& marker : field.marker_items) {
    if (marker.type == "default" && !marker.show_detail) {
      return false;
    }
  }
  return true;
}

Expected<void, Error> check_field_patch(const Workbook& wb, const PivotTable& table, std::size_t field_index,
                                        const PivotFieldPatch& patch) {
  if (field_index >= table.fields().size()) {
    return invalid("field_index is out of range");
  }
  const PivotField& field = table.fields()[field_index];
  if (patch.custom_name.has_value() && !patch.custom_name->empty() && *patch.custom_name != field.custom_name) {
    const std::string& name = *patch.custom_name;
    if (utf16_units_in(name) > kMaxPivotNameUnits) {
      return invalid("patch.custom_name is longer than 255 UTF-16 code units");
    }
    if (const std::optional<std::size_t> other = field_named(wb, table, name, field_index)) {
      return name_taken("patch.custom_name matches another field", "field_index=" + std::to_string(*other));
    }
    for (std::size_t i = 0; i < table.data_fields().size(); ++i) {
      if (!table.data_fields()[i].name.empty() && same_label(wb, name, table.data_fields()[i].name)) {
        return name_taken("patch.custom_name matches a data field", "data_field_index=" + std::to_string(i));
      }
    }
  }
  const bool manual = patch.sort_order.has_value() ? *patch.sort_order == FieldSortOrder::kManual : field.sort.manual;
  const std::string& by_field = patch.sort_by_field.has_value() ? *patch.sort_by_field : field.sort.by_field;
  if (manual && !by_field.empty()) {
    return invalid("patch.sort_by_field must be empty for a manual order");
  }
  if (patch.sort_by_field.has_value() && !by_field.empty() && !find_value_sort_data_field(table, by_field)) {
    return make_error(FormulonErrorCode::kNotFound, "patch.sort_by_field names no data field of the pivot",
                      "sort_by_field=\"" + by_field + "\"");
  }
  return ok();
}

Expected<void, Error> check_data_field_name(const Workbook& wb, const PivotTable& table, std::string_view name,
                                            std::size_t self) {
  if (self < table.data_fields().size() && name == table.data_fields()[self].name) {
    return ok();
  }
  if (utf16_units_in(name) > kMaxPivotNameUnits) {
    return invalid("spec.name is longer than 255 UTF-16 code units");
  }
  for (std::size_t i = 0; i < table.data_fields().size(); ++i) {
    if (i != self && same_label(wb, name, table.data_fields()[i].name)) {
      return name_taken("data field name matches another data field", "data_field_index=" + std::to_string(i));
    }
  }
  if (const std::optional<std::size_t> other = field_named(wb, table, name, kNoField)) {
    return name_taken("data field name matches a field", "field_index=" + std::to_string(*other));
  }
  return ok();
}

std::vector<std::optional<std::size_t>> value_sort_data_fields(const PivotTable& table) {
  std::vector<std::optional<std::size_t>> sorted;
  sorted.reserve(table.fields().size());
  for (const PivotField& field : table.fields()) {
    const std::string& name = field.sort.by_field;
    sorted.push_back(name.empty() ? std::nullopt : find_value_sort_data_field(table, name));
  }
  return sorted;
}

void respell_value_sorts(PivotTable& table, const std::vector<std::optional<std::size_t>>& sorted) {
  for (std::size_t i = 0; i < sorted.size() && i < table.fields().size(); ++i) {
    if (!sorted[i].has_value() || *sorted[i] >= table.data_fields().size() ||
        find_value_sort_data_field(table, table.fields()[i].sort.by_field) == sorted[i]) {
      continue;
    }
    // A data field without a caption is named by its source field.
    const PivotDataField& data_field = table.data_fields()[*sorted[i]];
    const std::string& name =
        data_field.name.empty() ? table.fields()[data_field.field_index].source_name : data_field.name;
    if (find_value_sort_data_field(table, name) == sorted[i]) {
      table.mutable_fields()[i].sort.by_field = name;
    } else {
      end_value_sort(table.mutable_fields()[i]);
    }
  }
}

void drop_value_sorts(PivotTable& table, const std::vector<std::size_t>& new_index, std::size_t gone) {
  const std::vector<std::optional<std::size_t>> sorted = value_sort_data_fields(table);
  for (std::size_t i = 0; i < sorted.size(); ++i) {
    PivotField& field = table.mutable_fields()[i];
    const bool sort_gone = sorted[i].has_value() && *sorted[i] < new_index.size() && new_index[*sorted[i]] == gone;
    if (remap_kept_sort_scope(field, new_index, gone) || sort_gone) {
      end_value_sort(field);
    }
  }
}

Expected<void, Error> apply_field_patch(const Workbook& wb, PivotTable& table, std::size_t field_index,
                                        const PivotFieldPatch& patch) {
  RETURN_IF_ERROR(check_field_patch(wb, table, field_index, patch));
  PivotField& field = table.mutable_fields()[field_index];
  if (patch.number_format.has_value()) {
    field.number_format = *patch.number_format;
  }
  const std::optional<bool> PivotFieldPatch::*const flag_keys[] = {
      &PivotFieldPatch::default_subtotal, &PivotFieldPatch::insert_blank_row, &PivotFieldPatch::fill_down_labels,
      &PivotFieldPatch::show_all, &PivotFieldPatch::subtotal_top};
  bool PivotField::*const flag_fields[] = {&PivotField::default_subtotal, &PivotField::insert_blank_row,
                                           &PivotField::fill_down_labels, &PivotField::show_all,
                                           &PivotField::subtotal_top};
  for (std::size_t i = 0; i < std::size(flag_keys); ++i) {
    if (const std::optional<bool>& v = patch.*flag_keys[i]; v.has_value()) {
      field.*flag_fields[i] = *v;
    }
  }
  if (patch.sort_order.has_value()) {
    field.sort.manual = *patch.sort_order == FieldSortOrder::kManual;
    // Manual keeps the ascending form the OOXML reader yields for it.
    field.sort.ascending = *patch.sort_order != FieldSortOrder::kDescending;
  }
  if (patch.sort_by_field.has_value()) {
    field.sort.by_field = *patch.sort_by_field;
  }
  if (patch.sort_order.has_value() || patch.sort_by_field.has_value()) {
    field.sort.stated = true;
    // The sort replaces a scope kept as read in a shape the model does not hold.
    erase_kept_sort_scope(field);
  }
  if (patch.show_detail.has_value()) {
    for (PivotItem& item : field.items) {
      item.show_detail = *patch.show_detail;
    }
    for (PivotMarkerItem& marker : field.marker_items) {
      if (marker.type == "default") {
        marker.show_detail = *patch.show_detail;
      }
    }
  }
  if (patch.custom_name.has_value()) {
    const std::vector<std::optional<std::size_t>> sorted = value_sort_data_fields(table);
    field.custom_name = *patch.custom_name;
    respell_value_sorts(table, sorted);
  }
  return ok();
}

Expected<void, Error> check_item_patch(const Workbook& wb, const PivotTable& table, std::size_t field_index,
                                       std::size_t item_index, const PivotItemPatch& patch) {
  if (field_index >= table.fields().size()) {
    return invalid("field_index is out of range");
  }
  const PivotField& field = table.fields()[field_index];
  if (item_index >= field.items.size()) {
    return invalid("item_index is out of range");
  }
  if (patch.clear_caption || !patch.caption.has_value()) {
    return ok();
  }
  const std::string& caption = *patch.caption;
  if (holds_caption(field.items[item_index], caption)) {
    return ok();
  }
  if (utf16_units_in(caption) > kMaxPivotNameUnits) {
    return invalid("patch.caption is longer than 255 UTF-16 code units");
  }
  if (caption_clears(wb, table, field_index, field.items[item_index], caption)) {
    return ok();
  }
  for (std::size_t i = 0; i < field.items.size(); ++i) {
    const PivotItem& other = field.items[i];
    if (i != item_index && same_label(wb, caption, shown_label(wb, table, field_index, other))) {
      return name_taken("patch.caption matches another item of the field", "item_index=" + std::to_string(i));
    }
  }
  return ok();
}

Expected<void, Error> apply_item_patch(const Workbook& wb, PivotTable& table, std::size_t field_index,
                                       std::size_t item_index, const PivotItemPatch& patch) {
  RETURN_IF_ERROR(check_item_patch(wb, table, field_index, item_index, patch));
  PivotItem& item = table.mutable_fields()[field_index].items[item_index];
  if (patch.visible.has_value()) {
    item.visible = *patch.visible;
  }
  if (patch.show_detail.has_value()) {
    item.show_detail = *patch.show_detail;
  }
  if (patch.clear_caption) {
    item.caption.clear();
    item.blank_caption = false;
  } else if (patch.caption.has_value() && !holds_caption(item, *patch.caption)) {
    const bool clears = caption_clears(wb, table, field_index, item, *patch.caption);
    item.caption = clears ? std::string() : *patch.caption;
    item.blank_caption = !clears && patch.caption->empty();
  }
  return ok();
}

}  // namespace formulon::pivot
