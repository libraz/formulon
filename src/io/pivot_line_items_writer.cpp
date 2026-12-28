//
// `<rowItems>` / `<colItems>` serialization: each line's `t`, `r`, `i` in that
// order, each omitted at its default, and `<x>` with `v` omitted at 0, as
// Excel writes them.
//
// @size-budget: 12 KB

#include "io/pivot_line_items_writer.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/pivot_attr_names.h"
#include "io/pivot_items_binding.h"
#include "io/xml_utils.h"
#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_types.h"
#include "pivot/value_order.h"
#include "value.h"

namespace formulon::io {
namespace {

using PositionMap = std::map<pivot::ItemIdentity, std::uint32_t, pivot::ItemIdentityLess>;

static_assert(static_cast<std::size_t>(pivot::PivotLineType::kVarP) -
                      static_cast<std::size_t>(pivot::PivotLineType::kSum) + 1U ==
                  kPivotSubtotalNames.size(),
              "the custom subtotal line types follow kPivotSubtotalNames");

/// The `ST_ItemType` token of a line; empty for `data`, which writes no `t`.
std::string_view LineTypeToken(pivot::PivotLineType type) {
  switch (type) {
    case pivot::PivotLineType::kData:
      return {};
    case pivot::PivotLineType::kDefault:
      return "default";
    case pivot::PivotLineType::kGrand:
      return "grand";
    case pivot::PivotLineType::kBlank:
      return "blank";
    default:
      return kPivotSubtotalNames[static_cast<std::size_t>(type) - static_cast<std::size_t>(pivot::PivotLineType::kSum)]
          .item;
  }
}

/// True for a marker `AppendPivotField` writes after every item: a subtotal or `grand`.
bool ClosesItemList(std::string_view type) {
  if (type == "default" || type == "grand") {
    return true;
  }
  return std::any_of(kPivotSubtotalNames.begin(), kPivotSubtotalNames.end(),
                     [type](const PivotSubtotalName& name) { return name.item == type; });
}

/// True for an item a refresh kept although the source no longer holds it (`m="1"`).
bool IsMissingItem(const pivot::PivotCache& cache, std::uint32_t field_index, const pivot::PivotItem& item) {
  if (!item.has_cache_index || field_index >= cache.fields().size()) {
    return false;
  }
  const pivot::PivotCacheField& cache_field = cache.fields()[field_index];
  return !pivot::has_group_items(cache_field) && pivot::flag_at(cache_field.shared_item_is_missing, item.cache_index);
}

/// Position of each identified item in the field's written `<items>`. Two
/// items one identity cannot tell apart get no position, so a line naming
/// either cannot be encoded. A missing item whose identity a live item holds
/// yields to it, unless a showAll field draws both, which leaves the identity
/// without a position; any other missing item keeps its position, since a
/// showAll field draws it.
PositionMap BuildPositions(const pivot::PivotTable& table, const pivot::PivotCache& cache,
                           const PivotCacheWritePlan* plan, std::uint32_t field_index) {
  const pivot::PivotField& field = table.fields()[field_index];
  const PivotCacheFieldWritePlan* fp = field_write_plan(plan, field_index);
  const bool derived = fp != nullptr && fp->derived;
  std::vector<bool> by_position;
  const std::vector<pivot::PivotItem> items = detail::BoundItems(field, fp, &by_position);
  PositionMap positions;
  std::vector<pivot::ItemIdentity> ambiguous;
  std::vector<std::pair<pivot::ItemIdentity, std::uint32_t>> missing;
  for (std::size_t i = 0; i < items.size(); ++i) {
    // `blank` markers anchored at or before the item are written ahead of it.
    std::size_t markers = 0;
    for (const pivot::PivotMarkerItem& marker : field.marker_items) {
      markers += !ClosesItemList(marker.type) && std::min(marker.after_items, items.size()) <= i ? 1U : 0U;
    }
    const pivot::PivotItem& item = items[i];
    std::optional<pivot::ItemIdentity> identity;
    if (!derived) {
      identity = pivot::pivot_item_identity(cache, field_index, item);
      if (identity.has_value() && IsMissingItem(cache, field_index, item)) {
        missing.emplace_back(*identity, static_cast<std::uint32_t>(i + markers));
        continue;
      }
    } else if (!by_position[i] && item.cache_index < fp->items.size()) {
      const Value& value = fp->items[item.cache_index];
      identity = pivot::ItemIdentity{value, value.is_number() && pivot::flag_at(fp->item_is_date, item.cache_index)};
    }
    if (identity.has_value() && !positions.emplace(*identity, static_cast<std::uint32_t>(i + markers)).second) {
      ambiguous.push_back(*identity);
    }
  }
  // A live identity, ambiguous ones included, outranks a missing item's.
  PositionMap kept_missing;
  for (const auto& [identity, position] : missing) {
    if (positions.count(identity) != 0U) {
      if (field.show_all) {
        ambiguous.push_back(identity);
      }
    } else if (!kept_missing.emplace(identity, position).second) {
      ambiguous.push_back(identity);
    }
  }
  for (const pivot::ItemIdentity& identity : ambiguous) {
    positions.erase(identity);
    kept_missing.erase(identity);
  }
  positions.insert(kept_missing.begin(), kept_missing.end());
  return positions;
}

/// Appends one `<rowItems>` / `<colItems>` element; false when an item has no position.
bool AppendLines(std::string& out, std::string_view tag, const std::vector<pivot::PivotLine>& lines,
                 const pivot::PivotTable& table, const pivot::PivotCache& cache, const PivotCacheWritePlan* plan,
                 std::vector<std::optional<PositionMap>>& positions) {
  out.push_back('<');
  append_xml_open_counted(out, tag, lines.size());
  for (const pivot::PivotLine& line : lines) {
    out.append("<i");
    if (const std::string_view token = LineTypeToken(line.type); !token.empty()) {
      append_xml_attr(out, "t", token);
    }
    append_xml_attr_uint_if(out, "r", line.r, 0U);
    append_xml_attr_uint_if(out, "i", line.i, 0U);
    if (line.xs.empty()) {
      out.append("/>");
      continue;
    }
    out.push_back('>');
    for (const pivot::PivotLineX& x : line.xs) {
      std::uint32_t v = 0;
      if (x.values_level) {
        v = x.data_index;
      } else if (x.node != nullptr) {
        if (x.field_index >= table.fields().size() || !x.node->identity.has_value()) {
          return false;
        }
        std::optional<PositionMap>& field_positions = positions[x.field_index];
        if (!field_positions.has_value()) {
          field_positions = BuildPositions(table, cache, plan, x.field_index);
        }
        const auto it = field_positions->find(pivot::ItemIdentity{*x.node->identity, x.node->identity_is_date});
        if (it == field_positions->end()) {
          return false;
        }
        v = it->second;
      }
      out.append("<x");
      append_xml_attr_uint_if(out, "v", v, 0U);
      out.append("/>");
    }
    out.append("</i>");
  }
  out.append("</");
  out.append(tag);
  out.push_back('>');
  return true;
}

}  // namespace

std::optional<PivotItemsXml> write_pivot_line_items(const pivot::PivotTable& table, const pivot::PivotCache& cache,
                                                    const PivotCacheWritePlan* plan,
                                                    const pivot::PivotLineItems& lines) {
  if (lines.row_refusal.has_value() || lines.col_refusal.has_value()) {
    return std::nullopt;
  }
  std::vector<std::optional<PositionMap>> positions(table.fields().size());
  PivotItemsXml xml;
  if (!AppendLines(xml.row_items, "rowItems", lines.rows, table, cache, plan, positions) ||
      !AppendLines(xml.col_items, "colItems", lines.cols, table, cache, plan, positions)) {
    return std::nullopt;
  }
  return xml;
}

}  // namespace formulon::io
