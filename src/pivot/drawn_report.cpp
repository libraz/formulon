#include "pivot/drawn_report.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <map>
#include <optional>
#include <pugixml.hpp>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_errors.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/value_order.h"
#include "sheet.h"
#include "utils/status_macros.h"
#include "utils/xsd_int.h"
#include "value.h"

namespace formulon::pivot {
namespace {

/// One line of an axis as drawn: a leaf (its item path, the Values level left out), a grand-total line,
/// or a line the lookups do not read (subtotal, blank).
struct DrawnLine {
  enum class Kind : std::uint8_t { kLeaf, kGrand, kOther };
  Kind kind = Kind::kOther;
  std::vector<std::uint32_t> path;
  std::uint32_t data_field = 0;
};

/// An unsigned attribute of a line item; 0 when absent or not an unsigned integer.
std::uint32_t attr_u32(const pugi::xml_node& node, const char* name) {
  std::uint32_t value = 0U;
  return parse_xsd_nonneg_int(node.attribute(name).value(), &value) ? value : 0U;
}

/// The axis levels in order, `kValuesFieldPosition` standing for the Values pseudo-field.
std::vector<std::int64_t> axis_levels(const std::vector<std::uint32_t>& order, std::optional<std::size_t> values) {
  std::vector<std::int64_t> levels;
  for (std::size_t i = 0; i <= order.size(); ++i) {
    if (values.has_value() && *values == i) {
      levels.push_back(kValuesFieldPosition);
    }
    if (i < order.size()) {
      levels.push_back(order[i]);
    }
  }
  return levels;
}

/// The lines of a `<rowItems>` / `<colItems>` block. A data line lists the members of every level from
/// `r`, the levels before it repeated from the line above; an axis with no level draws one empty line.
Expected<std::vector<DrawnLine>, Error> read_lines(std::string_view xml, const std::vector<std::int64_t>& levels) {
  std::vector<DrawnLine> lines;
  if (xml.empty()) {
    if (!levels.empty()) {
      return invalid("An axis with fields has no line items in the drawn report");
    }
    lines.push_back(DrawnLine{DrawnLine::Kind::kLeaf, {}, 0U});
    return lines;
  }
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    return invalid("The drawn report's line items do not parse");
  }
  std::vector<std::uint32_t> members;
  for (const pugi::xml_node line : doc.first_child().children("i")) {
    const std::uint32_t repeated = attr_u32(line, "r");
    if (repeated > members.size()) {
      return invalid("A drawn report line repeats more members than the line above has");
    }
    members.resize(repeated);
    for (const pugi::xml_node x : line.children("x")) {
      members.push_back(attr_u32(x, "v"));
    }
    const std::string_view type = line.attribute("t").as_string("data");
    DrawnLine out;
    out.data_field = attr_u32(line, "i");
    if (type == "grand") {
      out.kind = DrawnLine::Kind::kGrand;
    } else if (type == "data" && members.size() == levels.size()) {
      out.kind = DrawnLine::Kind::kLeaf;
      for (std::size_t level = 0; level < levels.size(); ++level) {
        if (levels[level] != kValuesFieldPosition) {
          out.path.push_back(members[level]);
        }
      }
    }
    lines.push_back(std::move(out));
  }
  return lines;
}

/// Inserts `path` under `roots` and returns its leaf index, leaves numbered in document order as lines
/// first reach them. `leaves` holds the paths already numbered, `last` the path numbered most recently.
Expected<std::size_t, Error> place_leaf(const PivotTable& table, const PivotCache& cache,
                                        const std::vector<std::uint32_t>& order, const std::vector<std::uint32_t>& path,
                                        std::vector<AxisHierarchyNode>& roots,
                                        std::map<std::vector<std::uint32_t>, std::size_t>& leaves,
                                        std::vector<std::uint32_t>& last, std::deque<std::string>& text_storage) {
  if (const auto found = leaves.find(path); found != leaves.end()) {
    return found->second;
  }
  std::vector<AxisHierarchyNode>* level = &roots;
  for (std::size_t depth = 0; depth < path.size(); ++depth) {
    const std::uint32_t field_index = order[depth];
    if (field_index >= table.fields().size() || field_index >= cache.fields().size()) {
      return invalid("A drawn report line names an item its field does not have");
    }
    const std::vector<PivotItem>& items = table.fields()[field_index].items;
    if (path[depth] >= items.size()) {
      return invalid("A drawn report line names an item its field does not have");
    }
    const PivotItem& item = items[path[depth]];
    std::string label = item_has_caption(item) ? item.caption : pivot_item_label(cache, field_index, item);
    AxisHierarchyNode* node = nullptr;
    // Lines arrive in document order, so a prefix the previous leaf shares is the last node at this depth.
    if (!level->empty() && !leaves.empty() &&
        std::equal(path.begin(), path.begin() + static_cast<std::ptrdiff_t>(depth + 1U), last.begin())) {
      node = &level->back();
    }
    if (node == nullptr) {
      AxisHierarchyNode added;
      added.label = std::move(label);
      if (const std::optional<ItemIdentity> identity = pivot_item_identity(cache, field_index, item)) {
        const Value& value = identity->value;
        added.identity = value.is_text() ? intern_text(text_storage, value.as_text()) : value;
        added.identity_is_date = identity->is_date;
      }
      added.identity_is_group_item = has_group_items(cache.fields()[field_index]);
      level->push_back(std::move(added));
      node = &level->back();
    }
    level = &node->children;
  }
  last = path;
  const std::size_t index = leaves.size();
  leaves.emplace(path, index);
  return index;
}

/// A drawn cell's value, its text copied into the result's storage.
Value drawn_value(const Sheet& sheet, std::uint32_t row, std::uint32_t col, std::deque<std::string>& text_storage) {
  const Value value = sheet.resolve_cell_value(row, col);
  return value.is_text() ? intern_text(text_storage, value.as_text()) : value;
}

/// Grows `slots` so `slots[index][data_field]` exists and stores `value` there.
void put(std::vector<std::vector<Value>>& slots, std::size_t index, std::size_t data_fields, Value value,
         std::uint32_t data_field) {
  if (slots.size() <= index) {
    slots.resize(index + 1U, std::vector<Value>(data_fields, Value::blank()));
  }
  slots[index][data_field] = value;
}

}  // namespace

bool report_kept_as_drawn(const PivotCache& cache) {
  return (!cache.save_data() && cache.records().empty()) || cache_refuses_relayout(cache);
}

Expected<PivotResult, Error> drawn_result(const PivotTable& table, const PivotCache& cache, const Sheet& sheet) {
  const std::size_t data_fields = table.data_fields().size();
  const std::vector<std::int64_t> row_levels = axis_levels(table.row_field_order(), table.row_values_position());
  const std::vector<std::int64_t> col_levels = axis_levels(table.col_field_order(), table.col_values_position());
  ASSIGN_OR_RETURN(std::vector<DrawnLine> row_lines, read_lines(table.raw_passthrough_after_row_fields(), row_levels));
  ASSIGN_OR_RETURN(std::vector<DrawnLine> col_lines, read_lines(table.raw_col_items(), col_levels));
  if (data_fields == 0U || !table.location_first_data_row().has_value() ||
      !table.location_first_data_col().has_value()) {
    return invalid("The drawn report has no data area");
  }
  const bool rows_fielded = !table.row_field_order().empty();
  const bool cols_fielded = !table.col_field_order().empty();

  PivotResult result;
  std::map<std::vector<std::uint32_t>, std::size_t> row_leaves;
  std::map<std::vector<std::uint32_t>, std::size_t> col_leaves;
  std::vector<std::uint32_t> last_row;
  std::vector<std::uint32_t> last_col;
  std::vector<std::size_t> row_index(row_lines.size());
  std::vector<std::size_t> col_index(col_lines.size());
  for (std::size_t i = 0; i < row_lines.size(); ++i) {
    if (row_lines[i].kind == DrawnLine::Kind::kLeaf) {
      ASSIGN_OR_RETURN(row_index[i], place_leaf(table, cache, table.row_field_order(), row_lines[i].path, result.rows,
                                                row_leaves, last_row, result.text_storage));
    }
  }
  for (std::size_t i = 0; i < col_lines.size(); ++i) {
    if (col_lines[i].kind == DrawnLine::Kind::kLeaf) {
      ASSIGN_OR_RETURN(col_index[i], place_leaf(table, cache, table.col_field_order(), col_lines[i].path, result.cols,
                                                col_leaves, last_col, result.text_storage));
    }
  }
  result.values.assign(rows_fielded ? row_leaves.size() : 1U,
                       std::vector<std::vector<Value>>(cols_fielded ? col_leaves.size() : 1U,
                                                       std::vector<Value>(data_fields, Value::blank())));
  result.grand_totals.assign(data_fields, Value::blank());

  const std::uint32_t top = table.anchor_row() + *table.location_first_data_row();
  const std::uint32_t left = table.anchor_col() + *table.location_first_data_col();
  for (std::size_t r = 0; r < row_lines.size(); ++r) {
    const DrawnLine& row = row_lines[r];
    for (std::size_t c = 0; c < col_lines.size(); ++c) {
      const DrawnLine& col = col_lines[c];
      if (row.kind == DrawnLine::Kind::kOther || col.kind == DrawnLine::Kind::kOther) {
        continue;
      }
      const std::uint32_t data_field = table.col_values_position().has_value() ? col.data_field : row.data_field;
      if (data_field >= data_fields) {
        return invalid("A drawn report line names a data field the table does not have");
      }
      const Value value = drawn_value(sheet, top + static_cast<std::uint32_t>(r), left + static_cast<std::uint32_t>(c),
                                      result.text_storage);
      // A line of an axis without fields spans that whole axis, so it is both its leaf and its total.
      const bool row_total = row.kind == DrawnLine::Kind::kGrand || !rows_fielded;
      const bool col_total = col.kind == DrawnLine::Kind::kGrand || !cols_fielded;
      if (row.kind == DrawnLine::Kind::kLeaf && col.kind == DrawnLine::Kind::kLeaf) {
        result.values[rows_fielded ? row_index[r] : 0U][cols_fielded ? col_index[c] : 0U][data_field] = value;
      }
      if (row_total && col_total) {
        result.grand_totals[data_field] = value;
      } else if (row_total) {
        put(result.col_leaf_totals, col_index[c], data_fields, value, data_field);
      } else if (col_total) {
        put(result.row_leaf_totals, row_index[r], data_fields, value, data_field);
      }
    }
  }
  return result;
}

}  // namespace formulon::pivot
