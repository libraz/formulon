//
// Partial updates of one PivotTable field or field item.
//
// Every key of a patch is checked against the table before any is written, so
// a refused patch leaves the field as it was; the caller re-projects the
// report once afterwards. Unset keys leave the field alone and an all-unset
// patch changes nothing. Name and caption collisions use the pivot collation
// of the workbook profile, as the evaluator merges items.

#ifndef FORMULON_PIVOT_FIELD_PATCH_H_
#define FORMULON_PIVOT_FIELD_PATCH_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
class Workbook;
}  // namespace formulon

namespace formulon::pivot {

/// Longest field custom name, item caption or data field name Excel accepts, in UTF-16 code units.
// @limit: excel
inline constexpr std::uint32_t kMaxPivotNameUnits = 255U;

/// Item order a field patch sets; kManual keeps `PivotField::items` order and takes no by-field.
enum class FieldSortOrder : std::uint8_t { kManual = 0, kAscending = 1, kDescending = 2 };

struct PivotFieldPatch {
  /// Empty removes it; otherwise it may repeat the field's own source name, but no other field's names or any
  /// data field's name. The name the field already holds is taken back as it is.
  std::optional<std::string> custom_name;
  std::optional<std::string> number_format;  ///< `numFmtId` as decimal text; empty removes it.
  std::optional<bool> default_subtotal;
  std::optional<bool> insert_blank_row;
  std::optional<bool> fill_down_labels;
  std::optional<bool> show_all;
  std::optional<bool> subtotal_top;
  std::optional<FieldSortOrder> sort_order;
  std::optional<std::string> sort_by_field;  ///< Empty sorts by label.
  std::optional<bool> show_detail;           ///< Expands or collapses every item and the default marker.
};

struct PivotItemPatch {
  std::optional<bool> visible;
  std::optional<bool> show_detail;
  /// The caption to show; empty is an empty label. The item's own label removes the caption instead; otherwise no
  /// other item of the field may show it. The caption the item already holds is left as it is.
  std::optional<std::string> caption;
  /// Removes the caption, so the item shows its own label again. Takes precedence over `caption`.
  bool clear_caption = false;
};

/// True when every item and the default marker of `field` are expanded (a field without items is).
bool field_show_detail(const PivotField& field) noexcept;

/// The data field each field's value sort orders by, in field order; empty entries sort by label or manually.
std::vector<std::optional<std::size_t>> value_sort_data_fields(const PivotTable& table);

/// Names the data field of each value sort again after a rename: `sorted` is what `value_sort_data_fields` gave
/// before it. The sort is saved as a data field position, so it follows the position. One whose data field
/// no name reaches any more ends in manual order.
void respell_value_sorts(PivotTable& table, const std::vector<std::optional<std::size_t>>& sorted);

/// Puts each field sorted by a data field that is about to be removed (`new_index[i] == gone`) in manual order, as
/// Excel does, and moves the data field a scope kept as read names. Called while the data fields are still in place.
void drop_value_sorts(PivotTable& table, const std::vector<std::size_t>& new_index, std::size_t gone);

/// Checks `patch` against field `field_index` of `table` without changing it. `kInvalidArgument` for a field
/// index out of range, a name too long, or a manual order with a by-field; `kAlreadyExists` for a name taken. The
/// custom name the field already holds passes as it is.
Expected<void, Error> check_field_patch(const Workbook& wb, const PivotTable& table, std::size_t field_index,
                                        const PivotFieldPatch& patch);

/// Whether `name` may caption data field `self` of `table` (`data_fields().size()` for a new one): no other data
/// field may show it, an empty or blank caption included, and no field may hold it as its source or custom name.
/// `kInvalidArgument` for a name too long; `kAlreadyExists` for a name taken. The name data field `self` already holds
/// passes as it is.
Expected<void, Error> check_data_field_name(const Workbook& wb, const PivotTable& table, std::string_view name,
                                            std::size_t self);

/// `check_field_patch`, then writes every set key; on failure the table is unchanged.
Expected<void, Error> apply_field_patch(const Workbook& wb, PivotTable& table, std::size_t field_index,
                                        const PivotFieldPatch& patch);

/// Checks `patch` against item `item_index` of field `field_index` without changing it. `kInvalidArgument` for
/// an index out of range or a caption too long; `kAlreadyExists` for a caption shown by another item. The caption the
/// item already holds passes, and is left as it is.
Expected<void, Error> check_item_patch(const Workbook& wb, const PivotTable& table, std::size_t field_index,
                                       std::size_t item_index, const PivotItemPatch& patch);

/// `check_item_patch`, then writes every set key; on failure the table is unchanged.
Expected<void, Error> apply_item_patch(const Workbook& wb, PivotTable& table, std::size_t field_index,
                                       std::size_t item_index, const PivotItemPatch& patch);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_FIELD_PATCH_H_
