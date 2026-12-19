// How readers see a GROUPBY / PIVOTBY group cell inside one evaluation. The
// cell is a #VALUE! carrying the group's array (`Value::group_value_error`).
// INDEX picking the cell hands back that array: whole when the group's
// function computed it element by element, otherwise marked selected. A reader
// that wants one value takes a selected array's top-left cell; a reader that
// takes its argument whole sees the array unmarked.

#ifndef FORMULON_EVAL_GROUP_ELEMENT_H_
#define FORMULON_EVAL_GROUP_ELEMENT_H_

#include <cstdint>

#include "value.h"

namespace formulon::eval {

/// How a function reads a group cell among the values of an array argument.
enum class NestedElement : std::uint8_t {
  kAsValueError,  ///< The cell's #VALUE!.
  kWalk,          ///< The group's array, its cells read in the cell's place.
  kNA,            ///< #N/A.
  kOpaque,        ///< A blank, which a reducer skips or counts as zero.
  kTopLeft,       ///< The group's top-left cell, also at each position of a lift.
};

/// The value a function reading by `how` takes in place of `cell`: #N/A, a
/// blank or the group's top-left cell for a group cell under kNA / kOpaque /
/// kTopLeft, `cell` otherwise. A kWalk reducer reads the group's array
/// (`Value::error_group_value`) instead.
inline Value nested_stand_in(NestedElement how, const Value& cell) {
  const ArrayValue* group = cell.error_group_value();
  if (group == nullptr) {
    return cell;
  }
  switch (how) {
    case NestedElement::kNA:
      return Value::error(ErrorCode::NA);
    case NestedElement::kOpaque:
      return Value::blank();
    case NestedElement::kTopLeft:
      return group->cells[0].without_group_value();
    case NestedElement::kAsValueError:
    case NestedElement::kWalk:
      break;
  }
  return cell;
}

/// INDEX's one-cell pick: the group's array for a group cell, `cell` otherwise.
inline Value picked_group_element(const Value& cell) {
  const ArrayValue* group = cell.error_group_value();
  if (group == nullptr) {
    return cell;
  }
  const Value whole = Value::array(group);
  return cell.error_group_value_computed() ? whole : whole.with_array_selected();
}

/// A lane of an array-indexed INDEX: the top-left cell of a group array the
/// function did not compute, the plain #VALUE! for one it did.
inline Value picked_group_lane(const Value& cell) {
  const ArrayValue* group = cell.error_group_value();
  if (group == nullptr || cell.error_group_value_computed()) {
    return cell.without_group_value();
  }
  return group->cells[0].without_group_value();
}

/// What a reader of one value (an operator operand, an eager argument, TYPE,
/// the formula's result) sees: a selected array's top-left cell, a group cell
/// as its plain #VALUE!.
inline Value read_one_value(const Value& v) {
  if (v.array_selected()) {
    return v.as_array()->cells[0].without_group_value();
  }
  return v.without_group_value();
}

/// What a reader that takes its argument whole (a LAMBDA parameter, XLOOKUP's
/// result) sees: a group cell as its array, a selected array unmarked.
inline Value read_whole_element(const Value& v) {
  if (const ArrayValue* group = v.error_group_value(); group != nullptr) {
    return Value::array(group);
  }
  return v.without_array_selected();
}

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_GROUP_ELEMENT_H_
