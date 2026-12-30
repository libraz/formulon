//
// The conditional-format and data-validation pieces a row or column edit
// takes out of the edited sheet before the edit and puts back after it.

#ifndef FORMULON_WORKBOOK_ROW_COL_CF_DV_H_
#define FORMULON_WORKBOOK_ROW_COL_CF_DV_H_

#include <cassert>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <utility>
#include <vector>

#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/function_ref.h"

namespace formulon {

class Workbook;

// The edited sheet's conditional formats or validations this path re-adjusts,
// taken out of the sheet before the edit and put back after it.
template <typename T>
struct PieceEdit {
  std::vector<bool> taken;     // per item, document order
  std::vector<bool> survives;  // per item left to the sheet's own edit
  std::vector<std::optional<T>> kept;
  std::vector<T> added;  // in the order they are made
};
using CfPieceEdit = PieceEdit<cf::ConditionalFormat>;
using DvPieceEdit = PieceEdit<DataValidation>;

// Renumbers the conditional format priorities of sheet `sheet_index`: its modelled rules, in format order, take
// `wanted`, and a rule it holds outside the model takes `retained(p)` for its priority `p`. When a value is below 1 or
// passes the int32 maximum less `headroom`, the same order is numbered densely from 1 instead. Returns the sheet's
// highest priority afterwards.
std::int64_t renumber_cf_priorities(Workbook& wb, std::size_t sheet_index, const std::vector<std::int64_t>& wanted,
                                    FunctionRef<std::int64_t(std::int64_t)> retained, std::int64_t headroom);

// Takes the edited sheet's conditional formats that `edit` re-adjusts out of sheet `sheet_index`; a band edit takes
// none. Re-created rules take priorities past the book's highest, the rules held outside the model included; when
// that would pass the int32 maximum, past the sheet's highest, the sheet renumbered densely first when needed.
CfPieceEdit take_cf_piece_edit(Workbook& wb, std::size_t sheet_index, const StructuralEdit& edit);

// Takes the validations of `sheet` that `edit` re-adjusts; a band edit takes none.
DvPieceEdit take_dv_piece_edit(Sheet& sheet, const StructuralEdit& edit);

// Puts the re-adjusted items back after the sheet's own edit: kept ones at
// their document position, new ones after every other item.
template <typename T>
void put_piece_edit(std::vector<T>& items, PieceEdit<T>&& plan) {
  if (plan.taken.empty()) {
    return;
  }
  std::vector<T> out;
  std::size_t next = 0;
  for (std::size_t i = 0; i < plan.taken.size(); ++i) {
    if (plan.taken[i]) {
      if (plan.kept[i].has_value()) {
        out.push_back(std::move(*plan.kept[i]));
      }
    } else if (plan.survives[i] && next < items.size()) {
      out.push_back(std::move(items[next++]));
    }
  }
  assert(next == items.size());
  for (; next < items.size(); ++next) {
    out.push_back(std::move(items[next]));
  }
  for (T& added : plan.added) {
    out.push_back(std::move(added));
  }
  items = std::move(out);
}

}  // namespace formulon

#endif  // FORMULON_WORKBOOK_ROW_COL_CF_DV_H_
