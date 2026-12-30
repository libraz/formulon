//
// The priorities of a sheet's conditional format rules, those held outside the model included: where new rules
// start, and the dense renumbering that keeps them inside the int32 range.

#ifndef FORMULON_WORKBOOK_CF_PRIORITY_H_
#define FORMULON_WORKBOOK_CF_PRIORITY_H_

#include <cstddef>
#include <cstdint>
#include <vector>

#include "utils/function_ref.h"

namespace formulon {

class Workbook;

// Renumbers the conditional format priorities of sheet `sheet_index`: its modelled rules, in format order, take
// `wanted`, and a rule it holds outside the model takes `retained(p)` for its priority `p`. When a value is below 1 or
// passes the int32 maximum less `headroom`, the same order is numbered densely from 1 instead. Returns the sheet's
// highest priority afterwards.
std::int64_t renumber_cf_priorities(Workbook& wb, std::size_t sheet_index, const std::vector<std::int64_t>& wanted,
                                    FunctionRef<std::int64_t(std::int64_t)> retained, std::int64_t headroom);

// The first of `count` consecutive priorities for re-created rules of sheet `sheet_index`: past the book's highest,
// or past the sheet's own, renumbered densely when even that would pass the int32 maximum.
std::int32_t cf_first_new_priority(Workbook& wb, std::size_t sheet_index, std::int64_t count);

}  // namespace formulon

#endif  // FORMULON_WORKBOOK_CF_PRIORITY_H_
