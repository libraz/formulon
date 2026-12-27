//
// Projection of a spilled range onto the value model, shared by every
// path that can name a spill anchor: the `#` spill operator and ANCHORARRAY.
//
// Keeping one implementation is what stops the two from drifting: the
// error each failure mode reports is Excel-observable, and both paths
// must agree on it cell for cell.

#ifndef FORMULON_EVAL_SPILL_ANCHOR_H_
#define FORMULON_EVAL_SPILL_ANCHOR_H_

#include <cstdint>
#include <string_view>
#include <vector>

#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {

class Sheet;

namespace eval {

class EvalContext;
class FunctionRegistry;

// The error a spill reference reports when no spill region is readable at
// (`sheet`, `row`, `col`): `#SPILL!` when the cell is a blocked spill anchor,
// `#REF!` when it is no anchor at all.
ErrorCode spill_read_failure_code(const Sheet& sheet, std::uint32_t row, std::uint32_t col);

// Reads the spill region anchored at (`sheet`, `row`, `col`) into `cells`
// (appended, row-major) and its extent into `*rows` / `*cols` when non-null,
// re-homing Text payloads into `arena`. An empty `sheet` means the context's
// current sheet. On failure returns false with `*err` set to `#NAME?` (no
// current sheet), `#REF!` (unknown sheet or off-grid anchor) or
// `spill_read_failure_code`.
bool read_spill_at_anchor(std::string_view sheet, std::uint32_t row, std::uint32_t col, Arena& arena,
                          const FunctionRegistry& registry, const EvalContext& ctx, std::vector<Value>& cells,
                          std::uint32_t* rows, std::uint32_t* cols, ErrorCode* err);

// Resolves the spill region anchored at (`sheet`, `row`, `col`) and
// copies it into a fresh `ArrayValue` allocated from `arena`. An empty
// `sheet` means the context's current sheet. The array's cells are
// shallow copies of the region's; text payloads keep pointing into the
// region's owned strings, which outlive any single evaluation arena.
//
// Returns `nullptr` on failure with `*out_err` written:
//
//   * `#NAME?` — the context has no current sheet.
//   * `#REF!`  — the named sheet is unknown, the anchor is off the grid,
//                or the address anchors neither a spill region nor a
//                formula (a formula that does not spill reads as a
//                one-cell region).
//   * `#NUM!`  — the arena is exhausted. It is the only failure that
//                reports `#NUM!`, so a caller that carries a structured
//                out-of-memory error can key on it.
ArrayValue* project_spill_at_anchor(std::string_view sheet, std::uint32_t row, std::uint32_t col, Arena& arena,
                                    const FunctionRegistry& registry, const EvalContext& ctx, ErrorCode* out_err);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_SPILL_ANCHOR_H_
