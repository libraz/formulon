//
// Shared helpers for the dynamic-array spilling builtins
// (`FILTER`/`UNIQUE`/`SORT`/`SORTBY`/`HSTACK`/`VSTACK`/`CHOOSECOLS`/
// `CHOOSEROWS`/`TAKE`/`DROP`/`EXPAND`/`TOCOL`/`TOROW`/`WRAPROWS`/
// `WRAPCOLS`/`ANCHORARRAY`). The per-function impls live in sibling
// `dynamic_array/<group>.cpp` translation units; this header gathers the
// argument-resolution and array-materialisation primitives they share so
// no single helper is duplicated across the split.
//
// The cell-comparison helpers below (`unique_lane_key`,
// `sort_lane_compare_keyed`, `collation_classes`) own Excel's cross-kind order for
// this surface: kinds never merge, and Text goes through the profile's
// dynamic-array collation (`eval/collation.h`).

#ifndef FORMULON_EVAL_DYNAMIC_ARRAY_COMMON_H_
#define FORMULON_EVAL_DYNAMIC_ARRAY_COMMON_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/array_context.h"
#include "eval/collation.h"
#include "eval/scalar_args.h"
#include "excel_profile.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;

namespace dynamic_array {

/// The dynamic-array family allocates through the shared evaluator seam; the
/// name is re-exported here so the family's call sites keep reading in terms
/// of their own namespace. See `eval/array_alloc.h` for the contract.
using formulon::eval::allocate_array_value;

/// Shared prologue of the array-first dynamic-array functions: checks the
/// call arity against `[min_arity, max_arity]`, resolves argument 0 as an
/// array and, when `reject_empty`, maps a zero-sized array to `#CALC!`.
/// Returns nullptr with the error in `error_out` on any failure. `*form`
/// (when non-null) reports what argument 0 gave, from the same evaluation.
const ArrayValue* resolve_array_prelude(const parser::AstNode& call, std::uint32_t min_arity, std::uint32_t max_arity,
                                        bool reject_empty, Arena& arena, const FunctionRegistry& registry,
                                        const EvalContext& ctx, Value& error_out, ArrayArgForm* form = nullptr);

/// The error a data argument answers with before its options are read: its one cell's error when the argument is
/// not itself an array value: an error value, a reference to one error cell, or a larger argument the resolution
/// collapsed. A 1x1 array, literal, bound or computed, or a 1x1 grid of references, has its options checked first
/// and keeps its error as an element. `array` is the argument as resolved and `form` what it gave, both from the one
/// evaluation that resolved it.
const Value* lone_scalar_error(const ArrayValue& array, ArrayArgForm form);

/// The scalar argument readers live in `eval/scalar_args.h`; re-exported so
/// the family's call sites keep reading in terms of their own namespace.
using formulon::eval::eval_bool_arg;
using formulon::eval::eval_number_arg;
using formulon::eval::eval_truncated_number_arg;

/// Resolves an optional `pad_with` argument into the cell `pad` that fills
/// generated positions. A null `node` (argument absent) pads with #N/A; an
/// array, one element included, or a reference of several cells is #VALUE!; a
/// blank pad takes the direct-grid zero projection. Returns `false` with the argument's error in `error_out`.
bool resolve_pad_arg(const parser::AstNode* node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, Value& pad, Value& error_out);

/// Gather rows (`by_col == false`) or columns (`by_col == true`) of
/// `src` named by the 0-based indices in `indices`, preserving the index
/// order. Returns #NUM! on arena OOM.
Value materialise_selected_lanes(const ArrayValue& src, const std::vector<std::uint32_t>& indices, bool by_col,
                                 Arena& arena);

/// Materialise a 2D row-major slice `[row_lo, row_hi) x [col_lo, col_hi)`
/// of `src` into `arena`. Returns #NUM! on arena OOM. Both half-open
/// intervals must satisfy `lo <= hi <= src axis size`.
Value materialise_slice(const ArrayValue& src, std::uint32_t row_lo, std::uint32_t row_hi, std::uint32_t col_lo,
                        std::uint32_t col_hi, Arena& arena);

/// Build a `1xN` (when `as_column == false`) or `Nx1` (when
/// `as_column == true`) array from the gathered cells. Returns #NUM! on
/// arena OOM. Callers that need to surface a specific error for "no cells"
/// should pre-validate and not call this with `cells.empty()`.
Value materialise_vector(std::vector<Value>&& cells, bool as_column, Arena& arena);

/// Writes to `out` the UNIQUE identity of the `lane`-th row (`by_col == false`)
/// or column (`by_col == true`) of `arr`: two lanes are equal exactly when
/// their keys are. Cells compare by kind and value (`-0` equals `0`); Text uses
/// the dynamic-array collation of the current eval profile. Returns `false`
/// when the lane holds an Array / Ref / Lambda cell, which equals no lane.
bool unique_lane_key(const ArrayValue& arr, std::uint32_t lane, bool by_col, std::string* out);

/// True when `node` is a 1-D vector in either orientation. A static
/// reference is judged by its declared shape, not by the walked `rows` x
/// `cols`: a multi-column whole-row reference populated in one row walks as a
/// 1-row array yet is 2-D.
bool is_declared_vector(const parser::AstNode& node, const EvalContext& ctx, std::uint32_t rows, std::uint32_t cols);

/// Collation key of a text cell (empty for any other kind); compute once per
/// cell and pass to `sort_lane_compare_keyed`.
std::string sort_text_key(const Value& v);

/// Three-way ascending order of two cells: `Number < Text < Bool < Error <
/// Blank`, text by the current profile's dynamic-array collation (via the
/// precomputed keys when both are non-null), `FALSE < TRUE`, errors by code.
/// Cells of a kind with no in-kind order compare equal.
int cmp_value_keyed(const Value& a, const Value& b, const std::string* key_a, const std::string* key_b);

/// Three-way lane order for SORT / SORTBY with precomputed `sort_text_key`
/// results: negative when `key_a` sorts first, positive when `key_b` does,
/// zero when they tie. A null key falls back to collating the text directly.
/// Blank keys sink to the end regardless of `descending`; otherwise cells
/// order ascending (or mirrored) as `Number < Text < Bool < Error < Blank`,
/// text by the current profile's dynamic-array collation, `FALSE < TRUE`,
/// errors by code. The caller's stable sort relies on `< 0` being a strict
/// weak ordering.
int sort_lane_compare_keyed(const Value& key_a, const std::string* text_key_a, const Value& key_b,
                            const std::string* text_key_b, bool descending);

/// One SORT / SORTBY key: lane `i` is `cells[i * stride]`, with its
/// `sort_text_key` precomputed per lane.
struct SortKey {
  const Value* cells;
  std::size_t stride;
  bool descending;
  std::vector<std::string> text_keys;
};

/// Builds the key over `lanes` lanes starting at `cells`, `stride` apart.
SortKey make_sort_key(const Value* cells, std::size_t stride, std::uint32_t lanes, bool descending);

/// Stable lane permutation ordered by `keys` in turn (first key most
/// significant); lanes tying on every key keep their input order.
void sorted_lane_order(std::vector<std::uint32_t>& perm, std::uint32_t lanes, const std::vector<SortKey>& keys);

/// Classifies `count` values into equivalence classes and writes one id per
/// value to `out_ids`. Ids are dense from 0 in ascending SORT order (number <
/// text < bool < error by code < blank); two values share an id iff they have
/// the same kind and equal value, text by the `strength` collation key of
/// `profile` (`-0` equals `0`). Preconditions, asserted rather than checked:
/// kinds are Blank / Number / Bool / Text / Error and numbers are finite.
/// Returns the class count; `count == 0` returns 0 and leaves `out_ids` alone.
std::uint32_t collation_classes(const Value* values, std::size_t count, ExcelProfile profile,
                                CollationStrength strength, std::uint32_t* out_ids);

/// Resolve a SORT / SORTBY order argument: `1` -> ascending,
/// `-1` -> descending, anything else -> `#VALUE!`. Returns `true` and
/// writes `descending` on success; `false` plus caller-visible error
/// otherwise.
bool resolve_sort_order_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, bool& descending, Value& error_out);

/// Decode a signed count argument for TAKE / DROP into a half-open
/// `[lo, hi)` slice of the source axis. `take == true` selects cells to
/// retain; `take == false` selects cells to drop (and the retained range
/// is the complement). On success populates `lo` / `hi`; on failure
/// writes the caller-visible error and returns `false`. `count_value` is
/// the evaluated argument, or `nullptr` when it is omitted.
bool resolve_take_drop_range(const Value* count_value, std::uint32_t axis_size, bool take, std::uint32_t& lo,
                             std::uint32_t& hi, Value& error_out);

}  // namespace dynamic_array
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_DYNAMIC_ARRAY_COMMON_H_
