//
// Range resolvers: turn a reference-shaped AST node (Ref / RangeOp /
// reference-returning call / IntersectOp) into a rectangular
// (sheet, top, left, bottom, right) tuple WITHOUT dereferencing the
// cells. Used by:
//
//   * `tree_walker.cpp`           - intersect operator, range endpoints
//   * `range_args.cpp`            - dispatch into expand_* helpers
//   * `cell_lazy.cpp`             - CELL("address",...) anchor recovery
//   * `areas_lazy.cpp`            - AREAS() shape introspection
//   * `dynamic_array/anchor.cpp`  - spill anchor resolution
//   * `shape_ops_lazy.cpp`        - ROWS / COLUMNS shape queries
//
// Split out of the original `reference_lazy.h` so consumers that only
// need rectangle resolution don't have to pull in the INDIRECT / OFFSET
// impl declarations or the `expand_*_call` family. The bodies live in
// `src/eval/reference/intersection.cpp`.

#ifndef FORMULON_EVAL_RANGE_RESOLVERS_H_
#define FORMULON_EVAL_RANGE_RESOLVERS_H_

#include <cstdint>
#include <optional>
#include <string_view>

#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"  // formulon::ErrorCode

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;

/// True when `name` (with or without an `_xlfn.` storage prefix) is a
/// builtin whose result can be a reference: a lazy entry whose `ref_result`
/// is neither `kNone` nor `kProjected` (INDIRECT, OFFSET, IF, CHOOSE, IFS,
/// SWITCH, INDEX, XLOOKUP, TAKE, DROP, TRIMRANGE and the `_TRO_*` trims).
bool is_reference_call_name(std::string_view name) noexcept;

/// True when `node` stands for a reference only once evaluated: a spill
/// reference, a call `is_reference_call_name` accepts, or a node
/// `is_evaluated_reference` accepts.
bool is_reference_producer(const parser::AstNode& node);

/// True when argument `arg_index` of a reference-returning call `call_name`
/// with `arity` arguments can be the reference the call returns: INDEX's
/// source, XLOOKUP's return_array / if_not_found, an IF branch, a CHOOSE
/// value, an IFS value, or a SWITCH result / default. Always false for
/// INDIRECT, OFFSET and the trims, whose result is built at evaluation time, and for a
/// name `is_reference_call_name` rejects. Answers from the lazy table's `ref_result`.
bool is_reference_carrying_arg(std::string_view call_name, std::uint32_t arg_index, std::uint32_t arity) noexcept;

/// Evaluates `node` as the reference it denotes (`eval_node_ref`), reading none of its cells. True for a one-area
/// reference into this workbook, with its area and sheet qualifier (empty = the formula's own sheet); a dynamic one
/// (OFFSET, INDIRECT) is reported to `ctx` as read. Otherwise false with `*out_err`: the error the node evaluates to,
/// origin handle included, `#REF!` for any other reference, `#VALUE!` for any other value; `*out_err` is always set
/// on false.
bool eval_reference_area(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, std::string_view* out_sheet, RefArea* out_area, Value* out_err);

/// `eval_reference_area` for a reader of the sheet alone: true also for a union whose areas all lie on one sheet,
/// bare or qualified with it, with the first area's qualifier. A union over two sheets is `#VALUE!`; otherwise the
/// same `*out_err` contract.
bool eval_reference_sheet(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx, std::string_view* out_sheet, Value* out_err);

/// Resolves a `:` operator endpoint into a rectangle. `node` may be a
/// plain `Ref` (1x1 rectangle), a reference-returning `Call` (the area
/// `eval_reference_area` reads), or a LET-bound or defined name standing
/// for one of those.
/// Returns `true` on success and writes the rectangle (0-based,
/// inclusive) into the out parameters; the sheet qualifier (empty =
/// bound sheet) is written to `*out_sheet`. On failure returns `false`
/// and writes the Excel error code to `*out_err`.
///
/// Used by the range-aware dispatcher (`tree_walker.cpp`) and by
/// `resolve_range_arg` so `SUM(A1:OFFSET(...))` and
/// `COUNTIF(A1:INDIRECT(...), ...)` produce the union rectangle that
/// Mac Excel 365 produces. Whole-column / whole-row endpoints surface
/// `#VALUE!` because the resulting union would be unbounded; that
/// matches `expand_range`'s existing degradation for those shapes.
bool resolve_range_endpoint(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                            std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                            ErrorCode* out_err);

/// Combines the sheet qualifiers `resolve_range_endpoint` wrote for a `:`
/// operator's endpoints `lhs` and `rhs` into the range's qualifier (empty =
/// bound sheet). A qualifier spelled on a `Ref` or a `:` chain
/// (`Sheet2!A1:B2`) carries to a bare partner; one produced by a name or a
/// call leaves the bare partner on the formula's own sheet. Endpoints on
/// two different sheets fail with `#VALUE!` on Excel 365.
bool merge_range_endpoint_sheets(const parser::AstNode& lhs, std::string_view lhs_sheet, const parser::AstNode& rhs,
                                 std::string_view rhs_sheet, const EvalContext& ctx, std::string_view* out_sheet,
                                 ErrorCode* out_err);

/// How `resolve_range_endpoints` reads an endpoint whose shape is no reference (`A1:NA()`, `A1:5`).
/// kEvaluate: evaluated, as the `:` operator does. kKindOnly: not evaluated; the first endpoint that gives no
/// rectangle answers with its kind's code, for readers that ask only whether the chain names a range.
enum class EndpointRead : std::uint8_t { kEvaluate, kKindOnly };

/// Resolves every bounded endpoint of the `:` chain `range` left to right,
/// merges their sheet qualifiers, and writes the inclusive bounding
/// rectangle. Every endpoint is evaluated once: the first one that evaluates
/// to an error answers, and an endpoint that is no reference (a value, a whole
/// axis, another sheet) fails the chain only when none after it errs.
bool resolve_range_endpoints(const parser::AstNode& range, Arena& arena, const FunctionRegistry& registry,
                             const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                             std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                             ErrorCode* out_err, EndpointRead read = EndpointRead::kEvaluate);

/// Computes the rectangular intersection of an `IntersectOp`'s two
/// operands. Each operand is resolved via `resolve_range_endpoint`
/// (`Ref` / reference-returning `Call`) or, for `RangeOp`, by unioning
/// its two endpoints into a single rectangle. On success the inclusive
/// 0-based intersection rectangle is written to the out parameters and
/// the resolved sheet qualifier (empty = bound sheet) to `*out_sheet`.
///
/// `*out_disjoint` is set to true when the two rectangles do not
/// overlap; in that case the rectangle fields are left untouched and
/// callers translate it into Excel's `#NULL!`. The disjoint case is NOT
/// a hard error so AREAS can distinguish "no intersection" from a
/// resolution failure.
///
/// Returns false on hard error (cross-sheet mismatch -> `#REF!`,
/// whole-column / whole-row endpoint -> `#VALUE!`, non-reference shape
/// -> `#REF!`); writes the Excel error code to `*out_err`. Both operands are
/// evaluated, and an operand's own error answers before the other's kind.
bool compute_intersect_rect(const parser::AstNode& lhs, const parser::AstNode& rhs, Arena& arena,
                            const FunctionRegistry& registry, const EvalContext& ctx, std::string_view* out_sheet,
                            std::uint32_t* out_top_row, std::uint32_t* out_left_col, std::uint32_t* out_bottom_row,
                            std::uint32_t* out_right_col, bool* out_disjoint, ErrorCode* out_err);

/// The error a reference union `(a, b, ...)` stands for as a whole, or nullopt
/// for a valid multi-area reference: a 3-D reference anywhere in it is
/// `#NAME?`, and areas on different sheets are `#VALUE!`. Sheets are compared
/// only where a `Ref` or `:` chain spells them; an area a name or a call
/// yields is not judged.
std::optional<ErrorCode> union_reference_error(const parser::AstNode& union_node, const EvalContext& ctx);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_RANGE_RESOLVERS_H_
