//
// Range-argument resolution helper shared by the conditional aggregators
// (`COUNTIF` / `SUMIF` / `AVERAGEIF` / `COUNTIFS` / ...) and the lookup
// family (`VLOOKUP` / `HLOOKUP` / `INDEX` / `MATCH` / `XLOOKUP`). These
// builtins all need to turn a lazily-parsed AST argument — which may be
// either a `RangeOp` (`A1:B2`) or a bare `Ref` — into a flat row-major
// vector of cell `Value`s plus an optional (rows, cols) shape.
//
// Hoisting this helper out of `tree_walker.cpp` lets the conditional and
// lookup impls be split into their own translation units without each TU
// pulling in the rest of the evaluator's internals.

#ifndef FORMULON_EVAL_RANGE_ARGS_H_
#define FORMULON_EVAL_RANGE_ARGS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <vector>

#include "eval/array_context.h"
#include "eval/declared_rect.h"
#include "eval/error_origin.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {

class Arena;

namespace parser {
class AstNode;
struct Reference;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;
struct FunctionDef;
struct WholeAxisExtent;

/// Applies the FunctionDef's provenance-aware range filter to one cell.
bool append_range_sourced_value(const FunctionDef& def, const Value& value, std::vector<Value>* values, Value* out_err);

/// What `def` takes from a range past the read limit: its filled cells when the blanks of a range never reach the
/// impl, or count for nothing in it (COUNTA).
LargeRead large_read_of(const FunctionDef& def);

/// Applies the same filter in source order to a contiguous range.
bool append_range_sourced_values(const FunctionDef& def, const Value* cells, std::size_t count,
                                 std::vector<Value>* values, Value* out_err);

/// Like `append_range_sourced_value`, for an element of an array value (an
/// array constant or a computed array) rather than a reference: the A-family
/// skips logical and text elements there instead of coercing them (AVERAGEA
/// still counts a text element as zero).
bool append_array_sourced_value(const FunctionDef& def, const Value& value, std::vector<Value>* values, Value* out_err);

/// Applies `append_array_sourced_value` in source order to a contiguous array.
bool append_array_sourced_values(const FunctionDef& def, const Value* cells, std::size_t count,
                                 std::vector<Value>* values, Value* out_err);

/// Resolution result for a range-shaped argument: a flat row-major vector
/// of cell `Value`s plus the rectangle's shape. A 1-cell `Ref` produces
/// `rows = cols = 1`; a `RangeOp` produces the computed shape; a flattened
/// `Value::Array` from a dynamic-array producer carries the array's own
/// dimensions.
///
/// `from_scalar` records provenance: it is true only when the argument was
/// a bare scalar expression that collapsed to a 1x1 range, and false for
/// every genuine rectangle (including a 1-cell `Ref`). Excel distinguishes
/// the two — a directly supplied scalar is coerced and rejects non-numeric
/// input, while a range-sourced cell of the wrong type is skipped — so
/// families implementing that rule read this rather than re-inspecting the
/// AST node kind.
struct RangeResult {
  std::vector<Value> cells;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  bool from_scalar = false;
  bool multi_area = false;   // read from a union: the areas' cells in order, `rows` x 1
  bool value_array = false;  // the generic fallback read an array that no reference produced
  bool grid = false;         // a call gave a grid of references, read as its elements
  // Declared size of the one area a call or a name returned, however little of it was walked; 0 for anything else.
  std::uint32_t declared_rows = 0;
  std::uint32_t declared_cols = 0;
};

/// Expands a resolved rectangle and reports its dimensions. Callers perform
/// their own endpoint/error validation before this shared materialisation
/// step; this helper only constructs the two references, delegates to the
/// context, and moves the resulting cells into `out_cells`.
bool expand_resolved_rect_cells(std::string_view sheet, std::uint32_t top, std::uint32_t left, std::uint32_t bottom,
                                std::uint32_t right, Arena& arena, const FunctionRegistry& registry,
                                const EvalContext& ctx, std::vector<Value>* out_cells, ErrorCode* out_err_code,
                                std::uint32_t* out_rows, std::uint32_t* out_cols,
                                LargeRead large = LargeRead::kRefused);

/// Reads the cells of a 3-D reference node (`Sheet1:Sheet3!A1:B2`): the same
/// rectangle from every sheet of the inclusive span, sheet-major then
/// row-major. Returns false, setting `*out_err`, for a missing span endpoint
/// or a malformed rectangle: `#NAME?` when the first sheet exists and the
/// last does not (`Data:S2!A1` is then no 3-D reference but `Data` as an
/// unknown name ranged with `'S2'!A1`), `#REF!` otherwise.
bool expand_ref3d_cells(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx, std::vector<Value>* out, ErrorCode* out_err);

/// Resolves `arg_node` to a `RangeResult`, expanding `RangeOp` / `Ref` /
/// `SpillRef` / calls returning a reference and unwrapping dynamic-array
/// producers (`MUNIT`, `SEQUENCE`, `ROW` over a range, lambda invocations,
/// …) into row-major cells.
///
/// Excel-level errors (`#REF!` for a missing sheet, `#VALUE!` for an
/// unsupported argument shape, propagated cell errors, …) are returned
/// as the `Unexpected<ErrorCode>` payload. The Excel `ErrorCode` is the
/// correct error vocabulary here because `resolve_range_arg` is invoked
/// during formula evaluation; engine-level `Error` codes (zip-bomb,
/// arena exhaustion, …) cannot originate here.
///
/// With `LargeRead::kFilledCells` a range of this workbook past the read limit gives its filled cells as one column.
Expected<RangeResult, ErrorCode> resolve_range_arg(const parser::AstNode& arg_node, Arena& arena,
                                                   const FunctionRegistry& registry, const EvalContext& ctx,
                                                   LargeRead large = LargeRead::kRefused);

/// The areas of the union `union_node`, each resolved once by `resolve_range_arg` and taken once, in order. When
/// every area is a reference by its syntax (`A1`, `Sheet2!A1`, `:`, an intersection), none can be a lone value and
/// each is resolved only as it is taken, so one area's cells are held at a time. Otherwise every area is resolved up
/// front to learn whether one is a lone value. A taken area leaves the error-origin slot as streaming the areas up to
/// it would.
class UnionAreas {
 public:
  UnionAreas(const parser::AstNode& union_node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
             LargeRead large);

  /// The error the union answers as a whole when an area is a lone value rather than a reference: the first failed
  /// area's error, else #VALUE! (`(5,NA())` is #N/A, `(5,A1)` #VALUE!), with the slot left to match. Nullopt when no
  /// area is a lone value; the areas are then taken one by one.
  std::optional<ErrorCode> whole_error() const noexcept { return whole_error_; }

  std::uint32_t size() const noexcept;

  /// Area `index`; each is taken once, in order.
  Expected<RangeResult, ErrorCode> take(std::uint32_t index);

 private:
  const parser::AstNode& union_node_;
  Arena& arena_;
  const FunctionRegistry& registry_;
  const EvalContext& ctx_;
  const LargeRead large_;
  std::vector<Expected<RangeResult, ErrorCode>> resolved_;
  std::vector<ErrorOriginSnapshot> origins_;
  std::optional<ErrorCode> whole_error_;
};

/// `resolve_range_arg` for the families where an argument naming no
/// rectangle is `#N/A`: its `#VALUE!` becomes `#N/A`, other errors and a substituted literal's pass through.
Expected<RangeResult, ErrorCode> resolve_range_arg_na(const parser::AstNode& arg_node, Arena& arena,
                                                      const FunctionRegistry& registry, const EvalContext& ctx);

/// The first Error cell of `cells` in order, or nullptr when there is none.
const Value* first_error(const std::vector<Value>& cells);

/// Appends the Number cells of `cells` to `*out` in order; cells of any other kind are not samples.
void append_numbers(const std::vector<Value>& cells, std::vector<double>* out);

/// Evaluates `call`, a call returning a reference (`evaluates_to_reference`)
/// or a literal holding one, and reads its cells into `*out` (a union or a 3-D span as one column).
/// Returns false with the result in `*out_value` when it is no reference
/// (a value, an array, an error; `out->value_array` then says whether it is an
/// array), or a grid of references, read as its array by `def`'s `grid_arg`
/// class (`kElementError` without `def`).
bool read_reference_call(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, RangeResult* out, Value* out_value, const FunctionDef* def = nullptr,
                         LargeRead large = LargeRead::kRefused);

/// The endpoints of a literal holding a one-area own-workbook `Ref` (a reference binding seen through
/// `resolve_name_ast`), spelled as the token pair `reference_endpoint_pair` gives for the same rectangle; false for
/// any other node.
bool literal_ref_endpoints(const parser::AstNode& node, const EvalContext& ctx, parser::Reference* out_lhs,
                           parser::Reference* out_rhs);

/// Writes the declared shape of `arg_node` when it is a static reference
/// (after LET passthrough) and returns true; returns false, leaving the
/// out-params untouched, for any other shape or a reference that does not
/// resolve. A whole-axis reference's declared shape spans the grid axis,
/// whatever `resolve_range_arg` walks, so this is what decides orientation
/// and dimensionality for such an argument.
bool static_reference_shape(const parser::AstNode& arg_node, const EvalContext& ctx, std::uint32_t* out_rows,
                            std::uint32_t* out_cols);

/// `call` with each computed reference among its arguments `first`..`last` (a call, a LET or lambda call, a `:` over
/// one) evaluated once and replaced by a literal of the area or value it gave, so that its declared shape and the
/// shared walk length count as a written reference's do. nullptr when nothing is replaced. The caller reads the
/// result under a `WholeAxisScope` of its own.
const parser::AstNode* evaluate_reference_args(const parser::AstNode& call, std::uint32_t first, std::uint32_t last,
                                               Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx);

/// Computes the walk length the whole-axis references among `call`'s
/// arguments share (see `WholeAxisExtent`), so that range expansion resolves
/// them to one shape. Range expansion asks for it through the call's
/// `WholeAxisScope`; a call reading fewer than two spans on an axis gets zero
/// there.
///
/// Every static reference whose declared rectangle spans a grid axis counts,
/// including one inside an operator (`A:A>1`), a LET binding, or a
/// reference-shaped `IF` / `CHOOSE`. A bounded span (`A1:A1048576`) already
/// materialises the whole axis and so walks every whole-axis sibling there.
WholeAxisExtent shared_whole_axis_extent(const parser::AstNode& call, const EvalContext& ctx);

/// Materialises an AST argument as an `ArrayValue` via the standard
/// `eval_node_as_array` seam. Scalar inputs wrap to a 1x1 array. On
/// failure writes the propagating error into `*out_err` and returns
/// false; otherwise `*out` borrows from the caller arena.
///
/// Errors come in two flavours:
///   * a pre-evaluated error subtree propagates verbatim;
///   * a non-array, non-error result (e.g. an unexpected scalar) yields
///     `#VALUE!`.
///
/// Callers that need a different error vocabulary (e.g. `#N/A` for the
/// regression / hypothesis families) should layer their own remapping
/// on top - this helper is the lowest-common-denominator path used by
/// SUMPRODUCT-style families.
///
/// `*form` (when non-null) reports what `arg` gave, as `eval_node_as_array` does.
bool resolve_array_value(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, const ArrayValue** out, Value* out_err, ArrayArgForm* form = nullptr);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_RANGE_ARGS_H_
