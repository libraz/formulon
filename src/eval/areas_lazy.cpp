//
// Implementation of the `AREAS` lazy impl. The structural count of
// rectangles in a reference argument is computed by recursing over the
// AST: `UnionOp` children sum, `RangeOp` / `Ref` contribute 1, a
// `SpillRef` 1 while its cell anchors a spill, blocked or not (`#REF!`
// otherwise), a LET-bound `NameRef` is looked through to its source AST,
// and anything else is `#VALUE!`. See `eval/areas_lazy.h` for the dispatch
// contract.
//
// A reference-returning call counts the areas of what it gives: a reference
// its areas, an error the result, any other value `#VALUE!`. The dispatcher
// has evaluated a lone one, which arrives as a literal; one inside a written
// union is evaluated here.

#include "eval/areas_lazy.h"

#include <cstdint>
#include <optional>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/lazy_impls.h"
#include "eval/range_resolvers.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// Sentinel return values used by `count_areas` to communicate non-count
// outcomes through a single `int64_t` return. Negative values cannot be
// confused with a real Excel area count (always >= 0).
constexpr std::int64_t kAreasInvalid = -1;    // -> #VALUE!
constexpr std::int64_t kAreasNull = -2;       // -> #NULL! (disjoint intersection)
constexpr std::int64_t kAreasRef = -3;        // -> #REF! (cross-sheet intersection)
constexpr std::int64_t kAreasPropagate = -4;  // -> the error stored in `*propagated`

// Recursively sums the leaf rectangles in a reference-shaped AST subtree.
// Returns a negative sentinel on structural mismatch so callers can
// translate it into the right Excel error without an extra out-parameter;
// `kAreasPropagate` is the one sentinel that needs a payload, and writes it
// to `*propagated`. `IntersectOp` requires a runtime rectangle test
// (disjoint -> `#NULL!`), so the `arena` / `registry` / `ctx` triple is
// threaded through to call `compute_intersect_rect`. Other kinds answer
// from shape alone.
std::int64_t count_areas(const parser::AstNode& n, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, Value* propagated) noexcept {
  const parser::NodeKind k = n.kind();
  // Every node kind the engine treats as a single rectangular reference
  // counts as exactly one area.
  if (k == parser::NodeKind::Ref) {
    return 1;
  }
  // A range is one area once it evaluates; an endpoint that fails (an undefined name is #NAME?) is its error.
  if (k == parser::NodeKind::RangeOp) {
    std::string_view sheet;
    RefArea area{};
    Value err = Value::blank();
    if (!eval_reference_area(n, arena, registry, ctx.without_area_reads(), &sheet, &area, &err)) {
      *propagated = err;
      return kAreasPropagate;
    }
    return 1;
  }
  // A name, a reference-returning call or a literal of what one gave counts the areas of its reference; an error
  // passes on (an undefined name is #NAME?) and anything else is #VALUE!. A spill reference is one area while its
  // cell anchors a spill, blocked or not, #REF! otherwise.
  if (is_reference_producer(n) || k == parser::NodeKind::Literal) {
    const Value v = eval_node_ref(n, arena, registry, ctx.without_area_reads());
    if (v.is_error()) {
      *propagated = v;
      return kAreasPropagate;
    }
    if (!v.is_ref()) {
      return kAreasInvalid;
    }
    const RefView view = v.as_ref();
    if (view.form == RefForm::kUnion) {
      return static_cast<std::int64_t>(view.area_count);
    }
    return view.form == RefForm::kArea ? 1 : kAreasInvalid;
  }
  if (is_grouped_ref3d(n)) {
    *propagated = Value::error(ErrorCode::Name);
    return kAreasPropagate;
  }
  if (k == parser::NodeKind::UnionOp) {
    if (const std::optional<ErrorCode> invalid = union_reference_error(n, ctx)) {
      *propagated = Value::error(*invalid);
      return kAreasPropagate;
    }
    std::int64_t total = 0;
    const std::uint32_t arity = n.as_union_arity();
    for (std::uint32_t i = 0; i < arity; ++i) {
      const std::int64_t c = count_areas(n.as_union_child(i), arena, registry, ctx, propagated);
      if (c < 0) {
        // A failing union operand answers its code only, as the union operator does.
        if (c == kAreasPropagate) {
          *propagated = Value::error(propagated->as_error());
        }
        return c;  // propagate the most specific sentinel.
      }
      total += c;
    }
    return total;
  }
  if (k == parser::NodeKind::IntersectOp) {
    std::string_view sheet;
    std::uint32_t r1 = 0;
    std::uint32_t c1 = 0;
    std::uint32_t r2 = 0;
    std::uint32_t c2 = 0;
    bool disjoint = false;
    ErrorCode err = ErrorCode::Value;
    if (!compute_intersect_rect(n.as_intersect_lhs(), n.as_intersect_rhs(), arena, registry, ctx, &sheet, &r1, &c1, &r2,
                                &c2, &disjoint, &err)) {
      // Cross-sheet -> #REF!; whole-col / whole-row endpoint -> #VALUE!;
      // any other resolution failure -> #VALUE! (the existing fallback).
      return err == ErrorCode::Ref ? kAreasRef : kAreasInvalid;
    }
    if (disjoint) {
      return kAreasNull;
    }
    return 1;
  }
  return kAreasInvalid;
}

}  // namespace

Value eval_areas_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  Value propagated = Value::blank();
  const std::int64_t n = count_areas(call.as_call_arg(0), arena, registry, ctx, &propagated);
  if (n == kAreasNull) {
    return Value::error(ErrorCode::Null);
  }
  if (n == kAreasRef) {
    return Value::error(ErrorCode::Ref);
  }
  if (n == kAreasPropagate) {
    return propagated;
  }
  if (n < 0) {
    return Value::error(ErrorCode::Value);
  }
  return Value::number(static_cast<double>(n));
}

}  // namespace eval
}  // namespace formulon
