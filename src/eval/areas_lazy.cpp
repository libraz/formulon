//
// Implementation of the `AREAS` lazy impl. The structural count of
// rectangles in a reference argument is computed by recursing over the
// AST: `UnionOp` children sum, `RangeOp` / `Ref` contribute 1, a
// `SpillRef` 1 while its cell anchors a spill, blocked or not (`#REF!`
// otherwise), a LET-bound `NameRef` is looked through to its source AST,
// and anything else is `#VALUE!`. See `eval/areas_lazy.h` for the dispatch
// contract.
//
// Reference-returning function calls are handled in three ways. CHOOSE and
// IF return one of their reference branches, so AREAS recurses into the
// branch that the index / condition selects and counts areas there (this
// makes `=AREAS(CHOOSE(2, A1:B2, (C1,D1)))` return 2). INDIRECT is actually
// evaluated: it builds at most one rectangle, so a successful resolution is
// 1 area and a failure — including a comma union such as `"A1,B2"`, which
// is not a reference INDIRECT can build — surfaces through AREAS as that
// same error. Every other reference-returning call (`is_reference_call_name`)
// is read as the `Ref` it returns (`eval_reference_area`): 1 area on success,
// its error otherwise.

#include "eval/areas_lazy.h"

#include <cstdint>
#include <optional>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/lazy_impls.h"
#include "eval/range_resolvers.h"
#include "eval/special_forms_lazy.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/strings.h"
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
    if (!eval_reference_area(n, arena, registry, ctx.without_dynamic_read_callback(), &sheet, &area, &err)) {
      *propagated = err;
      return kAreasPropagate;
    }
    return 1;
  }
  // A name counts the areas of the reference it stands for, so
  // `=LET(s, A1#, AREAS(s))` is 1 and `=LET(r, CHOOSE(2, A1:B2, (C1,D1)),
  // AREAS(r))` is 2. A name that fails (an undefined one is #NAME?) passes its
  // error on; one standing for anything else is #VALUE!. A spill reference is
  // read the same way: one area while its cell anchors a spill, blocked or not, #REF! otherwise.
  if (is_evaluated_reference(n) || k == parser::NodeKind::SpillRef) {
    const Value v = eval_node_ref(n, arena, registry, ctx.without_dynamic_read_callback());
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
  if (k == parser::NodeKind::Call) {
    const std::string_view fname = n.as_call_name();
    // IF(cond, then, [else]) returns one of its reference branches; recurse
    // into the branch the condition selects. An omitted else branch with a
    // false condition yields a Bool in Excel (1 "area" by AREAS' contract is
    // not meaningful), so a missing branch falls back to the 1-area count.
    if (strings::case_insensitive_eq(fname, "IF")) {
      const std::uint32_t if_arity = n.as_call_arity();
      if (if_arity != 2U && if_arity != 3U) {
        return 1;
      }
      const SelectedBranch picked = select_if_branch(n, arena, registry, ctx);
      if (picked.kind == SelectedBranch::Kind::kArgument) {
        return count_areas(n.as_call_arg(picked.arg), arena, registry, ctx, propagated);
      }
      if (picked.kind == SelectedBranch::Kind::kArraySubject) {
        return kAreasInvalid;
      }
      if (picked.value.is_error()) {
        *propagated = picked.value;
        return kAreasPropagate;
      }
      return 1;
    }
    // CHOOSE(index, v1, v2, ...) returns the selected value branch; recurse
    // into it. A 1-based index outside [1, arity-1] is #VALUE! in Excel.
    if (strings::case_insensitive_eq(fname, "CHOOSE")) {
      const SelectedBranch picked = select_choose_branch(n, arena, registry, ctx);
      if (picked.kind == SelectedBranch::Kind::kArgument) {
        return count_areas(n.as_call_arg(picked.arg), arena, registry, ctx, propagated);
      }
      if (picked.kind == SelectedBranch::Kind::kResult) {
        *propagated = picked.value;
        return kAreasPropagate;
      }
      return kAreasInvalid;
    }
    // INDIRECT resolves its text to at most one rectangle. A union string
    // such as "A1,B2" is not a reference it can build, so it fails with
    // #REF! instead of naming two areas; AREAS reports that error rather
    // than a count.
    if (strings::case_insensitive_eq(fname, "INDIRECT")) {
      const Value resolved = eval_node(n, arena, registry, ctx);
      if (resolved.is_error()) {
        *propagated = resolved;
        return kAreasPropagate;
      }
      return 1;
    }
    // Every other reference-returning call names one rectangle when it
    // resolves; the resolution error is what AREAS reports otherwise.
    if (is_reference_call_name(fname)) {
      std::string_view sheet;
      Value err = Value::blank();
      RefArea area{};
      if (!eval_reference_area(n, arena, registry, ctx.without_dynamic_read_callback(), &sheet, &area, &err)) {
        *propagated = err;
        return kAreasPropagate;
      }
      return 1;
    }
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
