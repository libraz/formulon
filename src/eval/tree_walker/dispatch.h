//
// Private seam between the tree-walker's recursive node visitor
// (`tree_walker/walker.cpp`) and the function-call dispatch path
// (`tree_walker/dispatch.cpp`), the host-function call path
// (`tree_walker/host_dispatch.cpp`), the runtime lambda invocation path
// (`tree_walker/lambda_invoke.cpp`) and LET/LAMBDA binding resolution
// (`tree_walker/binding_source.cpp`). The translation units were split out
// of the original monolithic `tree_walker.cpp` to keep compile units
// digestible; this header publishes the entry points walker.cpp needs.
//
// `dispatch_call` is invoked from `eval_node` for every `Call` AST node:
// it handles name-bound lambda dispatch, lazy/special-form routing
// (IF / IFERROR / *IFS / lookups / ...), and the eager-arg path that
// expands range-shaped arguments before forwarding to the registered
// `FunctionDef::impl`.
//
// `invoke_lambda` is shared between the `LambdaCall` AST case (handled
// in walker.cpp) and the name-bound dispatch path (in dispatch.cpp); it is
// defined in lambda_invoke.cpp.
// Its already-evaluated-arguments siblings `invoke_lambda_values` /
// `invoke_lambda_values_with_ast` are the single lambda-invocation entry
// point for the lazy lambda helpers, so the arity and
// omitted-parameter rules are stated once.
//
// This header is internal to the tree-walker family and is not part of
// the public evaluator surface — production callers reach the evaluator
// through `eval/tree_walker.h`.

#ifndef FORMULON_EVAL_TREE_WALKER_DISPATCH_H_
#define FORMULON_EVAL_TREE_WALKER_DISPATCH_H_

#include <cstdint>
#include <string_view>

#include "eval/tail_array.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;
struct LambdaValue;
struct LazyEntry;

/// Strips the xlsx-only `_xlfn.` / `_xlfn._xlws.` storage prefixes from a
/// function name (ASCII case-insensitively). xlsx tags post-2007 functions
/// with them and Excel strips the tag on load, so the bare name is the only
/// one the registry and every name-keyed table know.
std::string_view strip_future_prefix(std::string_view name) noexcept;

/// The arguments a lazy call's impl read: the call it ran, its arguments evaluated in place of the written ones,
/// and bit i of `one_element` set when position i read a one-element argument as a value.
struct LazyCallReads {
  const parser::AstNode* prepared = nullptr;
  std::uint8_t one_element = 0U;
};

/// Runs the lazy call `node` under `entry`: its prepared arguments (the
/// lone-value policy, grid classes, and the lift over a `kPerRef` grid or a
/// lift-position array, which runs the call once per element and collects the
/// results into a grid of references or an array), then `entry.impl`. `*reads` records what the impl was given.
Value run_lazy_call(const parser::AstNode& node, const LazyEntry& entry, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx, LazyCallReads* reads);

/// Special-cased function-call dispatch. Routes `Call` AST nodes through
/// (in order):
///   1. Name-bound lambda lookup against `EvalContext::name_env`.
///   2. A visible defined name, applied as a callee.
///   3. The paired-reference rewrite for a lazy or built-in callee.
///   4. The lazy dispatch table (`find_lazy_entry`).
///   5. The eager `FunctionRegistry` path, with range-aware argument
///      expansion for `accepts_ranges` entries.
///   6. A host function, when no built-in carries the name.
///
/// Unknown names yield `#NAME?`; arity violations yield `#VALUE!`;
/// argument errors propagate left-to-right unless the function opted out
/// of `propagate_errors` (the IS* type-predicate family).
/// The result is a `TailArray` only for a scalar function applied element-wise
/// over a whole column / row argument; every other call yields a plain value.
Shaped dispatch_call(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx);

/// What a `Call` node's name resolves to, first match in dispatch order.
enum class CallTarget : std::uint8_t { kBinding, kDefinedName, kLazy, kBuiltin, kHost, kNone };

/// Resolves the `Call` node `node` as `dispatch_call` does, without evaluating it.
CallTarget resolve_call_target(const parser::AstNode& node, const FunctionRegistry& registry, const EvalContext& ctx);

/// Dispatches a call on an external-book name through the host table.
Value dispatch_external_name_call(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                                  const EvalContext& ctx);

/// True when the rectangle `[lhs : rhs]` spans a whole grid axis, whether spelled
/// with whole-column / whole-row endpoints (`A:C`, `1:3`) or with bounded ones
/// (`A1:A1048576`) that Excel rewrites into that form. Both axes whole is true.
bool is_full_axis_range(const parser::Reference& lhs, const parser::Reference& rhs);

/// True when either endpoint of a `:` pair is a whole-column or whole-row reference.
inline bool has_whole_axis_endpoint(const parser::Reference& lhs, const parser::Reference& rhs) noexcept {
  return lhs.is_full_col || lhs.is_full_row || rhs.is_full_col || rhs.is_full_row;
}

using a1::spans_all_cols;
using a1::spans_all_rows;

/// True for an AST written as a reference -- a cell, a `:` range, a union, an
/// intersection, a 3-D, spill or structured reference -- which Excel refuses to call
/// (`A1(1)`, `(A1:A2)(1)`) with #REF!.
bool is_reference_shape(const parser::AstNode& node) noexcept;

/// Returns the static `Ref` / `RangeOp` a reference-valued `expr` denotes (`A1`,
/// `A1:B2`, a reference-returning call or a name resolved to its rectangle),
/// or nullptr for any other source.
const parser::AstNode* resolve_binding_reference(const parser::AstNode& expr, Arena& arena,
                                                 const FunctionRegistry& registry, const EvalContext& ctx);

/// `expr`, or for one that must be evaluated to know its reference (`is_reference_producer`) a literal of the
/// reference, value or error it gives. A reader that looks at an argument more than once takes this node, so the
/// argument runs once.
const parser::AstNode& evaluated_reference_node(const parser::AstNode& expr, Arena& arena,
                                                const FunctionRegistry& registry, const EvalContext& ctx);

/// Evaluates the source of a LET binding or a LAMBDA argument, the one rule
/// both follow: the source as the reference it denotes (`eval_node_ref`), so a
/// name bound to a reference stays that reference, else its value.
Value eval_binding_source(const parser::AstNode& expr, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx);

// Invokes a runtime `LambdaValue` with the given argument-AST accessor
// and arity. Shared between the `LambdaCall` AST case (a parser-emitted
// IIFE or curried call) and the name-bound dispatch path inside
// `dispatch_call` (where the user wrote `f(x)` and `f` resolves through
// `NameEnv` to a Lambda).
//
// Arity check: required slots = `param_count - optional_count`; the call
// must satisfy `required <= arity <= param_count`. Anything else surfaces
// `#VALUE!`. Trailing optional slots that the caller did not supply bind
// to an "omitted" sentinel that `ISOMITTED` detects via `lookup_omitted`.
// Argument evaluation is eager and left-to-right in the *caller's* scope;
// the first error short-circuits.
Value invoke_lambda(const LambdaValue* lv, std::uint32_t arity, const parser::AstNode* const* call_args, Arena& arena,
                    const FunctionRegistry& registry, const EvalContext& ctx);

// Applies `callee` to the call's arguments, judging it before any argument is
// read: an error is returned as it is, a reference or a boolean is `#REF!`, an
// array is `#VALUE!` in every element with its shape kept, a lambda is invoked,
// and any other value is `#VALUE!`.
Value apply_callee(const Value& callee, std::uint32_t arity, const parser::AstNode* const* call_args, Arena& arena,
                   const FunctionRegistry& registry, const EvalContext& ctx);

/// Invokes an AST-backed runtime lambda with arguments that have already
/// been evaluated. This is the bridge used by the lazy lambda
/// helpers (`MAP` / `BYROW` / `BYCOL` / `REDUCE` / `SCAN` / `MAKEARRAY`),
/// which have cell payloads rather than argument AST nodes. Argument values
/// are copied into the lambda environment and the AST body is then evaluated
/// by the tree walker.
///
/// Arity follows the one rule published on `LambdaValue`:
/// `param_count - optional_count <= arity <= param_count`. Trailing params
/// the caller did not supply are bound to the omitted sentinel, so
/// `ISOMITTED` inside the body sees them. Anything outside that window is
/// `#VALUE!`; a null `body` is `#NAME?`.
Value invoke_lambda_values(const LambdaValue* lv, std::uint32_t arity, const Value* args, Arena& arena,
                           const FunctionRegistry& registry, const EvalContext& ctx);

/// How a lambda's parameters are bound: as plain values, or as the elements a
/// lambda helper hands its callback, which a one-value read lifts over
/// (`lift_form.h`).
enum class LambdaParams : std::uint8_t { kValues, kHelperElements };

/// Resolves the callable argument of a lambda helper (MAP, BYROW, BYCOL,
/// REDUCE, SCAN, MAKEARRAY, GROUPBY, PIVOTBY) to a lambda that accepts
/// `call_arity` arguments. Accepts an inline or name-bound `LAMBDA`, and a
/// bare built-in function name, which Excel reads as the eta-reduced
/// `LAMBDA(p1, ..., pn, FN(p1, ..., pn))` and is expanded to exactly that.
/// On failure returns nullptr and writes the scalar error to `*out_err`: the
/// argument's own error (`#VALUE!` when it is a cell's), `#VALUE!` for a
/// non-lambda or an arity the lambda cannot accept, `#NAME?` for an unknown
/// name or a body-less lambda.
const LambdaValue* resolve_callable(const parser::AstNode& arg, std::uint32_t call_arity, Arena& arena,
                                    const FunctionRegistry& registry, const EvalContext& ctx, Value* out_err);

/// `resolve_callable` for an argument the caller already evaluated, so a
/// volatile argument is evaluated once. Same errors and result.
const LambdaValue* resolve_callable_value(const Value& v, std::uint32_t call_arity, Arena& arena, Value* out_err);

/// `invoke_lambda_values` with an optional parallel array of AST nodes
/// (length `arity`) recorded alongside each binding. When non-null, the AST
/// node lets range-aware consumers inside the lambda body see the binding as
/// a range-shaped expression — the seam `BYROW` / `BYCOL` need so `SUM(r)`
/// flattens a row slice instead of receiving an opaque `Value::Array`. Pass
/// `nullptr` for scalar-only bindings. A non-null `result_is_ref` receives whether the body denoted a
/// reference before its value was read.
Value invoke_lambda_values_with_ast(const LambdaValue* lv, std::uint32_t arity, const Value* args,
                                    const parser::AstNode* const* ast_args, Arena& arena,
                                    const FunctionRegistry& registry, const EvalContext& ctx,
                                    bool* result_is_ref = nullptr, LambdaParams params = LambdaParams::kValues);

/// Builds a synthetic `ArrayLiteral` AST whose cells are `Literal` nodes
/// carrying `arr`'s values, so a slice passed through
/// `invoke_lambda_values_with_ast` flattens like a written array literal.
/// Returns nullptr for a null or empty `arr` and on allocation failure.
const parser::AstNode* array_literal_ast(const ArrayValue* arr, Arena& arena);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_TREE_WALKER_DISPATCH_H_
