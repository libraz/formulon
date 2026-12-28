//
// Shared defined-name resolution.
//
// A workbook / sheet-scoped defined name (`Rate = 0.1`, `Sheet1!Local =
// Sheet1!$A$1`) must resolve identically for two consumers:
//
//   * the dependency extractor (`dep_extractor.cpp`), which walks a name's
//     body to collect the cells it reads; and
//   * the tree-walk evaluator (`tree_walker/walker.cpp`), which parses and
//     evaluates a name's body to a `Value`.
//
// The scope-priority lookup (sheet-scoped definition for the current sheet
// wins over a workbook-scoped one, case-insensitive) is identical for both,
// so it lives here as `find_defined_name`. The evaluation half
// (`resolve_defined_name`) is evaluator-only; the extractor keeps its own
// dep-collecting expansion.

#ifndef FORMULON_EVAL_DEFINED_NAME_RESOLVE_H_
#define FORMULON_EVAL_DEFINED_NAME_RESOLVE_H_

#include <cstdint>
#include <string_view>

#include "eval/tail_array.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {

class Workbook;
struct DefinedName;

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;

/// Intrusive frame for defined-name cycle detection during evaluation.
///
/// Each active `resolve_defined_name` links one frame onto the chain carried
/// by `EvalContext` (see `EvalContext::with_defined_name_frame`). A self- or
/// mutually-referential name (`Loop = Loop + 1`, `A = B` / `B = A`) is then
/// detected by scanning the chain rather than recursing until the native
/// stack overflows. Frames live on the C++ call stack of the resolver, so the
/// chain is valid only for the duration of the resolution that built it.
struct DefinedNameFrame {
  /// Definition currently being expanded, owned by the workbook, which
  /// outlives the evaluation. Compared by identity: a workbook-scoped and a
  /// sheet-local name spelling the same text are different definitions.
  const DefinedName* definition = nullptr;
  /// Next frame further down the resolution stack, or null at the root.
  const DefinedNameFrame* prev = nullptr;
};

/// Finds the defined name `name` visible from sheet index `current_sheet_id`.
///
/// A sheet-scoped definition bound to `current_sheet_id` wins over a
/// workbook-scoped definition of the same name; within a scope the name
/// resolves through `sheet_names::resolve_by`. Returns
/// `nullptr` when no definition matches.
const DefinedName* find_defined_name(const Workbook& workbook, std::uint16_t current_sheet_id,
                                     std::string_view name) noexcept;

/// Finds the defined name visible from an evaluator context. This is the
/// single context-aware lookup used by both ordinary NameRef evaluation and
/// named-LAMBDA call dispatch. The name is seen from
/// `ctx.name_scope_sheet()` when set, else from the current sheet; it
/// returns nullptr when the context is unbound, its current sheet is not
/// owned by the workbook, or no definition is visible.
const DefinedName* find_defined_name(const EvalContext& ctx, std::string_view name) noexcept;

/// Finds the definition a self-book reference `[0]!name` denotes: the
/// workbook-scoped one, else the sheet-local one on the lowest-index sheet,
/// on Excel 365. Returns `nullptr` when `name` is undefined.
const DefinedName* find_self_book_defined_name(const Workbook& workbook, std::string_view name) noexcept;

/// Finds the defined name a sheet-qualified reference `sheet!name` denotes:
/// `name` as seen from `sheet`'s scope, so that sheet's local definition
/// wins over a workbook-scoped one. Returns `nullptr` when `sheet` names no
/// sheet of `workbook` or no definition is visible from it.
const DefinedName* find_sheet_defined_name(const Workbook& workbook, std::string_view sheet,
                                           std::string_view name) noexcept;

/// A name's body `body`, stored as seen from A1, as the cell (row, col) reads it: every relative coordinate moves by
/// (row, col), continuing from the opposite edge past the grid's; `$` coordinates stay. `&body` when nothing moves,
/// else a tree in `arena`; null when `arena` is exhausted.
/// @size-budget: 2 KB
const parser::AstNode* name_body_at(const parser::AstNode& body, std::uint32_t row, std::uint32_t col, Arena& arena);

/// Whether `body` reads different cells from different using cells.
bool name_body_is_relative(const parser::AstNode& body);

/// Parses the body of the already-located definition `def` into `arena`, as
/// the formula cell of `ctx` reads it (`name_body_at`; as stored without one), and
/// writes the context it evaluates in to `*out_ctx`: the using formula's
/// lexical scope cleared, `*frame` pushed onto the cycle chain, and a
/// sheet-local definition's own sheet as the name scope. Returns null with
/// `*out_err` set when `def` is null or its body is empty or unparsable
/// (`#NAME?`), or `def` is already being expanded (`#REF!`). `*frame` must
/// outlive every use of `*out_ctx`.
const parser::AstNode* prepare_defined_name_body(const DefinedName* def, Arena& arena, const EvalContext& ctx,
                                                 DefinedNameFrame* frame, EvalContext* out_ctx, ErrorCode* out_err);

/// The reference `node` stands for: what a LET name binds, or, for a defined name (through any chain of names) whose
/// body is a static reference spanning a whole column or row, that body, so that both read at their declared size.
/// `node` itself for anything else. A body the formula cell shifts is a tree in `arena`.
const parser::AstNode& whole_axis_reference_node(const parser::AstNode& node, Arena& arena, const EvalContext& ctx);

/// Resolves the defined name `name` by parsing and evaluating its definition
/// in `ctx`. The definition may be a constant (`=0.1`), a reference
/// (`=Sheet1!$A$1`), or an arbitrary formula (`=A1*2`).
///
/// Returns:
///   * the evaluated `Value` on success;
///   * `#NAME?` when the name is undefined in scope, the context is unbound,
///     or the definition fails to parse;
///   * `#REF!` when a cycle is detected, matching the cell-cycle policy in
///     `EvalContext::resolve_ref`.
///
/// `arena` backs the parsed body and any text payload in the result; it must
/// outlive the returned `Value`. The definition is evaluated with the
/// caller's lexical `name_env()` cleared (a defined name is a top-level
/// formula and does not see the using formula's LET / LAMBDA bindings). A
/// sheet-local definition's body resolves its unqualified names in its own
/// sheet's scope; a workbook-scoped one inherits the caller's.
Value resolve_defined_name(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx);

/// `resolve_defined_name` for the self-book spelling `[0]!name` (see
/// `find_self_book_defined_name`). An undefined name yields `#NAME?`.
Value resolve_self_book_defined_name(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                     const EvalContext& ctx);

/// `resolve_defined_name` for the sheet-qualified spelling `sheet!name`
/// (see `find_sheet_defined_name`). A `sheet` naming no sheet, or an
/// undefined name, yields `#NAME?`.
Value resolve_sheet_defined_name(std::string_view sheet, std::string_view name, Arena& arena,
                                 const FunctionRegistry& registry, const EvalContext& ctx);

/// `resolve_defined_name` reading the body as the reference it denotes
/// (`eval_node_ref`): a body that evaluates to a reference yields that `Ref`,
/// any other body its value.
Value resolve_defined_name_ref(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx);

/// What a call `name(...)` invokes: a LAMBDA body's `LambdaValue`, `#REF!`
/// for a body denoting a reference (another book's cell or area included),
/// an error body's error, or any other body's value.
Value resolve_defined_name_callee(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                  const EvalContext& ctx);

/// `resolve_self_book_defined_name` with the body read as in
/// `resolve_defined_name_ref`.
Value resolve_self_book_defined_name_ref(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                         const EvalContext& ctx);

/// `resolve_sheet_defined_name` with the body read as in
/// `resolve_defined_name_ref`.
Value resolve_sheet_defined_name_ref(std::string_view sheet, std::string_view name, Arena& arena,
                                     const FunctionRegistry& registry, const EvalContext& ctx);

/// `resolve_defined_name` keeping a whole column / row body (`=L!$B:$B`, or
/// an expression over one) at its declared size as a `TailArray`. A body that
/// is a reference-returning call keeps the `Value` version's reading.
Shaped resolve_defined_name_shaped(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                   const EvalContext& ctx);

/// `resolve_self_book_defined_name` with the body read as in
/// `resolve_defined_name_shaped`.
Shaped resolve_self_book_defined_name_shaped(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                             const EvalContext& ctx);

/// `resolve_sheet_defined_name` with the body read as in
/// `resolve_defined_name_shaped`.
Shaped resolve_sheet_defined_name_shaped(std::string_view sheet, std::string_view name, Arena& arena,
                                         const FunctionRegistry& registry, const EvalContext& ctx);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_DEFINED_NAME_RESOLVE_H_
