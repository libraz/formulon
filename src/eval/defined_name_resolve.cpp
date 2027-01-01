//
// Shared defined-name resolution. See `defined_name_resolve.h`.

#include "eval/defined_name_resolve.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/array_context.h"
#include "eval/builtin_names.h"
#include "eval/declared_rect.h"
#include "eval/element_lift_scope.h"
#include "eval/eval_context.h"
#include "eval/lambda_value.h"
#include "eval/lazy_impls.h"  // eval_node, eval_node_shaped
#include "eval/name_env.h"
#include "eval/name_env_resolve.h"  // is_range_shaped_ast
#include "eval/range_resolvers.h"
#include "eval/structured_ref_project.h"
#include "parser/ast.h"
#include "parser/ast_shift.h"
#include "parser/ref_transforms.h"
#include "sheet.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

namespace {

// The entry at `index` of `workbook`'s names, or nullptr for `kNotFound`.
const DefinedName* entry_at(const Workbook& workbook, std::size_t index) noexcept {
  return index == DefinedNameIndex::kNotFound ? nullptr : &workbook.defined_names()[index];
}

}  // namespace

const DefinedName* find_defined_name(const Workbook& workbook, std::uint16_t current_sheet_id,
                                     std::string_view name) noexcept {
  // A sheet-scoped definition for the current sheet takes priority over a workbook-scoped one. The scope compares in
  // the wider type: `local_sheet_id` comes from the file, so a crafted 0x10000 must not match sheet 0.
  return entry_at(workbook, workbook.defined_name_table().index().resolve_local_then_book(
                                name, static_cast<std::int32_t>(current_sheet_id)));
}

const DefinedName* find_defined_name(const EvalContext& ctx, std::string_view name) noexcept {
  const Workbook* wb = ctx.workbook();
  // The home sheet's index is a walk over the sheets, so it waits until there is a name to find.
  if (wb == nullptr || wb->defined_names().empty()) {
    return nullptr;
  }
  const std::optional<std::uint32_t> home = ctx.current_sheet_index();
  if (!home.has_value()) {
    return nullptr;
  }
  std::uint16_t sheet_id = static_cast<std::uint16_t>(*home);
  if (ctx.name_scope_sheet() >= 0) {
    sheet_id = static_cast<std::uint16_t>(ctx.name_scope_sheet());
  }
  return find_defined_name(*wb, sheet_id, name);
}

const DefinedName* find_self_book_defined_name(const Workbook& workbook, std::string_view name) noexcept {
  // Workbook scope, else the lowest-indexed sheet whose local scope `name` resolves in.
  return entry_at(workbook, workbook.defined_name_table().index().resolve_self_book(name, workbook.sheet_count()));
}

const DefinedName* find_sheet_defined_name(const Workbook& workbook, std::string_view sheet,
                                           std::string_view name) noexcept {
  const std::size_t sheet_id = workbook.sheet_index_by_name(sheet);
  if (sheet_id >= workbook.sheet_count()) {
    return nullptr;
  }
  return find_defined_name(workbook, static_cast<std::uint16_t>(sheet_id), name);
}

const parser::AstNode* name_body_at(const parser::AstNode& body, std::uint32_t row, std::uint32_t col, Arena& arena) {
  using parser::CopyTransform;
  return parser::shift_refs(
      body, arena,
      CopyTransform(static_cast<std::int32_t>(row), static_cast<std::int32_t>(col), CopyTransform::GridEdge::kWrap));
}

bool name_body_is_relative(const parser::AstNode& body) {
  Arena arena;
  return name_body_at(body, 1U, 1U, arena) != &body;
}

namespace {

// `name_body_at` for the formula cell of `ctx`; `&body` when it has none.
const parser::AstNode* name_body_in(const parser::AstNode& body, Arena& arena, const EvalContext& ctx) {
  return ctx.has_formula_cell() ? name_body_at(body, ctx.formula_row(), ctx.formula_col(), arena) : &body;
}

}  // namespace

const parser::AstNode* prepare_defined_name_body(const DefinedName* def, Arena& arena, const EvalContext& ctx,
                                                 DefinedNameFrame* frame, EvalContext* out_ctx, ErrorCode* out_err) {
  if (def == nullptr) {
    *out_err = ErrorCode::Name;
    return nullptr;
  }
  // Cycle guard: a name already being expanded on the active resolution chain
  // is a circular reference. Surface `#REF!` to match the cell-cycle policy in
  // `EvalContext::resolve_ref` rather than recursing until the stack blows.
  for (const DefinedNameFrame* f = ctx.defined_name_stack(); f != nullptr; f = f->prev) {
    if (f->definition == def) {
      *out_err = ErrorCode::Ref;
      return nullptr;
    }
  }
  const std::string_view src = strip_formula_prefix(def->formula);
  const parser::AstNode* root = src.empty() ? nullptr : parse_name_body(src, arena);
  if (root == nullptr) {
    *out_err = ErrorCode::Name;
    return nullptr;
  }
  root = name_body_in(*root, arena, ctx);
  if (root == nullptr) {
    *out_err = ErrorCode::Num;
    return nullptr;
  }
  // Evaluate the body as a top-level formula: clear the using formula's
  // lexical scope (a defined name never sees LET / LAMBDA bindings) and push
  // this definition onto the cycle chain.
  *frame = DefinedNameFrame{def, ctx.defined_name_stack()};
  *out_ctx = ctx.with_name_env(nullptr).with_defined_name_frame(frame);
  // A sheet-local name's body resolves its own unqualified names in the
  // owning sheet's scope, whichever sheet uses it; a workbook name's body
  // keeps the scope it is used from.
  if (def->local_sheet_id >= 0 && static_cast<std::size_t>(def->local_sheet_id) < ctx.workbook()->sheet_count()) {
    *out_ctx = out_ctx->with_name_scope_sheet(def->local_sheet_id);
  }
  return root;
}

const parser::AstNode& whole_axis_reference_node(const parser::AstNode& node, Arena& arena, const EvalContext& ctx) {
  constexpr std::uint32_t kNameChainDepth = 32U;
  const parser::AstNode& bound = resolve_name_ast(node, ctx.name_env());
  const Workbook* wb = ctx.workbook();
  const bool local_name = node.kind() == parser::NodeKind::NameRef && node.as_name_sheet().empty() &&
                          ctx.name_env() != nullptr && ctx.name_env()->lookup(node.as_name()) != nullptr;
  if (wb == nullptr || local_name) {
    return bound;
  }
  const DefinedNameTable::BodyReadScope reading(wb->defined_name_table());
  const parser::AstNode* at = &bound;
  EvalContext scope = ctx;
  for (std::uint32_t depth = 0; depth < kNameChainDepth; ++depth) {
    const DefinedName* def = nullptr;
    if (parser::is_self_book_name_ref(*at)) {
      def = find_self_book_defined_name(*wb, at->as_external_ref_name());
    } else if (at->kind() == parser::NodeKind::NameRef) {
      def = at->as_name_sheet().empty() ? find_defined_name(scope, at->as_name())
                                        : find_sheet_defined_name(*wb, at->as_name_sheet(), at->as_name());
    } else {
      parser::Reference lhs{};
      parser::Reference rhs{};
      if (at == &bound || !reference_endpoint_pair(*at, &lhs, &rhs, ctx)) {
        return bound;
      }
      const Expected<DeclaredRect, ErrorCode> rect = declared_rect(lhs, rhs);
      const bool spans = rect && (rect.value().rows() == Sheet::kMaxRows || rect.value().cols() == Sheet::kMaxCols);
      return spans ? *at : bound;
    }
    at = def != nullptr ? wb->defined_name_table().parsed_body(*def, &parse_name_body) : nullptr;
    at = at != nullptr ? name_body_in(*at, arena, ctx) : nullptr;
    if (at == nullptr) {
      return bound;
    }
    if (def->local_sheet_id >= 0 && static_cast<std::size_t>(def->local_sheet_id) < wb->sheet_count()) {
      scope = scope.with_name_scope_sheet(def->local_sheet_id);
    }
  }
  return bound;
}

namespace {

// Evaluates a prepared body `root` in its context `def_ctx`.
Value evaluate_body(const parser::AstNode& root, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& def_ctx) {
  // A range-shaped body (e.g. `Sheet1!$A$1:$A$5`) must surface as a
  // `Value::Array` so range-aware consumers (`SUM`, `COUNT`, `VLOOKUP`, ...)
  // and the spill committer pick up its full shape instead of collapsing it to
  // the scalar `eval_node` would produce via implicit intersection. This mirrors
  // how `INDIRECT` returns a range as an array. Scalar bodies (including a
  // single-cell `Ref`) keep the scalar `eval_node` path.
  if (is_range_shaped_ast(root)) {
    return eval_node_as_array(root, arena, registry, def_ctx);
  }
  return eval_node(root, arena, registry, def_ctx);
}

// Evaluates the body of the already-located definition `def` in `ctx`.
Value evaluate_defined_name(const DefinedName* def, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  DefinedNameFrame frame;
  EvalContext def_ctx = ctx;
  ErrorCode err = ErrorCode::Name;
  const parser::AstNode* root = prepare_defined_name_body(def, arena, ctx, &frame, &def_ctx, &err);
  if (root == nullptr) {
    return Value::error(err);
  }
  return evaluate_body(*root, arena, registry, def_ctx);
}

// `evaluate_defined_name` keeping a whole column / row at its declared size. A
// reference or expression body reads through `eval_node_shaped`; the other
// range-shaped bodies (reference-returning calls, array literals, spill
// references) and a bounded rectangle keep the `Value` reading.
Shaped evaluate_defined_name_shaped(const DefinedName* def, Arena& arena, const FunctionRegistry& registry,
                                    const EvalContext& ctx) {
  DefinedNameFrame frame;
  EvalContext def_ctx = ctx;
  ErrorCode err = ErrorCode::Name;
  const parser::AstNode* root = prepare_defined_name_body(def, arena, ctx, &frame, &def_ctx, &err);
  if (root == nullptr) {
    return Shaped{Value::error(err), nullptr};
  }
  bool shaped = false;
  switch (root->kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::ExternalRef:
    case parser::NodeKind::BinaryOp:
    case parser::NodeKind::UnaryOp:
      shaped = true;
      break;
    case parser::NodeKind::RangeOp: {
      parser::Reference lhs{};
      parser::Reference rhs{};
      if (reference_endpoint_pair(*root, &lhs, &rhs, ctx)) {
        const Expected<DeclaredRect, ErrorCode> rect = declared_rect(lhs, rhs);
        shaped = rect && (rect.value().rows() == Sheet::kMaxRows || rect.value().cols() == Sheet::kMaxCols);
      }
      break;
    }
    default:
      break;
  }
  if (shaped) {
    return eval_node_shaped(*root, arena, registry, def_ctx);
  }
  if (is_range_shaped_ast(*root)) {
    const Value v = eval_node_as_array(*root, arena, registry, def_ctx);
    // A one-cell reference body reads as that cell's value; an array constant stays an array.
    if (root->kind() != parser::NodeKind::ArrayLiteral && v.is_array() && v.as_array()->rows == 1U &&
        v.as_array()->cols == 1U) {
      return Shaped{v.as_array()->cells[0], nullptr};
    }
    return Shaped{v, nullptr};
  }
  return Shaped{eval_node(*root, arena, registry, def_ctx), nullptr};
}

// `evaluate_defined_name` reading a body that may evaluate to a reference, a LAMBDA call included, through
// `eval_node_ref`.
Value evaluate_defined_name_ref(const DefinedName* def, Arena& arena, const FunctionRegistry& registry,
                                const EvalContext& ctx) {
  DefinedNameFrame frame;
  EvalContext def_ctx = ctx;
  ErrorCode err = ErrorCode::Name;
  const parser::AstNode* root = prepare_defined_name_body(def, arena, ctx, &frame, &def_ctx, &err);
  if (root == nullptr) {
    return Value::error(err);
  }
  if (evaluates_to_reference(*root) ||
      (root->kind() == parser::NodeKind::Call && calls_user_function(root->as_call_name(), registry, def_ctx))) {
    return eval_node_ref(*root, arena, registry, def_ctx);
  }
  return evaluate_body(*root, arena, registry, def_ctx);
}

// What a call `def(...)` invokes. A body denoting a reference is `#REF!`: a local reference, a 3-D span or a
// reference-returning call, and another book's cell or area too, although its plain use reads the cached value.
Value evaluate_defined_name_callee(const DefinedName* def, Arena& arena, const FunctionRegistry& registry,
                                   const EvalContext& ctx) {
  DefinedNameFrame frame;
  EvalContext def_ctx = ctx;
  ErrorCode err = ErrorCode::Name;
  const parser::AstNode* root = prepare_defined_name_body(def, arena, ctx, &frame, &def_ctx, &err);
  if (root == nullptr) {
    return Value::error(err);
  }
  if (root->kind() == parser::NodeKind::ExternalRef && !root->as_external_ref_sheet().empty() &&
      root->as_external_ref_name().empty()) {
    return Value::error(ErrorCode::Ref);
  }
  if (evaluates_to_reference(*root)) {
    const Value ref = eval_node_ref(*root, arena, registry, def_ctx);
    return ref.is_ref() ? Value::error(ErrorCode::Ref) : ref;
  }
  return eval_node(*root, arena, registry, def_ctx);
}

}  // namespace

namespace {

// The outcome of locating a name: the definition to evaluate, or (`resolved`)
// the final value when no definition applies.
struct NameLookup {
  const DefinedName* def = nullptr;
  bool resolved = false;
  Value value = Value::blank();
};

NameLookup unresolved_name(ErrorCode code) {
  NameLookup lookup;
  lookup.resolved = true;
  lookup.value = Value::error(code);
  return lookup;
}

NameLookup lookup_name(std::string_view name, const EvalContext& ctx) {
  if (ctx.workbook() == nullptr) {
    return unresolved_name(ErrorCode::Name);
  }
  NameLookup lookup;
  lookup.def = find_defined_name(ctx, name);
  return lookup;
}

NameLookup lookup_self_book_name(std::string_view name, const EvalContext& ctx) {
  const Workbook* wb = ctx.workbook();
  if (wb == nullptr) {
    return unresolved_name(ErrorCode::Name);
  }
  NameLookup lookup;
  lookup.def = find_self_book_defined_name(*wb, name);
  return lookup;
}

NameLookup lookup_sheet_name(std::string_view sheet, std::string_view name, const EvalContext& ctx) {
  const Workbook* wb = ctx.workbook();
  if (wb == nullptr || wb->sheet_index_by_name(sheet) >= wb->sheet_count()) {
    return unresolved_name(ErrorCode::Name);
  }
  NameLookup lookup;
  lookup.def = find_sheet_defined_name(*wb, sheet, name);
  return lookup;
}

// `v` with a LAMBDA it holds copied and marked as read from a defined name.
Value named_lambda(const Value& v, Arena& arena) {
  if (!v.is_lambda() || v.as_lambda()->named) {
    return v;
  }
  auto* copy = arena.create<LambdaValue>(*v.as_lambda());
  if (copy == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  copy->named = true;
  return Value::lambda(copy);
}

// A name's body is evaluated in its own context: its lifts never mark the
// caller's group values, and a LAMBDA it yields is marked as named.
Value evaluate_lookup(const NameLookup& lookup, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  if (lookup.resolved) {
    return lookup.value;
  }
  const ScopedElementLiftIsolation lift_scope;
  return named_lambda(evaluate_defined_name(lookup.def, arena, registry, ctx), arena);
}

Value evaluate_lookup_ref(const NameLookup& lookup, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  if (lookup.resolved) {
    return lookup.value;
  }
  const ScopedElementLiftIsolation lift_scope;
  return named_lambda(evaluate_defined_name_ref(lookup.def, arena, registry, ctx), arena);
}

Shaped evaluate_lookup_shaped(const NameLookup& lookup, Arena& arena, const FunctionRegistry& registry,
                              const EvalContext& ctx) {
  if (lookup.resolved) {
    return Shaped{lookup.value, nullptr};
  }
  const ScopedElementLiftIsolation lift_scope;
  Shaped out = evaluate_defined_name_shaped(lookup.def, arena, registry, ctx);
  out.value = named_lambda(out.value, arena);
  return out;
}

}  // namespace

Value resolve_defined_name(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  return evaluate_lookup(lookup_name(name, ctx), arena, registry, ctx);
}

Value resolve_self_book_defined_name(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                     const EvalContext& ctx) {
  return evaluate_lookup(lookup_self_book_name(name, ctx), arena, registry, ctx);
}

Value resolve_sheet_defined_name(std::string_view sheet, std::string_view name, Arena& arena,
                                 const FunctionRegistry& registry, const EvalContext& ctx) {
  return evaluate_lookup(lookup_sheet_name(sheet, name, ctx), arena, registry, ctx);
}

Value resolve_defined_name_ref(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx) {
  return evaluate_lookup_ref(lookup_name(name, ctx), arena, registry, ctx);
}

Value resolve_defined_name_callee(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                  const EvalContext& ctx) {
  const NameLookup lookup = lookup_name(name, ctx);
  if (lookup.resolved) {
    return lookup.value;
  }
  const ScopedElementLiftIsolation lift_scope;
  return named_lambda(evaluate_defined_name_callee(lookup.def, arena, registry, ctx), arena);
}

Value resolve_self_book_defined_name_ref(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                         const EvalContext& ctx) {
  return evaluate_lookup_ref(lookup_self_book_name(name, ctx), arena, registry, ctx);
}

Value resolve_sheet_defined_name_ref(std::string_view sheet, std::string_view name, Arena& arena,
                                     const FunctionRegistry& registry, const EvalContext& ctx) {
  return evaluate_lookup_ref(lookup_sheet_name(sheet, name, ctx), arena, registry, ctx);
}

Shaped resolve_defined_name_shaped(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                   const EvalContext& ctx) {
  return evaluate_lookup_shaped(lookup_name(name, ctx), arena, registry, ctx);
}

Shaped resolve_self_book_defined_name_shaped(std::string_view name, Arena& arena, const FunctionRegistry& registry,
                                             const EvalContext& ctx) {
  return evaluate_lookup_shaped(lookup_self_book_name(name, ctx), arena, registry, ctx);
}

Shaped resolve_sheet_defined_name_shaped(std::string_view sheet, std::string_view name, Arena& arena,
                                         const FunctionRegistry& registry, const EvalContext& ctx) {
  return evaluate_lookup_shaped(lookup_sheet_name(sheet, name, ctx), arena, registry, ctx);
}

}  // namespace eval
}  // namespace formulon
