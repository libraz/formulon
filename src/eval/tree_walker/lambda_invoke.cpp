//
// Runtime invocation of `LambdaValue`s: parameter binding, the arity and
// lambda-depth rules, callable resolution for the lazy lambda helpers, and
// reference resolution through a lambda body. The public contract is declared
// in `tree_walker/dispatch.h`.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/element_lift_scope.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/lambda_value.h"
#include "eval/lazy_impls.h"
#include "eval/name_env.h"
#include "eval/omitted_arg.h"
#include "eval/reference/deref.h"
#include "eval/tree_walker/depth_guard.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

// Builds the eta-expansion of the built-in `name` at `arity`:
// `LAMBDA(p1, ..., pn, name(p1, ..., pn))`. The parameter names cannot be
// spelled in a formula, so the body can only ever see its own arguments.
// Returns nullptr on arena exhaustion.
const LambdaValue* eta_expand(std::string_view name, std::uint32_t arity, Arena& arena) {
  std::string_view* params = nullptr;
  const parser::AstNode** body_args = nullptr;
  if (arity > 0U) {
    params = arena.create_array<std::string_view>(arity);
    body_args = arena.create_array<const parser::AstNode*>(arity);
    if (params == nullptr || body_args == nullptr) {
      return nullptr;
    }
  }
  for (std::uint32_t i = 0; i < arity; ++i) {
    params[i] = arena.intern("@" + std::to_string(i + 1U));
    body_args[i] = parser::make_name_ref(arena, params[i]);
    if (params[i].empty() || body_args[i] == nullptr) {
      return nullptr;
    }
  }
  const parser::AstNode* body = parser::make_call(arena, name, body_args, arity);
  auto* lv = arena.create<LambdaValue>();
  if (body == nullptr || lv == nullptr) {
    return nullptr;
  }
  lv->params = params;
  lv->param_count = arity;
  lv->optional_count = 0U;
  lv->body = body;
  lv->captured_env = nullptr;
  lv->eta_expanded = true;
  return lv;
}

// The lambda a call of `lv` with `arity` arguments runs: `lv` itself, or the
// eta-expansion of the built-in a function value names. Null on arena
// exhaustion.
const LambdaValue* at_arity(const LambdaValue* lv, std::uint32_t arity, Arena& arena) {
  return lv->builtin.empty() ? lv : eta_expand(lv->builtin, arity, arena);
}

// True when a call with `arity` arguments fits `lv`: trailing `[optional]`
// parameters may stay unbound.
bool lambda_accepts_arity(const LambdaValue* lv, std::uint32_t arity) {
  const std::uint32_t required = lv->param_count - lv->optional_count;
  return arity >= required && arity <= lv->param_count;
}

// Entry to a lambda call: holds a lambda-depth slot for its lifetime and
// resolves the lambda to run. The depth cap fires before any arity check so a
// runaway self-recursion (e.g. `LAMBDA(n, f(n+1))`) cannot keep extending the
// call stack on its own dime. See `kMaxLambdaDepth` for rationale.
class LambdaCall {
 public:
  LambdaCall(const LambdaValue* lv, std::uint32_t arity, bool args_missing, Arena& arena, const EvalContext& ctx)
      : guard_(ctx.lambda_depth_counter(), kMaxLambdaDepth) {
    if (lv == nullptr || args_missing) {
      error_ = ErrorCode::Value;
      return;
    }
    if (guard_.exceeded()) {
      note_unknown_error_origin();
      error_ = ErrorCode::Num;
      return;
    }
    lv_ = at_arity(lv, arity, arena);
    if (lv_ == nullptr) {
      error_ = ErrorCode::Num;
    }
  }

  // The error the call surfaces instead of running, if any.
  std::optional<ErrorCode> error() const { return error_; }
  const LambdaValue* lambda() const { return lv_; }

 private:
  EvalDepthGuard guard_;
  const LambdaValue* lv_ = nullptr;
  std::optional<ErrorCode> error_;
};

// Evaluates each call-site argument into `*args` by the binding rule.
void evaluate_call_args(const parser::AstNode* const* call_args, std::uint32_t arity, Arena& arena,
                        const FunctionRegistry& registry, const EvalContext& ctx, std::vector<Value>* args) {
  args->reserve(arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    args->push_back(eval_binding_source(*call_args[i], arena, registry, ctx));
  }
}

// How a call binds its parameters: plainly; every one as a lift element (a lambda helper's callback);
// or, at an unnamed LAMBDA's call site, each one whose bound value is not an array as a lift element.
enum class ParamBinding : std::uint8_t { kPlain, kHelperElements, kCallSite };

// Binds `lv`'s parameters for a call into `*out`; the error a call surfaces
// instead when the arity does not fit or the lambda has no body.
// `syntax_args` is the call site's argument AST, consulted for one thing
// only: telling a syntactically omitted slot (`f(1, , 3)`) from a supplied
// one.
std::optional<ErrorCode> bind_lambda_params(const LambdaValue* lv, std::uint32_t arity, const Value* args,
                                            const parser::AstNode* const* syntax_args, ParamBinding binding,
                                            Arena& arena, NameEnv* out) {
  if (!lambda_accepts_arity(lv, arity)) {
    return ErrorCode::Value;
  }
  if (lv->body == nullptr) {
    return ErrorCode::Name;
  }
  NameEnv& env = *out;
  if (lv->captured_env != nullptr) {
    env = *lv->captured_env;
  }
  for (std::uint32_t i = 0; i < arity; ++i) {
    // `f(1, , 3)` supplies the slot syntactically and omits its value, and
    // Excel treats that as omitted wherever it appears -- leading, middle
    // or trailing -- not only past the end of the argument list. Binding
    // it as an ordinary blank would give the body the right number (an
    // omitted slot arithmetic-coerces to 0 either way) while telling
    // ISOMITTED the wrong thing, which is the whole of what that function
    // is for. Only the AST can answer this: by the time the argument is a
    // Value, an omitted slot and a blank cell are the same blank.
    const parser::AstNode* syntax = (syntax_args != nullptr) ? syntax_args[i] : nullptr;
    if (syntax != nullptr && is_omitted_arg(*syntax)) {
      env = env.extend_omitted(lv->params[i], arena);
      continue;
    }
    const Value bound = read_whole_element(args[i]);
    const bool lift = binding == ParamBinding::kHelperElements ||
                      (binding == ParamBinding::kCallSite && !lv->named && !bound.is_array());
    env = lift ? env.extend_lift_element(lv->params[i], bound, arena) : env.extend(lv->params[i], bound, arena);
  }
  for (std::uint32_t i = arity; i < lv->param_count; ++i) {
    env = env.extend_omitted(lv->params[i], arena);
  }
  return std::nullopt;
}

EvalContext lambda_body_context(const LambdaValue* lv, const NameEnv& env, const EvalContext& ctx) {
  EvalContext body_ctx = ctx.with_name_env(&env);
  if (lv->name_scope_sheet >= 0) {
    body_ctx = body_ctx.with_name_scope_sheet(lv->name_scope_sheet);
  }
  return body_ctx;
}

// `eval_node` of `body`, noting in `*is_ref` whether it denoted a reference before the read. Out of line so
// its locals stay off the frame of a recursive lambda's every level.
[[gnu::noinline]] Value eval_body_noting_ref(const parser::AstNode& body, Arena& arena,
                                             const FunctionRegistry& registry, const EvalContext& ctx, bool* is_ref) {
  const Value v = eval_node_ref(body, arena, registry, ctx);
  *is_ref = v.is_ref();
  if (!v.is_ref()) {
    return v;
  }
  // The walker's read of an escaping reference: a 3-D span is #VALUE!, any other is dereferenced.
  if (v.ref_form() == RefForm::kSpan3D) {
    return Value::error(ErrorCode::Value);
  }
  Shaped read = deref_shaped(v, arena, registry, ctx, ReadCount::kCounted);
  read.value = contain_escape(read.value);
  return densify(read, arena);
}

Value invoke_lambda_values_impl(const LambdaValue* lv, std::uint32_t arity, const Value* args,
                                const parser::AstNode* const* ast_args, const parser::AstNode* const* syntax_args,
                                Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                                bool* result_is_ref, LambdaParams params) {
  // An argument that comes with a reference AST binds as that reference.
  std::vector<Value> bound;
  if (ast_args != nullptr) {
    bound.assign(args, args + arity);
    for (std::uint32_t i = 0; i < arity; ++i) {
      if (ast_args[i] != nullptr && evaluates_to_reference(*ast_args[i])) {
        bound[i] = eval_node_ref(*ast_args[i], arena, registry, ctx);
      }
    }
    args = bound.data();
  }
  NameEnv env;
  const ParamBinding binding = params == LambdaParams::kHelperElements && !lv->eta_expanded
                                   ? ParamBinding::kHelperElements
                                   : ParamBinding::kPlain;
  if (const std::optional<ErrorCode> err = bind_lambda_params(lv, arity, args, syntax_args, binding, arena, &env)) {
    return Value::error(*err);
  }
  const EvalContext body_ctx = lambda_body_context(lv, env, ctx);
  const ScopedElementLiftIsolation lift_scope(lv->named);
  if (result_is_ref != nullptr) {
    return eval_body_noting_ref(*lv->body, arena, registry, body_ctx, result_is_ref);
  }
  return eval_node(*lv->body, arena, registry, body_ctx);
}

}  // namespace

Value invoke_lambda_values(const LambdaValue* lv, std::uint32_t arity, const Value* args, Arena& arena,
                           const FunctionRegistry& registry, const EvalContext& ctx) {
  return invoke_lambda_values_with_ast(lv, arity, args, /*ast_args=*/nullptr, arena, registry, ctx);
}

Value invoke_lambda_values_with_ast(const LambdaValue* lv, std::uint32_t arity, const Value* args,
                                    const parser::AstNode* const* ast_args, Arena& arena,
                                    const FunctionRegistry& registry, const EvalContext& ctx, bool* result_is_ref,
                                    LambdaParams params) {
  const LambdaCall call(lv, arity, arity != 0U && args == nullptr, arena, ctx);
  if (call.error()) {
    return Value::error(*call.error());
  }
  return invoke_lambda_values_impl(call.lambda(), arity, args, ast_args, /*syntax_args=*/nullptr, arena, registry, ctx,
                                   result_is_ref, params);
}

const parser::AstNode* array_literal_ast(const ArrayValue* arr, Arena& arena) {
  // `make_array_literal` requires rows / cols >= 1.
  if (arr == nullptr || arr->rows == 0U || arr->cols == 0U) {
    return nullptr;
  }
  const std::size_t total = static_cast<std::size_t>(arr->rows) * static_cast<std::size_t>(arr->cols);
  const parser::AstNode** children = arena.create_array<const parser::AstNode*>(total);
  if (children == nullptr) {
    return nullptr;
  }
  for (std::size_t i = 0; i < total; ++i) {
    parser::AstNode* lit = parser::make_literal(arena, arr->cells[i]);
    if (lit == nullptr) {
      return nullptr;
    }
    children[i] = lit;
  }
  return parser::make_array_literal(arena, arr->rows, arr->cols, children);
}

namespace {

// Evaluates the call-site arguments in the caller's scope and binds them to
// `lv`'s parameters in `*env`; the error the call surfaces instead when the
// arity does not fit (checked before any argument runs) or binding fails.
std::optional<ErrorCode> bind_call_site(const LambdaValue* lv, std::uint32_t arity,
                                        const parser::AstNode* const* call_args, Arena& arena,
                                        const FunctionRegistry& registry, const EvalContext& ctx, NameEnv* env) {
  if (!lambda_accepts_arity(lv, arity)) {
    return ErrorCode::Value;
  }
  std::vector<Value> args;
  evaluate_call_args(call_args, arity, arena, registry, ctx, &args);
  return bind_lambda_params(lv, arity, args.empty() ? nullptr : args.data(), call_args, ParamBinding::kCallSite, arena,
                            env);
}

// A lambda is callable by a helper when it accepts `call_arity` arguments
// (trailing `[optional]` params may stay unbound) and carries a body. A
// function value is callable at any arity; the built-in judges it when run.
const LambdaValue* check_callable(const LambdaValue* lv, std::uint32_t call_arity, Arena& arena, Value* out_err) {
  if (!lv->builtin.empty()) {
    const LambdaValue* expanded = at_arity(lv, call_arity, arena);
    if (expanded == nullptr) {
      *out_err = Value::error(ErrorCode::Num);
    }
    return expanded;
  }
  if (!lambda_accepts_arity(lv, call_arity)) {
    *out_err = Value::error(ErrorCode::Value);
    return nullptr;
  }
  if (lv->body == nullptr) {
    *out_err = Value::error(ErrorCode::Name);
    return nullptr;
  }
  return lv;
}

}  // namespace

const LambdaValue* resolve_callable(const parser::AstNode& arg, std::uint32_t call_arity, Arena& arena,
                                    const FunctionRegistry& registry, const EvalContext& ctx, Value* out_err) {
  // A bare built-in name evaluates to a function value like any LAMBDA.
  const Value v = eval_node(arg, arena, registry, ctx);
  // A cell holding an error is no function: #VALUE!, not the error itself.
  if (v.is_error() && arg.kind() == parser::NodeKind::Ref) {
    *out_err = Value::error(ErrorCode::Value);
    return nullptr;
  }
  return resolve_callable_value(v, call_arity, arena, out_err);
}

const LambdaValue* resolve_callable_value(const Value& v, std::uint32_t call_arity, Arena& arena, Value* out_err) {
  if (v.is_error()) {
    *out_err = v;
    return nullptr;
  }
  if (!v.is_lambda()) {
    *out_err = Value::error(ErrorCode::Value);
    return nullptr;
  }
  return check_callable(v.as_lambda(), call_arity, arena, out_err);
}

Value invoke_lambda(const LambdaValue* lv, std::uint32_t arity, const parser::AstNode* const* call_args, Arena& arena,
                    const FunctionRegistry& registry, const EvalContext& ctx) {
  const LambdaCall call(lv, arity, arity != 0U && call_args == nullptr, arena, ctx);
  if (call.error()) {
    return Value::error(*call.error());
  }
  NameEnv env;
  if (const std::optional<ErrorCode> err =
          bind_call_site(call.lambda(), arity, call_args, arena, registry, ctx, &env)) {
    return Value::error(*err);
  }
  // The body's result as it is: a `Ref` when the body denotes one.
  const ScopedElementLiftIsolation lift_scope(call.lambda()->named);
  return eval_node_ref(*call.lambda()->body, arena, registry, lambda_body_context(call.lambda(), env, ctx));
}

Value apply_callee(const Value& callee, std::uint32_t arity, const parser::AstNode* const* call_args, Arena& arena,
                   const FunctionRegistry& registry, const EvalContext& ctx) {
  if (callee.is_lambda()) {
    return invoke_lambda(callee.as_lambda(), arity, call_args, arena, registry, ctx);
  }
  if (callee.is_error()) {
    return callee;
  }
  if (callee.is_ref() || callee.is_boolean()) {
    return Value::error(ErrorCode::Ref);
  }
  if (!callee.is_array()) {
    return Value::error(ErrorCode::Value);
  }
  const std::uint32_t rows = callee.as_array_rows();
  const std::uint32_t cols = callee.as_array_cols();
  Value* cells = nullptr;
  ArrayValue* array = allocate_derived_array_value(rows, cols, arena, cells);
  if (array == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::uint32_t i = 0; i < rows * cols; ++i) {
    cells[i] = Value::error(ErrorCode::Value);
  }
  return Value::array(array);
}

}  // namespace eval
}  // namespace formulon
