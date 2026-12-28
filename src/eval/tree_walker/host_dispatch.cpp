//
// Host-function call path of the tree-walk evaluator: callee lookup in the
// workbook's host function table, argument marshalling and the callback call.

#include <cassert>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/recalc_engine.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/tail_array.h"
#include "eval/tree_walker/broadcast.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker/dispatch_internal.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// A reference of more than one area: a union of several areas or a 3-D span.
bool names_several_areas(const RefView& view) {
  if (view.form == RefForm::kSpan3D) {
    return true;
  }
  return view.form == RefForm::kUnion &&
         (view.area_count > 1U || (view.area_count == 1U && view.areas[0].sheet_first != view.areas[0].sheet_last));
}

// A VALUE or ARRAY argument: its value, a whole column / row kept as a `TailArray`.
HostInput host_value_input(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  HostInput in;
  in.kind = HostInputKind::kValue;
  if (!evaluates_to_reference(arg)) {
    in.value = eval_node_shaped(arg, arena, registry, ctx);
    return in;
  }
  const Value v = eval_node_ref(arg, arena, registry, ctx);
  if (!v.is_ref()) {
    in.value.value = v;
  } else if (names_several_areas(v.as_ref())) {
    in.kind = HostInputKind::kMultiArea;
  } else {
    in.value = deref_shaped(v, arena, registry, ctx, ReadCount::kCounted);
  }
  return in;
}

// A REFERENCE argument: one area per sheet of each area of the reference, with
// the values it holds (a whole column / row: its populated head). A value, an
// error, an external reference or a grid of references is passed as a value,
// which the call refuses. `areas` keeps the areas for the call.
HostInput host_reference_input(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, std::vector<HostArea>* areas) {
  HostInput in;
  in.kind = HostInputKind::kValue;
  const Value v = eval_node_ref(arg, arena, registry, ctx);
  if (!v.is_ref()) {
    in.value.value = v;
    return in;
  }
  const RefView view = v.as_ref();
  const std::optional<std::uint32_t> home = ctx.current_sheet_index();
  if (view.book != 0U || view.form == RefForm::kGrid || !home.has_value()) {
    in.value.value = Value::error(ErrorCode::Value);
    return in;
  }
  const Workbook& wb = *ctx.workbook();
  for (std::uint32_t a = 0; a < view.area_count; ++a) {
    const RefArea& area = view.areas[a];
    const bool homed = area.sheet_first == RefArea::kHomeSheet;
    const std::uint32_t first = homed ? *home : area.sheet_first;
    const std::uint32_t last = homed ? *home : area.sheet_last;
    for (std::uint32_t sheet = first; sheet <= last; ++sheet) {
      RefArea one = area;
      one.sheet_first = static_cast<std::uint16_t>(sheet);
      one.sheet_last = static_cast<std::uint16_t>(sheet);
      const Shaped read = deref_shaped(make_union_ref(arena, &one, 1U), arena, registry, ctx, ReadCount::kCounted);
      HostArea out;
      out.sheet_index = sheet;
      out.sheet_name = wb.sheet(sheet).name();
      out.row_first = area.row_first;
      out.col_first = area.col_first;
      out.row_last = area.row_last;
      out.col_last = area.col_last;
      const ArrayView cells_view = shaped_view(read);
      out.value_rows = cells_view.rows;
      out.value_cols = cells_view.cols;
      out.values = cells_view.cells;
      if (cells_view.cells == &read.value) {
        out.values = arena.create<Value>(read.value);
        if (out.values == nullptr) {
          in.value.value = Value::error(ErrorCode::Num);
          return in;
        }
      }
      areas->push_back(out);
    }
  }
  in.kind = HostInputKind::kReference;
  in.areas = areas->data();
  in.area_count = static_cast<std::uint32_t>(areas->size());
  return in;
}

}  // namespace

// Resolves the callee as a registered host function.
const HostFunctionEntry* called_host_function(const EvalContext& ctx, std::string_view written) {
  const Workbook* wb = ctx.workbook();
  return wb != nullptr ? wb->find_called_host_function(written) : nullptr;
}

// Evaluates the arguments as declared and invokes the host callback.
Value dispatch_host_call(const parser::AstNode* const* args, std::uint32_t arity, const HostFunctionEntry& entry,
                         Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const HostFunctionSpec& spec = entry.spec;
  if (!spec.accepts_arg_count(arity)) {
    return Value::error(ErrorCode::Value);
  }
  std::vector<HostInput> inputs(arity);
  std::vector<std::vector<HostArea>> areas(arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = *args[i];
    if (is_omitted_arg(arg)) {
      continue;
    }
    inputs[i] = spec.param_kind(i) == HostParamKind::kReference
                    ? host_reference_input(arg, arena, registry, ctx, &areas[i])
                    : host_value_input(arg, arena, registry, ctx);
  }
  const std::optional<std::uint32_t> home = ctx.current_sheet_index();
  const HostEvalScope* scope = HostEvalScope::current();
  const bool at_stored_cell = ctx.stored_formula_cell() && ctx.has_formula_cell();
  assert(scope == nullptr || !scope->owns_cell() || !at_stored_cell ||
         scope->owns_cell(ctx.current_sheet(), ctx.formula_row(), ctx.formula_col()));
  std::optional<HostCaller> caller;
  if (spec.mode == HostFunctionMode::kSync && at_stored_cell && home.has_value() &&
      (scope == nullptr || !scope->substitution())) {
    caller = HostCaller{*home, ctx.formula_row(), ctx.formula_col()};
  }
  const Workbook& wb = *ctx.workbook();
  const bool allow_claim = at_stored_cell && home.has_value() && scope != nullptr && !scope->substitution() &&
                           scope->owns_cell(ctx.current_sheet(), ctx.formula_row(), ctx.formula_col());
  const HostCallResult result = call_host_function(entry, wb.date1904(), inputs.data(), arity, caller,
                                                   &wb.picture_table(), wb.host_tokens(), allow_claim, arena);
  if (result.failures != 0U) {
    const std::string cell =
        ctx.has_formula_cell() ? a1::encode_a1(ctx.formula_row(), ctx.formula_col()) : std::string();
    const std::string_view sheet = ctx.current_sheet() != nullptr ? ctx.current_sheet()->name() : std::string_view();
    wb.recalc_engine().host_failure_log().note(spec.name, sheet, cell, result.failures, result.first_failure_message);
  }
  return result.value;
}

Value dispatch_external_name_call(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                                  const EvalContext& ctx) {
  if (ctx.whole_axis_scope() != nullptr) {
    return dispatch_external_name_call(node, arena, registry, ctx.with_whole_axis_scope(nullptr));
  }
  const HostFunctionEntry* host = called_host_function(ctx, node.as_lambda_call_callee().as_external_ref_name());
  if (host == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return dispatch_host_call(node.as_lambda_call_args(), node.as_lambda_call_arity(), *host, arena, registry, ctx);
}

}  // namespace eval
}  // namespace formulon
