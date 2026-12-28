
#include "eval/dynamic_array/anchor.h"

#include <cstddef>
#include <cstdint>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/lazy_impls.h"
#include "eval/name_env_resolve.h"
#include "eval/range_resolvers.h"
#include "eval/reference/ref_value.h"
#include "eval/spill_anchor.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

namespace {

// The cell `node` evaluates to as an anchor: a one-cell reference, else `#REF!` (an anchor is never narrowed to its
// top-left corner) or the error the node gives.
bool evaluated_anchor_cell(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_row,
                           std::uint32_t* out_col, Value* out_err) {
  RefArea area{};
  const Value ref = eval_node_ref(node, arena, registry, ctx);
  if (!ref.is_ref()) {
    *out_err = ref.is_error() ? ref : Value::error(ErrorCode::Value);
    return false;
  }
  if (!one_area_of(ref, ctx, out_sheet, &area)) {
    *out_err = Value::error(ErrorCode::Ref);
    return false;
  }
  if (area.row_first != area.row_last || area.col_first != area.col_last) {
    *out_err = Value::error(ErrorCode::Ref);
    return false;
  }
  // The size of the region is the anchor's result, a read even where only the region's position is used.
  if (ref.ref_is_dynamic()) {
    ctx.note_dynamic_read(*out_sheet, ref_area_rect(area));
  }
  *out_row = area.row_first;
  *out_col = area.col_first;
  return true;
}

}  // namespace

bool resolve_spill_anchor_node(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_row,
                               std::uint32_t* out_col, Value* out_err) {
  // A LET binding is transparent here: `=LET(x, A4, SUM(x#))` anchors on
  // A4, so walk the name through to the AST it was bound to before
  // dispatching on shape.
  const parser::AstNode& target = resolve_name_ast(node, ctx.name_env());
  *out_err = Value::error(ErrorCode::Ref);
  switch (target.kind()) {
    case parser::NodeKind::Ref: {
      const parser::Reference& ref = target.as_ref();
      if (ref.is_full_col || ref.is_full_row) {
        return false;
      }
      *out_sheet = ref.sheet;
      *out_row = ref.row;
      *out_col = ref.col;
      return true;
    }
    case parser::NodeKind::SpillRef: {
      // `A1##` is not a spelling Excel accepts, but ANCHORARRAY can be
      // handed a SpillRef through a LET binding. The inner operator's own
      // anchor is the anchor.
      if (target.as_spill_ref_anchor_expr() != nullptr) {
        return resolve_spill_anchor_node(*target.as_spill_ref_anchor_expr(), arena, registry, ctx, out_sheet, out_row,
                                         out_col, out_err);
      }
      const parser::Reference& ref = target.as_spill_ref();
      *out_sheet = ref.sheet;
      *out_row = ref.row;
      *out_col = ref.col;
      return true;
    }
    case parser::NodeKind::RangeOp:
      // An area is never a spill anchor, even one equal to a spill range.
      return false;
    case parser::NodeKind::ErrorLiteral:
      // A collapsed anchor (`#REF!#`) answers with its own error.
      *out_err = Value::error(target.as_error_literal());
      return false;
    case parser::NodeKind::Literal:
      // A name bound to a reference anchors on it when it is one cell.
      if (!target.as_literal().is_ref()) {
        *out_err = Value::error(ErrorCode::Value);
        return false;
      }
      return evaluated_anchor_cell(target, arena, registry, ctx, out_sheet, out_row, out_col, out_err);
    case parser::NodeKind::NameRef:
      // A workbook name anchors on the one cell it refers to (`anc#` with `anc` = `Sheet1!$F$1`); an undefined
      // name is #NAME? and a name over several cells #REF!.
      return evaluated_anchor_cell(target, arena, registry, ctx, out_sheet, out_row, out_col, out_err);
    case parser::NodeKind::Call:
      if (!is_reference_call_name(target.as_call_name())) {
        *out_err = Value::error(ErrorCode::Value);
        return false;
      }
      // `=SUM(OFFSET(A1,0,0,2,2)#)` is `#REF!` even when A1 anchors a live spill.
      return evaluated_anchor_cell(target, arena, registry, ctx, out_sheet, out_row, out_col, out_err);
    default:
      // A shape that names no reference at all (a literal, an arithmetic
      // result). Excel refuses `1#` and `"A1"#` at entry, so it never
      // answers here; `#VALUE!` is what the argument-shape surface of every
      // other reference consumer reports.
      *out_err = Value::error(ErrorCode::Value);
      return false;
  }
}

Value eval_anchorarray_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  std::string_view sheet_name;
  std::uint32_t anchor_row = 0;
  std::uint32_t anchor_col = 0;
  Value unresolved = Value::blank();
  if (!resolve_spill_anchor_node(call.as_call_arg(0), arena, registry, ctx, &sheet_name, &anchor_row, &anchor_col,
                                 &unresolved)) {
    return unresolved;
  }
  ErrorCode err = ErrorCode::Ref;
  ArrayValue* arr = project_spill_at_anchor(sheet_name, anchor_row, anchor_col, arena, registry, ctx, &err);
  if (arr == nullptr) {
    return Value::error(err);
  }
  return Value::array(arr);
}

}  // namespace eval
}  // namespace formulon
