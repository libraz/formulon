//
// Implementation of the INDIRECT lazy impl. The textual A1 -> rectangle
// decoder lives in `reference/common.cpp`; this TU reads names and table
// references in the text and builds the reference.

#include "eval/reference/indirect.h"

#include <string>
#include <string_view>

#include "defined_name.h"
#include "eval/builtin_names.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/eval_context.h"
#include "eval/lazy_impls.h"
#include "eval/reference/common.h"
#include "eval/reference/ref_value.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

bool is_plain_reference(const parser::AstNode& node) {
  const auto is_ref = [](const parser::AstNode& n) { return n.kind() == parser::NodeKind::Ref; };
  return is_ref(node) || node.kind() == parser::NodeKind::StructuredRef ||
         (node.kind() == parser::NodeKind::RangeOp && node.as_range_arity() == 2U && is_ref(node.as_range_operand(0)) &&
          is_ref(node.as_range_operand(1)));
}

Value one_area_or_ref_error(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  const Value ref = eval_node_ref(node, arena, registry, ctx);
  if (ref.is_ref() && ref.as_ref().form == RefForm::kArea && ref.as_ref().book == 0U) {
    return ref.with_ref_dynamic();
  }
  return Value::error(ErrorCode::Ref);
}

// The area the defined name `def` stands for. Only a body written as a reference names one: another name or a
// formula is #REF! even when it evaluates to a reference.
Value defined_name_area(const DefinedName* def, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  DefinedNameFrame frame{};
  EvalContext body_ctx = ctx;
  ErrorCode err = ErrorCode::Ref;
  // INDIRECT reads a relative body as seen from A1, not from the calling cell.
  const parser::AstNode* body =
      prepare_defined_name_body(def, arena, ctx.with_formula_cell(0U, 0U), &frame, &body_ctx, &err);
  if (body == nullptr) {
    return Value::error(ErrorCode::Ref);
  }
  return is_plain_reference(*body) ? one_area_or_ref_error(*body, arena, registry, body_ctx)
                                   : Value::error(ErrorCode::Ref);
}

// Reads `text` as a defined name (`Rate`, `Sheet1!Rate`) or a table reference (`Table1`, `Table1[Qty]`).
Value named_reference(std::string_view text, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  if (ctx.workbook() == nullptr || text.front() == '(' || text.front() == ' ') {
    return Value::error(ErrorCode::Ref);
  }
  std::string source = "=";
  source.append(text);
  const parser::AstNode* node = parse_formula_entry(arena.intern(source), arena);
  if (node == nullptr) {
    return Value::error(ErrorCode::Ref);
  }
  if (node->kind() == parser::NodeKind::StructuredRef) {
    return one_area_or_ref_error(*node, arena, registry, ctx.with_name_env(nullptr));
  }
  if (node->kind() != parser::NodeKind::NameRef) {
    return Value::error(ErrorCode::Ref);
  }
  const std::string_view sheet = node->as_name_sheet();
  const DefinedName* def = sheet.empty() ? find_defined_name(ctx, node->as_name())
                                         : find_sheet_defined_name(*ctx.workbook(), sheet, node->as_name());
  if (def == nullptr && sheet.empty()) {
    // A bare table name is its data body, `Table1[]`.
    source.append("[]");
    const parser::AstNode* table = parse_formula_entry(arena.intern(source), arena);
    return table != nullptr && table->kind() == parser::NodeKind::StructuredRef
               ? one_area_or_ref_error(*table, arena, registry, ctx.with_name_env(nullptr))
               : Value::error(ErrorCode::Ref);
  }
  return defined_name_area(def, arena, registry, ctx);
}

}  // namespace

Value eval_indirect_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  refs_internal::IndirectReference indirect{};
  Value error = Value::error(ErrorCode::Value);
  std::string_view unread;
  if (!refs_internal::resolve_indirect_reference(call, arena, registry, ctx, &indirect, &error, &unread)) {
    return unread.empty() ? error : named_reference(unread, arena, registry, ctx);
  }
  // The reference itself; reading it as values is the dereference's job, which records the read.
  // Whole-column (`A:A`) and whole-row (`1:1`) text names a whole-axis rectangle.
  const DeclaredRect rect{indirect.top_row, indirect.bottom_row, indirect.left_col, indirect.right_col,
                          /*whole_axis=*/indirect.is_full_col || indirect.is_full_row};
  return make_rect_ref(indirect.sheet, rect, RefOrigin::kDerived, arena, ctx).with_ref_dynamic();
}

}  // namespace eval
}  // namespace formulon
