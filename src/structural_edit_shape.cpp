#include "structural_edit_shape.h"

#include <cstddef>
#include <cstdint>
#include <optional>

#include "auto_filter.h"
#include "eval/declared_rect.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "table.h"
#include "workbook.h"

namespace formulon {
namespace {

struct ShapeContext {
  std::optional<std::uint16_t> formula_sheet;
  std::size_t edited_sheet;
  const StructuralEdit& edit;
  const Workbook& workbook;
};

// The fate of the rectangle `[lhs : rhs]` under the edit, or nullopt for an unqualified pair with no formula
// sheet to resolve it against. A pair off the edited sheet, or one naming no rectangle, is untouched: it
// registers nothing before the edit and nothing after.
std::optional<RectFate> pair_fate(const parser::Reference& lhs, const parser::Reference& rhs,
                                  const ShapeContext& context) {
  const Expected<std::string_view, ErrorCode> qualifier =
      eval::merge_sheet_qualifiers(lhs.sheet, rhs.sheet, &context.workbook);
  if (!qualifier) {
    return RectFate::kUntouched;
  }
  std::size_t sheet = 0;
  if (qualifier.value().empty()) {
    if (!context.formula_sheet.has_value()) {
      return std::nullopt;
    }
    sheet = *context.formula_sheet;
  } else {
    sheet = context.workbook.sheet_index_by_name(qualifier.value());
  }
  if (sheet != context.edited_sheet) {
    return RectFate::kUntouched;
  }
  const Expected<eval::DeclaredRect, ErrorCode> rect = eval::declared_rect(lhs, rhs);
  if (!rect) {
    return RectFate::kUntouched;
  }
  return rect_fate(context.edit, MergeRange{rect.value().row_first, rect.value().col_first, rect.value().row_last,
                                            rect.value().col_last});
}

// A kept rectangle stays put while cells move inside it. Only a whole-row or whole-column one is always a compact
// range; a smaller one may be stored as per-cell edges, which the cell rule would move.
bool kept_rect_translates(const parser::Reference& lhs, const parser::Reference& rhs) {
  return (lhs.is_full_col && rhs.is_full_col) || (lhs.is_full_row && rhs.is_full_row);
}

bool pair_translates(const parser::Reference& lhs, const parser::Reference& rhs, const ShapeContext& context) {
  const std::optional<RectFate> fate = pair_fate(lhs, rhs, context);
  if (!fate.has_value()) {
    return false;
  }
  switch (*fate) {
    case RectFate::kUntouched:
    case RectFate::kTranslated:
      return true;
    case RectFate::kKept:
      return kept_rect_translates(lhs, rhs);
    case RectFate::kReshaped:
      return false;
  }
  return false;
}

// Whether any reference under `node` reaches the moving region (or cannot be resolved without a formula sheet).
bool touches_edit(const parser::AstNode& node, const ShapeContext& context) {
  const parser::Reference* lhs = nullptr;
  const parser::Reference* rhs = nullptr;
  if (eval::declared_rect_endpoints(node, &lhs, &rhs)) {
    const std::optional<RectFate> fate = pair_fate(*lhs, *rhs, context);
    return !fate.has_value() || *fate != RectFate::kUntouched;
  }
  if (node.kind() == parser::NodeKind::SpillRef && node.as_spill_ref_anchor_expr() == nullptr) {
    const parser::Reference& anchor = node.as_spill_ref();
    const std::optional<RectFate> fate = pair_fate(anchor, anchor, context);
    return !fate.has_value() || *fate != RectFate::kUntouched;
  }
  return parser::any_child_node(node, [&](const parser::AstNode& child) { return touches_edit(child, context); });
}

bool translates(const parser::AstNode& node, const ShapeContext& context) {
  const parser::Reference* lhs = nullptr;
  const parser::Reference* rhs = nullptr;
  if (eval::declared_rect_endpoints(node, &lhs, &rhs)) {
    return pair_translates(*lhs, *rhs, context);
  }
  switch (node.kind()) {
    case parser::NodeKind::SpillRef:
      if (node.as_spill_ref_anchor_expr() == nullptr) {
        return pair_translates(node.as_spill_ref(), node.as_spill_ref(), context);
      }
      break;
    // The extractor folds these operands into one rectangle (a bounding box with every endpoint, or an
    // intersection), and per-operand fates do not compose, so any reach into the moving region re-registers.
    case parser::NodeKind::RangeOp:
    case parser::NodeKind::IntersectOp:
      return !touches_edit(node, context);
    default:
      break;
  }
  return !parser::any_child_node(node, [&](const parser::AstNode& child) { return !translates(child, context); });
}

}  // namespace

bool references_translate(const parser::AstNode& root, std::optional<std::uint16_t> formula_sheet,
                          std::size_t edited_sheet, const StructuralEdit& edit, const Workbook& workbook) {
  const ShapeContext context{formula_sheet, edited_sheet, edit, workbook};
  return translates(root, context);
}

bool table_reshaped(const TableMetadata& table, std::size_t edited_sheet, const StructuralEdit& edit) {
  if (table.sheet_index != edited_sheet) {
    return false;
  }
  const std::optional<MergeRange> rect = parse_a1_rectangle(table.ref);
  if (!rect.has_value()) {
    return true;
  }
  const RectFate fate = rect_fate(edit, *rect);
  return fate != RectFate::kUntouched && fate != RectFate::kTranslated;
}

}  // namespace formulon
