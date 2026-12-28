#include "eval/structural_edit_shape.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <vector>

#include "auto_filter.h"
#include "eval/builtin_names.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/reference.h"
#include "sheet_name.h"
#include "table.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

struct ShapeContext {
  std::optional<std::uint16_t> formula_sheet;
  std::size_t edited_sheet;
  const StructuralEdit& edit;
  const Workbook& workbook;
};

// The sheet the rectangle `[lhs : rhs]` lies on, `Workbook::kNoSheet` when its qualifiers name no one sheet, or
// nullopt for an unqualified pair with no formula sheet to resolve it against.
std::optional<std::size_t> pair_sheet(const parser::Reference& lhs, const parser::Reference& rhs,
                                      std::optional<std::uint16_t> formula_sheet, const Workbook& workbook) {
  const Expected<std::string_view, ErrorCode> qualifier = merge_sheet_qualifiers(lhs.sheet, rhs.sheet, &workbook);
  if (!qualifier) {
    return Workbook::kNoSheet;
  }
  if (qualifier.value().empty()) {
    if (!formula_sheet.has_value()) {
      return std::nullopt;
    }
    return *formula_sheet;
  }
  return workbook.sheet_index_by_name(qualifier.value());
}

// The fate of the rectangle `[lhs : rhs]` under the edit, or nullopt for an unqualified pair with no formula
// sheet to resolve it against. A pair off the edited sheet, or one naming no rectangle, is untouched: it
// registers nothing before the edit and nothing after.
std::optional<RectFate> pair_fate(const parser::Reference& lhs, const parser::Reference& rhs,
                                  const ShapeContext& context) {
  const std::optional<std::size_t> sheet = pair_sheet(lhs, rhs, context.formula_sheet, context.workbook);
  if (!sheet.has_value()) {
    return std::nullopt;
  }
  if (*sheet != context.edited_sheet) {
    return RectFate::kUntouched;
  }
  const Expected<DeclaredRect, ErrorCode> rect = declared_rect(lhs, rhs);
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
  if (declared_rect_endpoints(node, &lhs, &rhs)) {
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
  if (declared_rect_endpoints(node, &lhs, &rhs)) {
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

bool names_sheet(const parser::AstNode& node, std::optional<std::uint16_t> formula_sheet, std::size_t sheet,
                 const Workbook& workbook) {
  const parser::Reference* lhs = nullptr;
  const parser::Reference* rhs = nullptr;
  if (declared_rect_endpoints(node, &lhs, &rhs)) {
    return pair_sheet(*lhs, *rhs, formula_sheet, workbook) == sheet;
  }
  if (node.kind() == parser::NodeKind::SpillRef && node.as_spill_ref_anchor_expr() == nullptr) {
    return pair_sheet(node.as_spill_ref(), node.as_spill_ref(), formula_sheet, workbook) == sheet;
  }
  return parser::any_child_node(
      node, [&](const parser::AstNode& child) { return names_sheet(child, formula_sheet, sheet, workbook); });
}

struct ObjectWalk {
  std::uint16_t scope_sheet;
  const Workbook& workbook;
  std::vector<std::string_view> bound;  // LET and LAMBDA names in scope
  std::vector<NamedObject>& out;

  bool is_bound(std::string_view name) const {
    return std::any_of(bound.begin(), bound.end(),
                       [name](std::string_view b) { return parser::same_param_name(b, name); });
  }
};

// The defined name `node` names itself, children aside; nullptr when it names none.
const DefinedName* named_definition(const parser::AstNode& node, const ObjectWalk& walk) {
  const Workbook& workbook = walk.workbook;
  if (parser::is_self_book_name_ref(node)) {
    return find_self_book_defined_name(workbook, node.as_external_ref_name());
  }
  if (node.kind() == parser::NodeKind::Call) {
    const std::string_view name = node.as_call_name();
    return call_binds_name(name) && !walk.is_bound(name) ? find_defined_name(workbook, walk.scope_sheet, name)
                                                         : nullptr;
  }
  if (node.kind() != parser::NodeKind::NameRef) {
    return nullptr;
  }
  if (node.as_name_sheet().empty()) {
    return walk.is_bound(node.as_name()) ? nullptr : find_defined_name(workbook, walk.scope_sheet, node.as_name());
  }
  const std::size_t sheet = workbook.sheet_index_by_name(node.as_name_sheet());
  return sheet < workbook.sheet_count() ? find_defined_name(workbook, static_cast<std::uint16_t>(sheet), node.as_name())
                                        : nullptr;
}

void walk_named_objects(const parser::AstNode& node, ObjectWalk& walk) {
  const std::size_t depth = walk.bound.size();
  if (node.kind() == parser::NodeKind::LetBinding) {
    for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
      walk_named_objects(node.as_let_binding_expr(i), walk);
      walk.bound.push_back(node.as_let_binding_name(i));
    }
    walk_named_objects(node.as_let_body(), walk);
    walk.bound.resize(depth);
    return;
  }
  if (node.kind() == parser::NodeKind::Lambda) {
    for (std::uint32_t i = 0; i < node.as_lambda_param_count(); ++i) {
      walk.bound.push_back(node.as_lambda_param(i));
    }
  } else if (node.kind() == parser::NodeKind::StructuredRef) {
    const std::vector<TableMetadata>& tables = walk.workbook.tables();
    const std::string_view name = node.as_structured_ref_table();
    const std::size_t index = name.empty() ? sheet_names::kNotFound : sheet_names::resolve_table(tables, name);
    if (index != sheet_names::kNotFound) {
      walk.out.push_back(NamedObject{nullptr, &tables[index]});
    }
  } else if (const DefinedName* name = named_definition(node, walk); name != nullptr) {
    walk.out.push_back(NamedObject{name, nullptr});
  }
  parser::any_child_node(node, [&walk](const parser::AstNode& child) {
    walk_named_objects(child, walk);
    return false;
  });
  walk.bound.resize(depth);
}

}  // namespace

bool references_translate(const parser::AstNode& root, std::optional<std::uint16_t> formula_sheet,
                          std::size_t edited_sheet, const StructuralEdit& edit, const Workbook& workbook) {
  const ShapeContext context{formula_sheet, edited_sheet, edit, workbook};
  return translates(root, context);
}

bool references_sheet(const parser::AstNode& root, std::optional<std::uint16_t> formula_sheet, std::size_t sheet,
                      const Workbook& workbook) {
  return names_sheet(root, formula_sheet, sheet, workbook);
}

void append_named_objects(const parser::AstNode& root, std::uint16_t scope_sheet, const Workbook& workbook,
                          std::vector<NamedObject>& out) {
  ObjectWalk walk{scope_sheet, workbook, {}, out};
  walk_named_objects(root, walk);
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

}  // namespace formulon::eval
