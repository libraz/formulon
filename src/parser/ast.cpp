//
// AST per-kind accessors, child enumeration and depth/nesting walks. Factories
// live in ast_factory.cpp and free queries in ast_query.cpp.

#include "parser/ast.h"

#include <cstddef>
#include <cstring>
#include <string_view>

#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "utils/expected.h"  // FM_CHECK
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace parser {
namespace {

std::uint64_t ChildCount(const AstNode& node) {
  switch (node.kind()) {
    case NodeKind::UnaryOp:
    case NodeKind::ImplicitIntersection:
    case NodeKind::Lambda:
      return 1;
    case NodeKind::BinaryOp:
      return node.as_binary_arity();
    case NodeKind::RangeOp:
      return node.as_range_arity();
    case NodeKind::IntersectOp:
      return 2;
    case NodeKind::UnionOp:
      return node.as_union_arity();
    case NodeKind::Call:
      return node.as_call_arity();
    case NodeKind::ArrayLiteral:
      return static_cast<std::uint64_t>(node.as_array_rows()) * node.as_array_cols();
    case NodeKind::LetBinding:
      return static_cast<std::uint64_t>(node.as_let_binding_count()) + 1;
    case NodeKind::LambdaCall:
      return static_cast<std::uint64_t>(node.as_lambda_call_arity()) + 1;
    case NodeKind::SpillRef:
      // A written-out anchor is a leaf; a computed one owns the
      // sub-expression that names its cell.
      return node.as_spill_ref_anchor_expr() != nullptr ? 1 : 0;
    case NodeKind::Literal:
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      return 0;
  }
  return 0;
}

const AstNode& ChildAt(const AstNode& node, std::uint64_t index) {
  switch (node.kind()) {
    case NodeKind::UnaryOp:
      return node.as_unary_operand();
    case NodeKind::ImplicitIntersection:
      return node.as_implicit_intersection_operand();
    case NodeKind::Lambda:
      return node.as_lambda_body();
    case NodeKind::BinaryOp:
      return node.as_binary_operand(static_cast<std::uint32_t>(index));
    case NodeKind::RangeOp:
      return node.as_range_operand(static_cast<std::uint32_t>(index));
    case NodeKind::IntersectOp:
      return index == 0 ? node.as_intersect_lhs() : node.as_intersect_rhs();
    case NodeKind::UnionOp:
      return node.as_union_child(static_cast<std::uint32_t>(index));
    case NodeKind::Call:
      return node.as_call_arg(static_cast<std::uint32_t>(index));
    case NodeKind::ArrayLiteral: {
      const std::uint32_t cols = node.as_array_cols();
      return node.as_array_element(static_cast<std::uint32_t>(index / cols), static_cast<std::uint32_t>(index % cols));
    }
    case NodeKind::LetBinding: {
      const std::uint32_t bindings = node.as_let_binding_count();
      return index < bindings ? node.as_let_binding_expr(static_cast<std::uint32_t>(index)) : node.as_let_body();
    }
    case NodeKind::LambdaCall:
      return index == 0 ? node.as_lambda_call_callee() : node.as_lambda_call_arg(static_cast<std::uint32_t>(index - 1));
    case NodeKind::SpillRef:
      if (const AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
        return *anchor;
      }
      break;
    case NodeKind::Literal:
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      break;
  }
  FM_CHECK(false, "AstNode child requested from a leaf");
  return node;
}

// One frame of an explicit depth-first walk; `calls` and `parens` are kept
// only by `first_node_past_excel_nesting`.
struct WalkFrame {
  const AstNode* node;
  std::uint64_t next_child;
  std::uint64_t child_count;
  std::uint32_t calls;   // functions along the path, this node included
  std::uint32_t parens;  // grouping parentheses along the path, this node's included
};

}  // namespace

namespace detail {

std::uint32_t ast_child_count(const AstNode& node) {
  return static_cast<std::uint32_t>(ChildCount(node));
}

const AstNode& ast_child_at(const AstNode& node, std::uint32_t index) {
  return ChildAt(node, index);
}

}  // namespace detail

bool ast_depth_within_limit(const AstNode& root, std::uint32_t max_depth) {
  if (max_depth == 0) {
    return false;
  }
  detail::InlineStack<WalkFrame> stack;
  stack.push_back(WalkFrame{&root, 0, ChildCount(root), 0, 0});
  while (!stack.empty()) {
    WalkFrame& frame = stack.back();
    if (frame.next_child == frame.child_count) {
      stack.pop_back();
      continue;
    }
    const AstNode& child = ChildAt(*frame.node, frame.next_child++);
    if (stack.size() >= max_depth) {
      return false;
    }
    stack.push_back(WalkFrame{&child, 0, ChildCount(child), 0, 0});
  }
  return true;
}

namespace {

bool SameReference(const Reference& a, const Reference& b) noexcept {
  return a.sheet == b.sheet && a.sheet_quoted == b.sheet_quoted && a.col == b.col && a.row == b.row &&
         a.col_abs == b.col_abs && a.row_abs == b.row_abs && a.is_full_col == b.is_full_col &&
         a.is_full_row == b.is_full_row;
}

// Whether two literals hold the same value, numbers by bit pattern; false for value kinds not compared here.
bool SameLiteral(const Value& a, const Value& b) {
  if (a.is_number() && b.is_number()) {
    const double x = a.as_number();
    const double y = b.as_number();
    return std::memcmp(&x, &y, sizeof(double)) == 0;
  }
  if (a.is_text() && b.is_text()) {
    return a.as_text() == b.as_text();
  }
  if (a.is_boolean() && b.is_boolean()) {
    return a.as_boolean() == b.as_boolean();
  }
  if (a.is_error() && b.is_error()) {
    return a.as_error() == b.as_error();
  }
  return a.is_blank() && b.is_blank();
}

// Whether the fields of `a` and `b` other than their children are the same, child counts included.
bool SameNodeFields(const AstNode& a, const AstNode& b, CallNameFold call_names) {
  if (a.kind() != b.kind() || a.paren_depth() != b.paren_depth() || ChildCount(a) != ChildCount(b)) {
    return false;
  }
  switch (a.kind()) {
    case NodeKind::Literal:
      return SameLiteral(a.as_literal(), b.as_literal());
    case NodeKind::Ref:
      return SameReference(a.as_ref(), b.as_ref());
    case NodeKind::SpillRef:
      // A computed anchor is its child; only a written-out one has a reference to compare.
      return a.as_spill_ref_anchor_expr() != nullptr || SameReference(a.as_spill_ref(), b.as_spill_ref());
    case NodeKind::Ref3D:
      return a.as_ref3d_sheet_begin() == b.as_ref3d_sheet_begin() && a.as_ref3d_sheet_end() == b.as_ref3d_sheet_end() &&
             a.as_ref3d_is_range() == b.as_ref3d_is_range() && SameReference(a.as_ref3d_cell(), b.as_ref3d_cell()) &&
             SameReference(a.as_ref3d_cell_end(), b.as_ref3d_cell_end());
    case NodeKind::StructuredRef:
      return a.as_structured_ref_table() == b.as_structured_ref_table() &&
             a.as_structured_ref_column() == b.as_structured_ref_column() &&
             a.as_structured_ref_modifier() == b.as_structured_ref_modifier();
    case NodeKind::NameRef:
      return a.as_name() == b.as_name() && a.as_name_sheet() == b.as_name_sheet() &&
             a.as_name_sheet_quoted() == b.as_name_sheet_quoted();
    case NodeKind::UnaryOp:
      return a.as_unary_op() == b.as_unary_op();
    case NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i + 1U < a.as_binary_arity(); ++i) {
        if (a.as_binary_op(i) != b.as_binary_op(i)) {
          return false;
        }
      }
      return true;
    case NodeKind::RangeOp:
      for (std::uint32_t i = 0; i + 1U < a.as_range_arity(); ++i) {
        if (a.as_range_spliced(i) != b.as_range_spliced(i)) {
          return false;
        }
      }
      return true;
    case NodeKind::Call:
      return call_names == CallNameFold::kAscii ? strings::case_insensitive_eq(a.as_call_name(), b.as_call_name())
                                                : a.as_call_name() == b.as_call_name();
    case NodeKind::ArrayLiteral:
      return a.as_array_rows() == b.as_array_rows();
    case NodeKind::Lambda:
      if (a.as_lambda_param_count() != b.as_lambda_param_count() ||
          a.as_lambda_optional_count() != b.as_lambda_optional_count()) {
        return false;
      }
      for (std::uint32_t i = 0; i < a.as_lambda_param_count(); ++i) {
        if (a.as_lambda_param(i) != b.as_lambda_param(i)) {
          return false;
        }
      }
      return true;
    case NodeKind::LetBinding:
      for (std::uint32_t i = 0; i < a.as_let_binding_count(); ++i) {
        if (a.as_let_binding_name(i) != b.as_let_binding_name(i)) {
          return false;
        }
      }
      return true;
    case NodeKind::ErrorLiteral:
      return a.as_ref_error_site() == nullptr && b.as_ref_error_site() == nullptr &&
             a.as_error_literal() == b.as_error_literal();
    case NodeKind::UnionOp:
    case NodeKind::IntersectOp:
    case NodeKind::ImplicitIntersection:
    case NodeKind::LambdaCall:
    case NodeKind::ErrorPlaceholder:
      return true;
    case NodeKind::ExternalRef:
      return false;
  }
  return false;
}

struct NodePair {
  const AstNode* a;
  const AstNode* b;
};

}  // namespace

bool ast_identical(const AstNode& a, const AstNode& b, CallNameFold call_names) {
  detail::InlineStack<NodePair> stack;
  stack.push_back(NodePair{&a, &b});
  while (!stack.empty()) {
    const NodePair pair = stack.back();
    stack.pop_back();
    if (!SameNodeFields(*pair.a, *pair.b, call_names)) {
      return false;
    }
    const std::uint64_t children = ChildCount(*pair.a);
    for (std::uint64_t i = 0; i < children; ++i) {
      stack.push_back(NodePair{&ChildAt(*pair.a, i), &ChildAt(*pair.b, i)});
    }
  }
  return true;
}

const AstNode* first_node_past_excel_nesting(const AstNode& root) {
  const auto enter = [](const AstNode& node, std::uint32_t calls, std::uint32_t parens) {
    const NodeKind kind = node.kind();
    const bool function = (kind == NodeKind::Call && trim_ref_call_mode(node) == TrimRefMode::None) ||
                          kind == NodeKind::Lambda || kind == NodeKind::LetBinding;
    return WalkFrame{&node, 0, ChildCount(node), calls + (function ? 1U : 0U), parens + node.paren_depth()};
  };
  const auto past = [](const WalkFrame& frame) {
    return frame.calls > kMaxFunctionNesting || frame.parens > kMaxGroupingParenDepth;
  };
  detail::InlineStack<WalkFrame> stack;
  stack.push_back(enter(root, 0, 0));
  if (past(stack.back())) {
    return &root;
  }
  while (!stack.empty()) {
    WalkFrame& frame = stack.back();
    if (frame.next_child == frame.child_count) {
      stack.pop_back();
      continue;
    }
    const AstNode& child = ChildAt(*frame.node, frame.next_child++);
    const WalkFrame next = enter(child, frame.calls, frame.parens);
    if (past(next)) {
      return &child;
    }
    stack.push_back(next);
  }
  return nullptr;
}

// ---------------------------------------------------------------------------
// Accessors
// ---------------------------------------------------------------------------

const Value& AstNode::as_literal() const {
  FM_CHECK(kind_ == NodeKind::Literal, "AstNode::as_literal on non-Literal");
  return data_.literal;
}

const Reference& AstNode::as_ref() const {
  FM_CHECK(kind_ == NodeKind::Ref, "AstNode::as_ref on non-Ref");
  return data_.ref;
}

const Reference& AstNode::as_spill_ref() const {
  FM_CHECK(kind_ == NodeKind::SpillRef, "AstNode::as_spill_ref on non-SpillRef");
  FM_CHECK(data_.spill_ref.anchor_expr == nullptr, "AstNode::as_spill_ref on a computed anchor");
  return data_.spill_ref.anchor;
}

const AstNode* AstNode::as_spill_ref_anchor_expr() const {
  FM_CHECK(kind_ == NodeKind::SpillRef, "AstNode::as_spill_ref_anchor_expr on non-SpillRef");
  return data_.spill_ref.anchor_expr;
}

std::string_view AstNode::as_ref3d_sheet_begin() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_sheet_begin on non-Ref3D");
  return data_.ref3d->sheet_begin;
}

std::string_view AstNode::as_ref3d_sheet_end() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_sheet_end on non-Ref3D");
  return data_.ref3d->sheet_end;
}

const Reference& AstNode::as_ref3d_cell() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_cell on non-Ref3D");
  return data_.ref3d->cell;
}

const Reference& AstNode::as_ref3d_cell_end() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_cell_end on non-Ref3D");
  return data_.ref3d->cell_end;
}

ChildRange child_range(const AstNode& node) {
  return ChildRange(&node, node.kind() == NodeKind::ArrayLiteral ? 0U : detail::ast_child_count(node));
}

std::string_view AstNode::as_external_ref_book() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_book on non-ExternalRef");
  return data_.external_ref->book;
}

std::string_view AstNode::as_external_ref_path() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_path on non-ExternalRef");
  return data_.external_ref->path;
}

std::string_view AstNode::as_external_ref_sheet() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_sheet on non-ExternalRef");
  return data_.external_ref->sheet;
}

std::string_view AstNode::as_external_ref_sheet_end() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_sheet_end on non-ExternalRef");
  return data_.external_ref->sheet_end;
}

std::string_view AstNode::as_external_ref_name() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_name on non-ExternalRef");
  return data_.external_ref->name;
}

std::string_view AstNode::as_external_ref_structured() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_structured on non-ExternalRef");
  return data_.external_ref->structured;
}

bool AstNode::as_external_ref_is_table() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_is_table on non-ExternalRef");
  return data_.external_ref->is_table;
}

const Reference& AstNode::as_external_ref_cell() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_cell on non-ExternalRef");
  return data_.external_ref->cell;
}

const Reference& AstNode::as_external_ref_cell_end() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_cell_end on non-ExternalRef");
  return data_.external_ref->cell_end;
}

bool AstNode::as_external_ref_is_range() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_is_range on non-ExternalRef");
  return data_.external_ref->is_range;
}

bool AstNode::as_ref3d_is_range() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_is_range on non-Ref3D");
  return data_.ref3d->is_range;
}

std::string_view AstNode::as_structured_ref_table() const {
  FM_CHECK(kind_ == NodeKind::StructuredRef, "AstNode::as_structured_ref_table on non-StructuredRef");
  return data_.structured_ref.table;
}

std::string_view AstNode::as_structured_ref_column() const {
  FM_CHECK(kind_ == NodeKind::StructuredRef, "AstNode::as_structured_ref_column on non-StructuredRef");
  return data_.structured_ref.column;
}

StructuredRefModifier AstNode::as_structured_ref_modifier() const {
  FM_CHECK(kind_ == NodeKind::StructuredRef, "AstNode::as_structured_ref_modifier on non-StructuredRef");
  return data_.structured_ref.modifier;
}

std::string_view AstNode::as_name() const {
  FM_CHECK(kind_ == NodeKind::NameRef, "AstNode::as_name on non-NameRef");
  return data_.name.name;
}

std::string_view AstNode::as_name_sheet() const {
  FM_CHECK(kind_ == NodeKind::NameRef, "AstNode::as_name_sheet on non-NameRef");
  return data_.name.sheet;
}

bool AstNode::as_name_sheet_quoted() const {
  FM_CHECK(kind_ == NodeKind::NameRef, "AstNode::as_name_sheet_quoted on non-NameRef");
  return data_.name.sheet_quoted;
}

UnaryOp AstNode::as_unary_op() const {
  FM_CHECK(kind_ == NodeKind::UnaryOp, "AstNode::as_unary_op on non-UnaryOp");
  return data_.unary.op;
}

const AstNode& AstNode::as_unary_operand() const {
  FM_CHECK(kind_ == NodeKind::UnaryOp, "AstNode::as_unary_operand on non-UnaryOp");
  return *data_.unary.operand;
}

std::uint32_t AstNode::as_binary_arity() const {
  FM_CHECK(kind_ == NodeKind::BinaryOp, "AstNode::as_binary_arity on non-BinaryOp");
  return data_.binary.arity;
}

const AstNode& AstNode::as_binary_operand(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::BinaryOp, "AstNode::as_binary_operand on non-BinaryOp");
  FM_CHECK(i < data_.binary.arity, "AstNode::as_binary_operand index out of range");
  return *data_.binary.operands[i];
}

BinOp AstNode::as_binary_op(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::BinaryOp, "AstNode::as_binary_op on non-BinaryOp");
  FM_CHECK(i + 1U < data_.binary.arity, "AstNode::as_binary_op index out of range");
  return data_.binary.ops[i];
}

std::uint32_t AstNode::as_range_arity() const {
  FM_CHECK(kind_ == NodeKind::RangeOp, "AstNode::as_range_arity on non-RangeOp");
  return data_.range_chain.arity;
}

const AstNode& AstNode::as_range_operand(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::RangeOp, "AstNode::as_range_operand on non-RangeOp");
  FM_CHECK(i < data_.range_chain.arity, "AstNode::as_range_operand index out of range");
  return *data_.range_chain.operands[i];
}

bool AstNode::as_range_spliced(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::RangeOp, "AstNode::as_range_spliced on non-RangeOp");
  FM_CHECK(i + 1U < data_.range_chain.arity, "AstNode::as_range_spliced index out of range");
  return data_.range_chain.spliced[i] != 0U;
}

std::uint32_t AstNode::as_union_arity() const {
  FM_CHECK(kind_ == NodeKind::UnionOp, "AstNode::as_union_arity on non-UnionOp");
  return data_.variadic.count;
}

const AstNode& AstNode::as_union_child(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::UnionOp, "AstNode::as_union_child on non-UnionOp");
  FM_CHECK(i < data_.variadic.count, "AstNode::as_union_child index out of range");
  return *data_.variadic.children[i];
}

const AstNode& AstNode::as_intersect_lhs() const {
  FM_CHECK(kind_ == NodeKind::IntersectOp, "AstNode::as_intersect_lhs on non-IntersectOp");
  return *data_.range.lhs;
}

const AstNode& AstNode::as_intersect_rhs() const {
  FM_CHECK(kind_ == NodeKind::IntersectOp, "AstNode::as_intersect_rhs on non-IntersectOp");
  return *data_.range.rhs;
}

const AstNode& AstNode::as_implicit_intersection_operand() const {
  FM_CHECK(kind_ == NodeKind::ImplicitIntersection,
           "AstNode::as_implicit_intersection_operand on non-ImplicitIntersection");
  return *data_.unary.operand;
}

std::string_view AstNode::as_call_name() const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_name on non-Call");
  return data_.call.name;
}

std::uint32_t AstNode::as_call_arity() const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_arity on non-Call");
  return data_.call.arity;
}

const AstNode* const* AstNode::as_call_args() const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_args on non-Call");
  return data_.call.args;
}

const AstNode& AstNode::as_call_arg(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_arg on non-Call");
  FM_CHECK(i < data_.call.arity, "AstNode::as_call_arg index out of range");
  return *data_.call.args[i];
}

std::uint32_t AstNode::as_array_rows() const {
  FM_CHECK(kind_ == NodeKind::ArrayLiteral, "AstNode::as_array_rows on non-ArrayLiteral");
  return data_.array.rows;
}

std::uint32_t AstNode::as_array_cols() const {
  FM_CHECK(kind_ == NodeKind::ArrayLiteral, "AstNode::as_array_cols on non-ArrayLiteral");
  return data_.array.cols;
}

const AstNode& AstNode::as_array_element(std::uint32_t row, std::uint32_t col) const {
  FM_CHECK(kind_ == NodeKind::ArrayLiteral, "AstNode::as_array_element on non-ArrayLiteral");
  FM_CHECK(row < data_.array.rows && col < data_.array.cols, "AstNode::as_array_element index out of range");
  return *data_.array.elements[row * data_.array.cols + col];
}

std::uint32_t AstNode::as_lambda_param_count() const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_param_count on non-Lambda");
  return data_.lambda.param_count;
}

std::uint32_t AstNode::as_lambda_optional_count() const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_optional_count on non-Lambda");
  return data_.lambda.optional_count;
}

std::string_view AstNode::as_lambda_param(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_param on non-Lambda");
  FM_CHECK(i < data_.lambda.param_count, "AstNode::as_lambda_param index out of range");
  return data_.lambda.params[i];
}

const AstNode& AstNode::as_lambda_body() const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_body on non-Lambda");
  return *data_.lambda.body;
}

std::uint32_t AstNode::as_let_binding_count() const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_binding_count on non-LetBinding");
  return data_.let.binding_count;
}

std::string_view AstNode::as_let_binding_name(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_binding_name on non-LetBinding");
  FM_CHECK(i < data_.let.binding_count, "AstNode::as_let_binding_name index out of range");
  return data_.let.names[i];
}

const AstNode& AstNode::as_let_binding_expr(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_binding_expr on non-LetBinding");
  FM_CHECK(i < data_.let.binding_count, "AstNode::as_let_binding_expr index out of range");
  return *data_.let.exprs[i];
}

const AstNode& AstNode::as_let_body() const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_body on non-LetBinding");
  return *data_.let.body;
}

const AstNode& AstNode::as_lambda_call_callee() const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_callee on non-LambdaCall");
  return *data_.lambda_call.callee;
}

std::uint32_t AstNode::as_lambda_call_arity() const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_arity on non-LambdaCall");
  return data_.lambda_call.arity;
}

const AstNode* const* AstNode::as_lambda_call_args() const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_args on non-LambdaCall");
  return data_.lambda_call.args;
}

const AstNode& AstNode::as_lambda_call_arg(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_arg on non-LambdaCall");
  FM_CHECK(i < data_.lambda_call.arity, "AstNode::as_lambda_call_arg index out of range");
  return *data_.lambda_call.args[i];
}

ErrorCode AstNode::as_error_literal() const {
  FM_CHECK(kind_ == NodeKind::ErrorLiteral, "AstNode::as_error_literal on non-ErrorLiteral");
  return data_.error_literal.code;
}

const RefErrorSite* AstNode::as_ref_error_site() const {
  FM_CHECK(kind_ == NodeKind::ErrorLiteral, "AstNode::as_ref_error_site on non-ErrorLiteral");
  return data_.error_literal.site;
}

}  // namespace parser
}  // namespace formulon
