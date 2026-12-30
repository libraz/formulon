//
// Parenthesisation pass: decides once how many parenthesis pairs each AST node
// prints with (written pairs plus those a slot's binding power demands). The
// canonical formatter and the XLSB `PtgParen` encoder both read the result.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_format_internal.h"
#include "parser/formula_prefix.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"

namespace formulon {
namespace parser {
namespace detail {
namespace {

// The identifier a `:` endpoint opens with, when the endpoint is written as a
// bare identifier rather than as a reference. A call contributes its name
// because the parser sees the name before the argument list.
std::string_view LeadingIdentifier(const AstNode& node) noexcept {
  switch (node.kind()) {
    case NodeKind::NameRef:
      // `Sheet1!Name` opens with its sheet; a quoted qualifier is no identifier.
      if (!node.as_name_sheet().empty()) {
        return node.as_name_sheet_quoted() || local_sheet_needs_quoting_a1(node.as_name_sheet()) ? std::string_view{}
                                                                                                 : node.as_name_sheet();
      }
      return node.as_name();
    case NodeKind::Call:
      return node.as_call_name();
    default:
      return {};
  }
}

// An unqualified NameRef naming a LET / LAMBDA binding in `scope`.
bool IsBoundName(const AstNode& node, const NameScope& scope) noexcept {
  return node.kind() == NodeKind::NameRef && node.as_name_sheet().empty() &&
         ContainsParamName(scope, cell_shaped_name_bare(node.as_name()));
}

// `A:C` is written as two bare column identifiers, so the parser folds
// `<Ident>:<Ident>` into a single whole-column range whenever both sides name
// a column. A defined name or a LAMBDA parameter spelled like a column takes
// part in that fold as well: `RangeOp(NameRef RO, NameRef r)` emitted as
// `RO:r` reads back as the whole-column range RO:R, and `RangeOp(NameRef LE,
// Call NA())` emitted as `LE:NA()` reads back as a range with a stray `()`.
// Parenthesising the left endpoint keeps the two operands apart.
// A LET / LAMBDA name bound in scope never folds: the parser keeps it a name.
bool ColonEndpointsWouldFold(const AstNode& lhs, const AstNode& rhs, const NameScope& scope) noexcept {
  return lhs.kind() == NodeKind::NameRef && is_a1_column_shaped(lhs.as_name()) && !IsBoundName(lhs, scope) &&
         is_a1_column_shaped(LeadingIdentifier(rhs));
}

// Excel holds a column-shaped name apart from a name on its left by
// parenthesising the right endpoint instead: `A:(B)`, `_xlnm.A1:(A)`.
bool RightEndpointTakesParens(const AstNode& lhs, const AstNode& rhs, const NameScope& scope) noexcept {
  return lhs.kind() == NodeKind::NameRef && !IsBoundName(lhs, scope) && rhs.kind() == NodeKind::NameRef &&
         rhs.as_name_sheet().empty() && is_a1_column_shaped(rhs.as_name());
}

// A spill reference over a `cell:cell` area, trimmed or not (`D1:F3#`, `D1:.F3#`).
bool IsAreaSpill(const AstNode& node) noexcept {
  const AstNode* anchor = node.kind() == NodeKind::SpillRef ? node.as_spill_ref_anchor_expr() : nullptr;
  if (anchor != nullptr && trim_ref_call_mode(*anchor) != TrimRefMode::None) {
    return trim_area_spill_reads_back(*anchor);
  }
  return anchor != nullptr && anchor->kind() == NodeKind::RangeOp && is_spill_anchor(*anchor);
}

// A spill operand that would read back as part of the area (or the chain) on its left, so it keeps parentheses:
// an area spill after the first operand, and a cell spill (`F1#`) right after a bare cell (`D3:(F1#)`).
bool SpillOperandTakesParens(const AstNode& lhs, const AstNode& operand, std::uint32_t i) noexcept {
  if (i == 0U || operand.kind() != NodeKind::SpillRef) {
    return false;
  }
  if (IsAreaSpill(operand)) {
    return true;
  }
  return i == 1U && lhs.kind() == NodeKind::Ref && !lhs.as_ref().is_full_col && !lhs.as_ref().is_full_row &&
         lhs.as_ref().sheet.empty() && lhs.paren_depth() == 0U && operand.as_spill_ref_anchor_expr() == nullptr &&
         operand.as_spill_ref().sheet.empty();
}

}  // namespace

// True when operands `i` and `i + 1` of `range` print as one whole-axis
// token (`A:C`, `1:3`): a spliced pair of whole-column or whole-row Refs.
//
// A pair that is one whole-axis Ref (`whole_axis_pair_is_single`) never
// prints spliced: `A:A` reads back as the single Ref rather than as a pair,
// so such a pair prints in full (`A:A:A:A`), which reads back as itself.
bool PrintsSpliced(const AstNode& range, std::uint32_t i) noexcept {
  if (!range.as_range_spliced(i)) {
    return false;
  }
  const AstNode& lhs = range.as_range_operand(i);
  const AstNode& rhs = range.as_range_operand(i + 1U);
  if (lhs.kind() != NodeKind::Ref || rhs.kind() != NodeKind::Ref) {
    return false;
  }
  const Reference& lr = lhs.as_ref();
  const Reference& rr = rhs.as_ref();
  const bool same_axis = (lr.is_full_col && rr.is_full_col) || (lr.is_full_row && rr.is_full_row);
  return same_axis && !whole_axis_pair_is_single(lr, rr);
}

namespace {

// The local sheet qualifier `node` prints with (`Begin:End` for a span);
// empty when it has none.
std::string LocalQualifier(const AstNode& node) {
  switch (node.kind()) {
    case NodeKind::Ref:
      return std::string(node.as_ref().sheet);
    case NodeKind::Ref3D:
      return std::string(node.as_ref3d_sheet_begin()) + ':' + std::string(node.as_ref3d_sheet_end());
    case NodeKind::NameRef:
      return std::string(node.as_name_sheet());
    case NodeKind::ErrorLiteral: {
      const RefErrorSite* site = node.as_ref_error_site();
      return site != nullptr && site->form == RefErrorSite::Form::kQualified ? std::string(site->sheet) : std::string();
    }
    default:
      return {};
  }
}

bool IsUnqualifiedName(const AstNode& node) noexcept {
  return node.kind() == NodeKind::NameRef && node.as_name_sheet().empty();
}

// Another book's sheet-qualified reference (`'[1]S'!A1`): a name on its left is that span's first sheet.
bool IsSheetQualifiedExternal(const AstNode& node) noexcept {
  return node.kind() == NodeKind::ExternalRef && !node.as_external_ref_sheet().empty();
}

}  // namespace

std::string RangeOperandQuotedUnit(const AstNode& range, std::uint32_t i,
                                   std::string_view (*quoted_name)(std::string_view) noexcept) {
  const AstNode& operand = range.as_range_operand(i);
  // A qualified name after a name is `S1:S2!nm`, the range operator over two names, and prints as written.
  if (i > 0U && IsUnqualifiedName(range.as_range_operand(i - 1U)) && operand.kind() != NodeKind::NameRef) {
    if (std::string qualifier = LocalQualifier(operand); !qualifier.empty()) {
      return qualifier;
    }
  }
  if (i + 1U < range.as_range_arity() && IsUnqualifiedName(operand) &&
      (!LocalQualifier(range.as_range_operand(i + 1U)).empty() ||
       IsSheetQualifiedExternal(range.as_range_operand(i + 1U)) ||
       is_book_scope_external_name(range.as_range_operand(i + 1U)) ||
       is_self_book_name_ref(range.as_range_operand(i + 1U)))) {
    return std::string(quoted_name(operand.as_name()));
  }
  return {};
}

bool QuotesQualifiedRightOperand(const AstNode& range, std::uint32_t i, bool storage) noexcept {
  if (i == 0U) {
    return false;
  }
  const AstNode& operand = range.as_range_operand(i);
  if (operand.kind() == NodeKind::ExternalRef) {
    return IsSheetQualifiedExternal(operand);
  }
  if (LocalQualifier(operand).empty()) {
    return false;
  }
  // A qualified name prints as written after a name or a cell (`S1:S2!nm`, `A1:Sheet2!nm`).
  if (operand.kind() == NodeKind::NameRef && range.as_range_operand(i - 1U).kind() != NodeKind::ExternalRef) {
    return false;
  }
  // A local qualified reference is shown by the local rule whatever stands on its left and stored quoted; a qualified
  // name reaching here stands after another book's reference and is quoted in both.
  return storage || operand.kind() == NodeKind::NameRef;
}

void QuoteLeadingQualifier(std::string& text) {
  const std::size_t bang = text.find('!');
  if (bang == std::string::npos || bang == 0U || text.front() == '\'' || text.front() == '(') {
    return;
  }
  std::string quoted;
  append_sheet_name_quoted_if(std::string_view(text).substr(0, bang), /*quote=*/true, quoted);
  text.replace(0, bang, quoted);
}

void QuoteBareUnit(std::string_view unit, std::string& text) {
  const std::size_t at = text.find(unit);
  if (at == std::string::npos || (at > 0U && (text[at - 1U] == '\'' || text[at - 1U] == '.'))) {
    return;
  }
  std::string quoted;
  append_sheet_name_quoted_if(unit, /*quote=*/true, quoted);
  text.replace(at, unit.size(), quoted);
}

namespace {

// A callee that re-parses as the same callee without parentheses. An
// unqualified cell spelled like a function (`LOG10`) would re-parse as that
// function's call, so it keeps them.
bool CalleePrintsBare(const AstNode& callee) {
  switch (callee.kind()) {
    case NodeKind::Lambda:
    case NodeKind::LambdaCall:
    case NodeKind::LetBinding:
    case NodeKind::UnionOp:  // prints its own parentheses
      return true;
    case NodeKind::Call: {
      // `CHOOSE(1,SUM,ABS)(5)`; a trim reference prints as a range, bare over two cells (`A1:.B2(1)`).
      if (!trim_ref_operator_form(callee)) {
        return true;
      }
      const AstNode& area = callee.as_call_arg(0);
      return area.kind() == NodeKind::RangeOp && !area.as_range_spliced(0) && CalleePrintsBare(area);
    }
    case NodeKind::Ref:
      return !callee.as_ref().sheet.empty() || !is_cellref_shaped_function_name(format_a1(callee.as_ref()));
    case NodeKind::RangeOp: {
      // One whole-axis token (`LE:NA()`): the parser reads it whole before the `(`.
      if (callee.as_range_arity() != 2U) {
        return false;
      }
      if (callee.as_range_spliced(0)) {
        return true;
      }
      // A cell:cell pair (`C1:D2(1)`) is one area token before the `(`.
      const AstNode& left = callee.as_range_operand(0);
      const AstNode& right = callee.as_range_operand(1);
      auto is_cell = [](const AstNode& n) {
        return n.kind() == NodeKind::Ref && !n.as_ref().is_full_col && !n.as_ref().is_full_row;
      };
      return is_cell(left) && is_cell(right) && CalleePrintsBare(right);
    }
    case NodeKind::NameRef:
      // A bare `Fn(1)` re-parses as a function call; only a qualified name opens a LambdaCall unparenthesised.
      return !callee.as_name_sheet().empty() || is_self_book_name_ref(callee) || is_book_scope_external_name(callee);
    default:
      return is_self_book_name_ref(callee) || is_book_scope_external_name(callee);
  }
}

// True when `node` prints opening with a parenthesis.
bool OpensWithParen(const AstNode& node, const ParenCounts& out) {
  for (const AstNode* n = &node;;) {
    if (out.find(n) != out.end()) {
      return true;
    }
    switch (n->kind()) {
      case NodeKind::RangeOp:
        n = &n->as_range_operand(0);
        break;
      case NodeKind::IntersectOp:
        n = &n->as_intersect_lhs();
        break;
      case NodeKind::BinaryOp:
        n = &n->as_binary_operand(0);
        break;
      case NodeKind::UnaryOp:
        if (n->as_unary_op() != UnaryOp::Percent) {
          return false;
        }
        n = &n->as_unary_operand();
        break;
      case NodeKind::SpillRef:
        n = n->as_spill_ref_anchor_expr();
        if (n == nullptr) {
          return false;
        }
        break;
      default:
        return false;
    }
  }
}

// The cell `node` prints last when it is bare and spelled like a function (`LOG10`): before a spaced `(` it would
// re-parse as that function's call. Nullptr otherwise.
const AstNode* CallShapedTail(const AstNode& node, const ParenCounts& out) {
  for (const AstNode* n = &node;;) {
    if (out.find(n) != out.end()) {
      return nullptr;
    }
    switch (n->kind()) {
      case NodeKind::Ref:
        return CalleePrintsBare(*n) ? nullptr : n;
      case NodeKind::IntersectOp:
        n = &n->as_intersect_rhs();
        break;
      case NodeKind::ImplicitIntersection:
        n = &n->as_implicit_intersection_operand();
        break;
      default:
        return nullptr;
    }
  }
}

// The one place that decides how many parenthesis pairs each node prints
// with: the pairs written around it, or one where its slot's binding power
// demands it. The formatters and the XLSB `PtgParen`s both read the result.
void Parenthesize(const AstNode& node, bool needed, ParenCounts& out) {
  const std::uint16_t count = std::max<std::uint16_t>(node.paren_depth(), needed ? 1U : 0U);
  if (count != 0U) {
    std::uint16_t& slot = out[&node];
    slot = std::max(slot, count);
  }
}

}  // namespace

void CollectRootParens(const AstNode& root, NameScope scope, ParenCounts& out) {
  CollectParens(root, 0, scope, out);
  if (root.kind() == NodeKind::UnionOp && root.paren_depth() == 0U) {
    out.erase(&root);
  }
}

void CollectParens(const AstNode& node, int min_bp, NameScope& scope, ParenCounts& out) {
  auto wrap_if = [&](int bp) { Parenthesize(node, bp < min_bp, out); };
  switch (node.kind()) {
    case NodeKind::Literal:
      Parenthesize(node, node.as_literal().is_number() && node.as_literal().as_number() < 0.0, out);
      return;
    case NodeKind::SpillRef:
      wrap_if(kBpPostfixHash);
      if (const AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
        // An area anchor prints bare (`D1:F3#`) unless it was written in parentheses.
        CollectParens(*anchor, IsAreaSpill(node) ? kBpRange : kBpPostfixHash, scope, out);
      }
      return;
    case NodeKind::UnaryOp: {
      const int bp = node.as_unary_op() == UnaryOp::Percent ? kBpPostfixPercent : kBpUnaryPrefix;
      wrap_if(bp);
      // A prefix `@` under a prefix sign can only parse as its operand: `-@{1,2}`.
      const AstNode& operand = node.as_unary_operand();
      const bool prefix_at = node.as_unary_op() != UnaryOp::Percent && operand.kind() == NodeKind::ImplicitIntersection;
      CollectParens(operand, prefix_at ? kBpAtPrefix : bp, scope, out);
      return;
    }
    case NodeKind::BinaryOp: {
      const int bp = binop_binding_power(node.as_binary_op(0));
      wrap_if(bp);
      // Left-associative: only the leading operand may be a bare same-power chain.
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        CollectParens(node.as_binary_operand(i), i == 0U ? bp : bp + 1, scope, out);
      }
      return;
    }
    case NodeKind::RangeOp: {
      wrap_if(kBpRange);
      const std::uint32_t n = node.as_range_arity();
      for (std::uint32_t i = 0; i < n; ++i) {
        const AstNode& operand = node.as_range_operand(i);
        if (i + 1U < n && !PrintsSpliced(node, i) &&
            !RightEndpointTakesParens(operand, node.as_range_operand(i + 1U), scope)) {
          Parenthesize(operand, ColonEndpointsWouldFold(operand, node.as_range_operand(i + 1U), scope), out);
        }
        if (i > 0U && (RightEndpointTakesParens(node.as_range_operand(i - 1U), operand, scope) ||
                       SpillOperandTakesParens(node.as_range_operand(i - 1U), operand, i))) {
          Parenthesize(operand, true, out);
        }
        CollectParens(operand, i == 0U ? kBpRange : kBpRange + 1, scope, out);
      }
      return;
    }
    case NodeKind::UnionOp:
      // A union only parses inside parentheses.
      Parenthesize(node, true, out);
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        CollectParens(node.as_union_child(i), 0, scope, out);
      }
      return;
    case NodeKind::IntersectOp:
      wrap_if(kBpIntersect);
      CollectParens(node.as_intersect_lhs(), kBpIntersect, scope, out);
      CollectParens(node.as_intersect_rhs(), kBpIntersect + 1, scope, out);
      if (OpensWithParen(node.as_intersect_rhs(), out)) {
        if (const AstNode* tail = CallShapedTail(node.as_intersect_lhs(), out)) {
          Parenthesize(*tail, true, out);
        }
      }
      return;
    case NodeKind::ImplicitIntersection:
      wrap_if(kBpAtPrefix);
      CollectParens(node.as_implicit_intersection_operand(), kBpAtPrefix, scope, out);
      return;
    case NodeKind::Call:
      // A trim reference prints as a range operator.
      Parenthesize(node, trim_ref_operator_form(node) && kBpRange < min_bp, out);
      for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
        CollectParens(node.as_call_arg(i), 0, scope, out);
      }
      return;
    case NodeKind::Lambda: {
      Parenthesize(node, false, out);
      const std::size_t base = scope.size();
      for (std::uint32_t i = 0; i < node.as_lambda_param_count(); ++i) {
        scope.push_back(cell_shaped_name_bare(node.as_lambda_param(i)));
      }
      CollectParens(node.as_lambda_body(), 0, scope, out);
      scope.resize(base);
      return;
    }
    case NodeKind::LetBinding: {
      Parenthesize(node, false, out);
      // A binding value sees the earlier bindings only.
      const std::size_t base = scope.size();
      for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
        CollectParens(node.as_let_binding_expr(i), 0, scope, out);
        scope.push_back(cell_shaped_name_bare(node.as_let_binding_name(i)));
      }
      CollectParens(node.as_let_body(), 0, scope, out);
      scope.resize(base);
      return;
    }
    case NodeKind::LambdaCall: {
      Parenthesize(node, false, out);
      const AstNode& callee = node.as_lambda_call_callee();
      Parenthesize(callee, !CalleePrintsBare(callee), out);
      CollectParens(callee, 0, scope, out);
      for (std::uint32_t i = 0; i < node.as_lambda_call_arity(); ++i) {
        CollectParens(node.as_lambda_call_arg(i), 0, scope, out);
      }
      return;
    }
    // Leaves, and array constants, whose elements never take parentheses.
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ArrayLiteral:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      Parenthesize(node, false, out);
      return;
  }
}

}  // namespace detail
}  // namespace parser
}  // namespace formulon
