//
// Free queries over parsed AST nodes: sheet-reference detection, volatile and
// dynamic-reference function names, TRIMREF helpers and spill-anchor checks.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "parser/ast.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "sheet_name.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace parser {

std::uint32_t range_token_width(const AstNode& range, std::uint32_t i) noexcept {
  if (i + 1U >= range.as_range_arity()) {
    return 1U;
  }
  if (range.as_range_spliced(i)) {
    return 2U;
  }
  const AstNode& first = range.as_range_operand(i);
  const AstNode& second = range.as_range_operand(i + 1U);
  // A corner written in parentheses stands alone.
  if (first.kind() != NodeKind::Ref || second.kind() != NodeKind::Ref || first.paren_depth() != 0U ||
      second.paren_depth() != 0U) {
    return 1U;
  }
  const Reference& a = first.as_ref();
  const Reference& b = second.as_ref();
  const bool cells = !a.is_full_col && !a.is_full_row && !b.is_full_col && !b.is_full_row;
  return cells && b.sheet.empty() ? 2U : 1U;
}

bool trim_token_forms(const AstNode& range) noexcept {
  const std::uint32_t n = range.as_range_arity();
  std::uint32_t i = 0;
  while (i + 2U < n) {
    i += range_token_width(range, i);
  }
  return i + 2U == n && range_token_width(range, i) == 2U;
}

bool is_self_book_name_ref(const AstNode& node) noexcept {
  return node.kind() == NodeKind::ExternalRef && node.as_external_ref_book() == detail::kSelfBookIndex &&
         node.as_external_ref_path().empty() && node.as_external_ref_sheet().empty() &&
         !node.as_external_ref_name().empty();
}

bool is_book_scope_external_name(const AstNode& node) noexcept {
  return node.kind() == NodeKind::ExternalRef && node.as_external_ref_sheet().empty() &&
         !node.as_external_ref_name().empty() && node.as_external_ref_structured().empty();
}

bool is_external_name_call(const AstNode& node) noexcept {
  return node.kind() == NodeKind::LambdaCall && is_book_scope_external_name(node.as_lambda_call_callee()) &&
         !is_self_book_name_ref(node.as_lambda_call_callee());
}

bool references_other_sheet(const AstNode& root, std::string_view own_sheet,
                            const std::vector<std::string>* sheet_list) {
  const auto other = [&](std::string_view sheet) {
    if (sheet.empty()) {
      return false;
    }
    if (sheet_list == nullptr) {
      return !sheet_names::equal(sheet, own_sheet);
    }
    const std::size_t index = sheet_names::resolve(*sheet_list, sheet);
    return index == sheet_names::kNotFound || (*sheet_list)[index] != own_sheet;
  };
  switch (root.kind()) {
    case NodeKind::Ref:
      return other(root.as_ref().sheet);
    case NodeKind::SpillRef:
      if (root.as_spill_ref_anchor_expr() == nullptr) {
        return other(root.as_spill_ref().sheet);
      }
      break;
    case NodeKind::Ref3D:
      return other(root.as_ref3d_sheet_begin()) || other(root.as_ref3d_sheet_end());
    case NodeKind::ExternalRef:
      return !is_self_book_name_ref(root) && !is_book_scope_external_name(root);
    case NodeKind::ErrorLiteral:
      if (const RefErrorSite* site = root.as_ref_error_site(); site != nullptr) {
        return site->form == RefErrorSite::Form::kDeadSheet || site->form == RefErrorSite::Form::kExternal ||
               (site->form == RefErrorSite::Form::kQualified && other(site->sheet));
      }
      return false;
    default:
      break;
  }
  return any_child_node(root,
                        [&](const AstNode& child) { return references_other_sheet(child, own_sheet, sheet_list); });
}

bool is_cellref_shaped_function_name(std::string_view lexeme) noexcept {
  return strings::case_insensitive_eq(lexeme, "LOG10");
}

std::string_view trim_ref_function_name(TrimRefMode mode) noexcept {
  switch (mode) {
    case TrimRefMode::Leading:
      return "_TRO_LEADING";
    case TrimRefMode::Trailing:
      return "_TRO_TRAILING";
    case TrimRefMode::Both:
      return "_TRO_ALL";
    case TrimRefMode::None:
      break;
  }
  return {};
}

TrimRefMode trim_ref_call_mode(const AstNode& node) noexcept {
  if (node.kind() != NodeKind::Call || node.as_call_arity() != 1U) {
    return TrimRefMode::None;
  }
  for (const TrimRefMode mode : {TrimRefMode::Leading, TrimRefMode::Trailing, TrimRefMode::Both}) {
    if (strings::case_insensitive_eq(node.as_call_name(), trim_ref_function_name(mode))) {
      return mode;
    }
  }
  return TrimRefMode::None;
}

bool is_external_area(const AstNode& node) noexcept {
  if (node.kind() != NodeKind::ExternalRef) {
    return false;
  }
  const Reference& cell = node.as_external_ref_cell();
  return node.as_external_ref_is_range() || cell.is_full_col || cell.is_full_row;
}

bool trim_ref_operator_form(const AstNode& call) noexcept {
  if (trim_ref_call_mode(call) == TrimRefMode::None) {
    return false;
  }
  const AstNode& arg = call.as_call_arg(0);
  if (arg.paren_depth() != 0U) {
    return false;
  }
  switch (arg.kind()) {
    case NodeKind::Ref:
      return arg.as_ref().is_full_col || arg.as_ref().is_full_row;
    case NodeKind::ExternalRef:
      return is_external_area(arg) && !arg.as_external_ref_sheet().empty() && arg.as_external_ref_sheet_end().empty();
    case NodeKind::RangeOp:
      return trim_token_forms(arg);
    default:
      return false;
  }
}

bool trim_area_spill_reads_back(const AstNode& call) noexcept {
  if (!trim_ref_operator_form(call)) {
    return false;
  }
  const AstNode& area = call.as_call_arg(0);
  if (area.kind() != NodeKind::RangeOp || !is_spill_anchor(area)) {
    return false;
  }
  const AstNode& first = area.as_range_operand(0);
  return first.kind() == NodeKind::Ref && first.as_ref().sheet.empty() && first.paren_depth() == 0U;
}

bool is_spill_anchor(const AstNode& node) noexcept {
  switch (node.kind()) {
    case NodeKind::Ref:
      return !node.as_ref().is_full_col && !node.as_ref().is_full_row;
    case NodeKind::Call:
    case NodeKind::NameRef:
      return true;
    case NodeKind::ErrorLiteral:
      return node.as_error_literal() == ErrorCode::Ref;
    case NodeKind::RangeOp:
      // A `cell:cell` area token (`D1:F3#`, `(D1:F3)#`); a longer chain or a spill operand is not one.
      return node.as_range_arity() == 2U && !node.as_range_spliced(0) && range_token_width(node, 0) == 2U;
    default:
      return false;
  }
}

bool is_volatile_function_name(std::string_view name) noexcept {
  static constexpr std::string_view kVolatile[] = {"CELL", "FORMULATEXT", "INDIRECT",  "INFO",  "NOW",    "OFFSET",
                                                   "RAND", "RANDBETWEEN", "RANDARRAY", "SHEET", "SHEETS", "TODAY"};
  for (const std::string_view candidate : kVolatile) {
    if (strings::case_insensitive_eq(name, candidate)) {
      return true;
    }
  }
  return false;
}

bool calls_volatile_function(const AstNode& root) noexcept {
  if (root.kind() == NodeKind::Call && is_volatile_function_name(root.as_call_name())) {
    return true;
  }
  for (const AstNode& child : child_range(root)) {
    if (calls_volatile_function(child)) {
      return true;
    }
  }
  return false;
}

bool is_dynamic_reference_function_name(std::string_view name) noexcept {
  // `INDIRECT` builds its reference from text and `OFFSET` derives one from a
  // base plus runtime displacements; every other volatile function reads the
  // host environment or a reference its caller spelled out.
  return strings::case_insensitive_eq(name, "INDIRECT") || strings::case_insensitive_eq(name, "OFFSET");
}

}  // namespace parser
}  // namespace formulon
