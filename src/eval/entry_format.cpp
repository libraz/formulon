#include "eval/entry_format.h"

#include <algorithm>
#include <cstdint>

#include "eval/builtin_names.h"
#include "parser/reference.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"

namespace formulon {
namespace eval {
namespace {

using parser::AstNode;
using parser::NodeKind;

struct Walk {
  const Sheet& sheet;
  const StylesTable& styles;

  // The format the cell shows: its own, else its row's, else its column's.
  std::uint16_t cell_format(std::uint32_t row, std::uint32_t col) const {
    const std::uint32_t xf = select_effective_xf(sheet, row, col).xf_index;
    return xf < styles.cell_xfs.size() ? styles.cell_xfs[xf].num_fmt_id : 0U;
  }

  std::uint16_t local_ref(const parser::Reference& ref) const {
    if (!ref.sheet.empty()) {
      return 0U;
    }
    return cell_format(ref.is_full_col ? 0U : ref.row, ref.is_full_row ? 0U : ref.col);
  }

  std::uint16_t operator()(const AstNode& node) const {
    switch (node.kind()) {
      case NodeKind::Ref:
        return local_ref(node.as_ref());
      case NodeKind::SpillRef:
        return node.as_spill_ref_anchor_expr() == nullptr ? local_ref(node.as_spill_ref()) : 0U;
      case NodeKind::RangeOp:
        return range(node);
      case NodeKind::UnaryOp:
        return node.as_unary_op() == parser::UnaryOp::Minus ? (*this)(node.as_unary_operand()) : 0U;
      case NodeKind::BinaryOp:
        return sum_chain(node);
      case NodeKind::Call:
        return call(node);
      default:
        return 0U;
    }
  }

  // A range gives its top-left cell's format.
  std::uint16_t range(const AstNode& node) const {
    if (node.as_range_arity() != 2U) {
      return 0U;
    }
    const AstNode& first = node.as_range_operand(0U);
    const AstNode& last = node.as_range_operand(1U);
    if (first.kind() != NodeKind::Ref || last.kind() != NodeKind::Ref || !first.as_ref().sheet.empty() ||
        !last.as_ref().sheet.empty()) {
      return 0U;
    }
    return cell_format(std::min(first.as_ref().row, last.as_ref().row),
                       std::min(first.as_ref().col, last.as_ref().col));
  }

  // `+` takes the first formatted operand; `-` the same, except that two formatted operands give none.
  std::uint16_t sum_chain(const AstNode& node) const {
    std::uint16_t acc = (*this)(node.as_binary_operand(0U));
    for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
      const parser::BinOp op = node.as_binary_op(i - 1U);
      if (op != parser::BinOp::Add && op != parser::BinOp::Sub) {
        return 0U;
      }
      const std::uint16_t next = (*this)(node.as_binary_operand(i));
      if (op == parser::BinOp::Sub && acc != 0U && next != 0U) {
        acc = 0U;
      } else if (acc == 0U) {
        acc = next;
      }
    }
    return acc;
  }

  std::uint16_t call(const AstNode& node) const {
    const std::uint16_t origin = builtin_entry_number_format(node.as_call_name());
    if (origin != 0U || !builtin_passes_entry_format(node.as_call_name())) {
      return origin;
    }
    for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
      if (const std::uint16_t found = (*this)(node.as_call_arg(i)); found != 0U) {
        return found;
      }
    }
    return 0U;
  }
};

}  // namespace

std::uint16_t entry_number_format(const AstNode& root, const Sheet& sheet, const StylesTable& styles) {
  return Walk{sheet, styles}(root);
}

}  // namespace eval
}  // namespace formulon
