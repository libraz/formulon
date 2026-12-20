#include "eval/entry_format.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/text_format/number_format.h"
#include "num_fmt_locale.h"
#include "parser/reference.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using parser::AstNode;
using parser::NodeKind;

// A number format id, or a date minus a date: General that still counts as a formatted operand.
using Found = std::uint32_t;
constexpr Found kExplicitGeneral = 0x10000U;

struct Walk {
  const Workbook& book;
  std::size_t sheet_index;
  const StylesTable& styles;

  // The format the cell shows: its own, else its row's, else its column's.
  std::uint16_t cell_format(std::size_t sheet, std::uint32_t row, std::uint32_t col) const {
    const std::uint32_t xf = select_effective_xf(book.sheet(sheet), row, col).xf_index;
    return xf < styles.cell_xfs.size() ? styles.cell_xfs[xf].num_fmt_id : 0U;
  }

  bool shows(Found id, bool (*test)(std::string_view, text_format::FormatDialect)) const {
    if (id == kExplicitGeneral) {
      return false;
    }
    const std::optional<std::string_view> code =
        effective_num_fmt(styles, static_cast<std::uint16_t>(id), book.excel_profile());
    return code.has_value() && test(*code, text_format::FormatDialect::kStored);
  }

  // The sheet `name` qualifies, this sheet when empty; nullopt for none in the book.
  std::optional<std::size_t> sheet_of(std::string_view name) const {
    if (name.empty()) {
      return sheet_index;
    }
    const std::size_t found = book.sheet_index_by_name(name);
    return found == Workbook::kNoSheet ? std::nullopt : std::optional<std::size_t>(found);
  }

  // The format of a cell on `sheet`; from another sheet only a built-in format passes on.
  Found read_format(std::size_t sheet, std::uint32_t row, std::uint32_t col) const {
    const std::uint16_t id = cell_format(sheet, row, col);
    return sheet == sheet_index || is_builtin_num_fmt_id(id) ? id : 0U;
  }

  Found local_ref(const parser::Reference& ref) const {
    const std::optional<std::size_t> sheet = sheet_of(ref.sheet);
    if (!sheet) {
      return 0U;
    }
    return read_format(*sheet, ref.is_full_col ? 0U : ref.row, ref.is_full_row ? 0U : ref.col);
  }

  Found operator()(const AstNode& node) const {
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
  Found range(const AstNode& node) const {
    if (node.as_range_arity() != 2U) {
      return 0U;
    }
    const AstNode& first = node.as_range_operand(0U);
    const AstNode& last = node.as_range_operand(1U);
    if (first.kind() != NodeKind::Ref || last.kind() != NodeKind::Ref) {
      return 0U;
    }
    const std::optional<std::size_t> sheet = sheet_of(first.as_ref().sheet);
    if (!sheet || (!last.as_ref().sheet.empty() && sheet_of(last.as_ref().sheet) != sheet)) {
      return 0U;
    }
    return read_format(*sheet, std::min(first.as_ref().row, last.as_ref().row),
                       std::min(first.as_ref().col, last.as_ref().col));
  }

  // `+` and `-` take the first formatted operand, except that a calendar date minus a calendar date gives General,
  // which later operands do not replace.
  Found sum_chain(const AstNode& node) const {
    Found acc = (*this)(node.as_binary_operand(0U));
    for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
      const parser::BinOp op = node.as_binary_op(i - 1U);
      if (op != parser::BinOp::Add && op != parser::BinOp::Sub) {
        return 0U;
      }
      const Found next = (*this)(node.as_binary_operand(i));
      if (op == parser::BinOp::Sub && acc != 0U && next != 0U && shows(acc, &text_format::shows_calendar_date) &&
          shows(next, &text_format::shows_calendar_date)) {
        acc = kExplicitGeneral;
      } else if (acc == 0U) {
        acc = next;
      }
    }
    return acc;
  }

  Found call(const AstNode& node) const {
    const std::uint16_t origin = builtin_entry_number_format(node.as_call_name());
    if (origin != 0U || !builtin_passes_entry_format(node.as_call_name())) {
      return origin;
    }
    for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
      if (const Found found = (*this)(node.as_call_arg(i)); found != 0U) {
        return found;
      }
    }
    return 0U;
  }
};

}  // namespace

std::uint16_t entry_number_format(const AstNode& root, const Workbook& book, std::size_t sheet_index) {
  const ScopedEvalProfile profile_scope(book.excel_profile(), book.text_index_unit());
  const Found found = Walk{book, sheet_index, book.styles()}(root);
  return found == kExplicitGeneral ? std::uint16_t{0} : static_cast<std::uint16_t>(found);
}

}  // namespace eval
}  // namespace formulon
