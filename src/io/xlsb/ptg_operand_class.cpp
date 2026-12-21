//
// Implementation of the slot-class and result-shape model shared by the Ptg
// encoder and the formula-flag analyses. See `io/xlsb/ptg_operand_class.h`.

#include "io/xlsb/ptg_operand_class.h"

#include <cstdint>
#include <optional>
#include <string_view>
#include <utility>

#include "eval/function_registry.h"
#include "eval/tree_walker_lazy_table.h"
#include "io/future_functions.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/ptg_targets.h"
#include "parser/ast.h"
#include "parser/func_id_table.h"
#include "utils/a1_ref.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {
namespace {

/// Built-ins that return one of their `S` arguments, or an error in its place.
bool PassesArgumentThrough(std::string_view name) {
  for (const std::string_view fn : {"IF", "CHOOSE", "IFERROR", "IFNA"}) {
    if (strings::case_insensitive_eq(name, fn)) {
      return true;
    }
  }
  return false;
}

/// Whether the engine evaluates argument `index` of the built-in `name` element by element.
bool EvaluatesElementwise(std::string_view name, std::uint32_t index) {
  if (const eval::LazyEntry* lazy = eval::find_lazy_entry(name)) {
    return eval::lifts_array_at(*lazy, index);
  }
  const eval::FunctionDef* def = eval::default_registry().lookup(name);
  return def == nullptr || eval::lifts_array_at(*def, index);
}

}  // namespace

bool Shapes::lifts_argument(std::string_view name, std::uint32_t index, char letter, const parser::AstNode& arg,
                            Shape shape) {
  if (letter == 'I' && shape != Shape::kScalar &&
      (shape == Shape::kArray || arg.kind() == parser::NodeKind::SpillRef) && !EvaluatesElementwise(name, index)) {
    return false;
  }
  auto is = [&](std::string_view fn) { return strings::case_insensitive_eq(name, fn); };
  return lifts(letter, shape) ||
         (shape != Shape::kScalar && (((is("VLOOKUP") || is("HLOOKUP")) && index == 2U) ||
                                      ((is("FORMULATEXT") || is("ISFORMULA")) && letter == 'R')));
}

std::uint8_t SlotClass(Slot slot, bool area, PtgEvaluation evaluation) {
  if (slot.operand && (evaluation == PtgEvaluation::kLegacy || evaluation == PtgEvaluation::kLegacyArray)) {
    // A legacy formula intersects an operand unless the parameter takes its
    // operands as arrays (`LOOKUP(2,1/(A1:A5<>""),A1:A5)`, `@INDEX(A1:A5*2,2)`).
    return slot.letter == 'F' || slot.letter == 'X' ? kPtgArrayClass : kPtgValueClass;
  }
  if (slot.operand && evaluation == PtgEvaluation::kConditionalFormat && slot.letter != 0 && slot.letter != 'V') {
    return kPtgArrayClass;
  }
  if (slot.operand) {
    switch (slot.letter) {
      case 'S':
      case 'I':
      case 'Y':
        return area ? kPtgArrayClass : kPtgValueClass;
      case 'F':
      case 'X':
        return kPtgArrayClass;
      default:
        return kPtgValueClass;
    }
  }
  switch (slot.letter) {
    case 'V':
      return kPtgValueClass;
    case 'F':
      return kPtgArrayClass;
    case 'I':
      return area ? kPtgArrayClass : kPtgValueClass;
    case 'Y':
      return area ? kPtgValueClass : kPtgReferenceClass;
    default:
      return kPtgReferenceClass;
  }
}

bool IsBuiltin(std::string_view name) {
  return parser::lookup_func_by_name(name) != nullptr || UsesHiddenNameRoute(name);
}

Shape Shapes::of(const parser::AstNode& node) {
  using parser::NodeKind;
  switch (node.kind()) {
    case NodeKind::Ref:
      return node.as_ref().is_full_col || node.as_ref().is_full_row ? Shape::kReference : Shape::kScalar;
    case NodeKind::RangeOp:
    case NodeKind::SpillRef:
      return Shape::kReference;
    case NodeKind::Ref3D:
      return node.as_ref3d_is_range() || node.as_ref3d_sheet_begin() != node.as_ref3d_sheet_end() ? Shape::kReference
                                                                                                  : Shape::kScalar;
    case NodeKind::IntersectOp:
      // One cell on either side bounds the intersection to it.
      return of(node.as_intersect_lhs()) != Shape::kScalar && of(node.as_intersect_rhs()) != Shape::kScalar
                 ? Shape::kReference
                 : Shape::kScalar;
    case NodeKind::NameRef:
      return name_shape(node);
    case NodeKind::ExternalRef:
      if (parser::is_self_book_name_ref(node)) {
        return name_shape(node);
      }
      if (const std::string_view structured = node.as_external_ref_structured(); !structured.empty()) {
        return structured_payload_is_single_cell(structured) ? Shape::kScalar : Shape::kReference;
      }
      return node.as_external_ref_is_range() || !node.as_external_ref_name().empty() ||
                     !node.as_external_ref_sheet_end().empty() || node.as_external_ref_cell().is_full_col ||
                     node.as_external_ref_cell().is_full_row
                 ? Shape::kReference
                 : Shape::kScalar;
    case NodeKind::StructuredRef:
      return structured_ref_is_single_cell(node) ? Shape::kScalar : Shape::kReference;
    case NodeKind::UnaryOp:
      return !lifting_ || of(node.as_unary_operand()) == Shape::kScalar ? Shape::kScalar : Shape::kArray;
    case NodeKind::BinaryOp:
      return !lifting_ || !parser::any_child_node(
                              node, [this](const parser::AstNode& operand) { return of(operand) != Shape::kScalar; })
                 ? Shape::kScalar
                 : Shape::kArray;
    case NodeKind::ArrayLiteral:
      return Shape::kArray;
    case NodeKind::LambdaCall:
      return Shape::kArray;
    case NodeKind::LetBinding: {
      const std::uint32_t n = node.as_let_binding_count();
      for (std::uint32_t i = 0; i < n; ++i) {
        bind(node.as_let_binding_name(i), of(node.as_let_binding_expr(i)));
      }
      const Shape body = of(node.as_let_body());
      unbind(n);
      return body;
    }
    case NodeKind::Call:
      return call_shape(node);
    case NodeKind::Literal:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
    case NodeKind::UnionOp:
    case NodeKind::ImplicitIntersection:
    case NodeKind::Lambda:
      return Shape::kScalar;
  }
  return Shape::kReference;
}

char Shapes::parameter_class(std::string_view name, std::uint32_t index) const {
  return lifting_ ? parser::xlsb_parameter_class(name, index) : parser::xlsb_legacy_parameter_class(name, index);
}

const std::pair<std::string_view, Shape>* Shapes::binding(const parser::AstNode& node) const {
  if (node.kind() != parser::NodeKind::NameRef || !node.as_name_sheet().empty()) {
    return nullptr;
  }
  for (auto it = scope_.rbegin(); it != scope_.rend(); ++it) {
    if (strings::case_insensitive_eq(it->first, node.as_name())) {
      return &*it;
    }
  }
  return nullptr;
}

Shape Shapes::name_shape(const parser::AstNode& node) const {
  if (const auto* b = binding(node)) {
    return b->second;
  }
  const NameShape shape = defined(node);
  // An undefined built-in name is a function value, one value like a constant.
  const bool function_value = !shape.defined && node.kind() == parser::NodeKind::NameRef &&
                              node.as_name_sheet().empty() && IsBuiltin(canonical_function_name(node.as_name()));
  return shape.scalar || function_value ? Shape::kScalar : Shape::kReference;
}

const parser::AstNode& Shapes::let_value(const parser::AstNode& node) {
  const parser::AstNode* at = &node;
  while (at->kind() == parser::NodeKind::LetBinding) {
    // The body, or the binding it names; a binding naming an earlier one stands for that one's expression.
    const parser::AstNode* next = &at->as_let_body();
    std::uint32_t before = at->as_let_binding_count();
    while (next->kind() == parser::NodeKind::NameRef && next->as_name_sheet().empty()) {
      std::uint32_t i = before;
      while (i-- > 0U && !strings::case_insensitive_eq(at->as_let_binding_name(i), next->as_name())) {
      }
      if (i >= before) {
        break;
      }
      next = &at->as_let_binding_expr(i);
      before = i;
    }
    at = next;
  }
  return *at;
}

bool Shapes::computes_value(const parser::AstNode& body) {
  using parser::NodeKind;
  const parser::AstNode& value = let_value(body);
  switch (value.kind()) {
    case NodeKind::Lambda:
    case NodeKind::ArrayLiteral:
    case NodeKind::BinaryOp:
      return true;
    case NodeKind::Literal:
    case NodeKind::ErrorLiteral:
      // A constant counts only as what a LET gives (`LET(a,1,a)`).
      return &value != &body;
    case NodeKind::Call: {
      const std::string_view name = canonical_function_name(value.as_call_name());
      return IsBuiltin(name);
    }
    default:
      return false;
  }
}

bool Shapes::lifts_computed_name(char letter, const parser::AstNode& arg) const {
  return letter == 'R' && arg.kind() == parser::NodeKind::NameRef && binding(arg) == nullptr && defined(arg).computed;
}

bool Shapes::positive_int(const parser::AstNode& value, std::uint32_t want) const {
  const parser::AstNode& node = let_value(value);
  std::uint32_t n = 0;
  if (node.kind() == parser::NodeKind::Literal && node.as_literal().is_number()) {
    n = positive_ptg_int(node.as_literal().as_number());
  } else if (node.kind() == parser::NodeKind::NameRef && binding(node) == nullptr) {
    n = defined(node).positive_int;
  }
  return n != 0U && (want == 0U || n == want);
}

std::optional<std::pair<std::uint32_t, std::uint32_t>> Shapes::extent(const parser::AstNode& node) const {
  auto one = [&](const parser::Reference& r) {
    return std::make_pair(r.is_full_col ? a1::kMaxRows : 1U, r.is_full_row ? a1::kMaxCols : 1U);
  };
  switch (node.kind()) {
    case parser::NodeKind::Ref:
      return one(node.as_ref());
    case parser::NodeKind::ArrayLiteral:
      // A one-element array constant spans one cell; a longer one is not read as an area (`XLOOKUP(1,{1;2},E2:E3)`).
      if (node.as_array_rows() != 1U || node.as_array_cols() != 1U) {
        return std::nullopt;
      }
      return std::make_pair(1U, 1U);
    case parser::NodeKind::RangeOp: {
      if (node.as_range_arity() != 2U) {
        return std::nullopt;
      }
      const parser::AstNode& lhs = node.as_range_operand(0);
      const parser::AstNode& rhs = node.as_range_operand(1);
      if (lhs.kind() != parser::NodeKind::Ref || rhs.kind() != parser::NodeKind::Ref) {
        return std::nullopt;
      }
      const parser::Reference& a = lhs.as_ref();
      const parser::Reference& b = rhs.as_ref();
      const std::uint32_t rows = a.is_full_col ? a1::kMaxRows : (a.row > b.row ? a.row - b.row : b.row - a.row) + 1U;
      const std::uint32_t cols = a.is_full_row ? a1::kMaxCols : (a.col > b.col ? a.col - b.col : b.col - a.col) + 1U;
      return std::make_pair(rows, cols);
    }
    case parser::NodeKind::NameRef: {
      if (binding(node) != nullptr) {
        return std::nullopt;
      }
      const NameShape s = defined(node);
      if (s.rows == 0U) {
        return std::nullopt;
      }
      return std::make_pair(s.rows, s.cols);
    }
    default:
      return std::nullopt;
  }
}

Shape Shapes::of_array_operand(const parser::AstNode& node) {
  using parser::NodeKind;
  if (node.kind() != NodeKind::UnaryOp && node.kind() != NodeKind::BinaryOp) {
    return of(node);
  }
  return parser::any_child_node(
             node, [this](const parser::AstNode& operand) { return of_array_operand(operand) != Shape::kScalar; })
             ? Shape::kArray
             : Shape::kScalar;
}

Shape Shapes::of_unspread(const parser::AstNode& node) {
  if (node.kind() == parser::NodeKind::Call &&
      strings::case_insensitive_eq(canonical_function_name(node.as_call_name()), "OFFSET")) {
    return offset_shape(node, /*spread=*/false);
  }
  return of(node);
}

Shape Shapes::offset_shape(const parser::AstNode& node, bool spread) {
  // One cell from a one-cell base whose height and width are 1 or absent,
  // unless an array argument makes it an array of references.
  const std::uint32_t arity = node.as_call_arity();
  for (std::uint32_t i = 1; spread && i < arity; ++i) {
    if (of(node.as_call_arg(i)) == Shape::kArray) {
      return Shape::kReference;
    }
  }
  if (arity < 3U || of(node.as_call_arg(0)) != Shape::kScalar ||
      (arity >= 4U && !positive_int(node.as_call_arg(3), 1U)) ||
      (arity >= 5U && !positive_int(node.as_call_arg(4), 1U))) {
    return Shape::kReference;
  }
  return Shape::kScalar;
}

bool Shapes::calls_binding(std::string_view call_name) const {
  return bound(call_name) && !IsBuiltin(canonical_function_name(call_name));
}

bool Shapes::one_match(const parser::AstNode& value) {
  const parser::AstNode& node = let_value(value);
  return node.kind() == parser::NodeKind::Call && !calls_binding(node.as_call_name()) &&
         strings::case_insensitive_eq(canonical_function_name(node.as_call_name()), "MATCH") &&
         node.as_call_arity() >= 2U && of(node.as_call_arg(0)) == Shape::kScalar;
}

Shape Shapes::call_shape(const parser::AstNode& node) {
  const std::string_view name = canonical_function_name(node.as_call_name());
  if (calls_binding(node.as_call_name()) || !IsBuiltin(name)) {
    return Shape::kArray;  // a LAMBDA through a name, or a function Excel does not know
  }
  const std::uint32_t arity = node.as_call_arity();
  auto is = [&](std::string_view fn) { return strings::case_insensitive_eq(name, fn); };
  Shape passed = Shape::kScalar;
  for (std::uint32_t i = 0; i < arity; ++i) {
    const char letter = parameter_class(name, i);
    const Shape arg = of(node.as_call_arg(i));
    if (lifting_ && lifts_argument(name, i, letter, node.as_call_arg(i), arg)) {
      return Shape::kArray;
    }
    // Without lifting, a multi-valued `I` argument still reaches the result
    // of a call that passes its arguments through (`IF(A1:A2,1,0)`).
    if ((letter == 'S' || (!lifting_ && letter == 'I')) && arg != Shape::kScalar && passed != Shape::kArray) {
      passed = arg;
    }
  }
  if (PassesArgumentThrough(name)) {
    return passed;
  }
  if (is("INDEX")) {
    // Positive integer constants, and MATCH of one lookup value at a row or column, pick one cell of a reference by a
    // row alone, and one element of an array only by a row and a column (`INDEX({1;2;3},2)` may still be a row).
    // A union is several areas until an area number picks one.
    const Shape source = arity == 0U || node.as_call_arg(0).kind() == parser::NodeKind::UnionOp
                             ? Shape::kReference
                             : of_array_operand(node.as_call_arg(0));
    if (source == Shape::kScalar) {
      return source;
    }
    // The area number picks which area, never how many cells (`INDEX((A1:A2,C1:C2),1,1,A3)`).
    for (std::uint32_t i = 1; i < arity && i < 3U; ++i) {
      if (!positive_int(node.as_call_arg(i)) && !one_match(node.as_call_arg(i))) {
        return source;
      }
    }
    if (arity >= 3U || (arity == 2U && source == Shape::kReference)) {
      return Shape::kScalar;
    }
    return source;
  }
  if (is("OFFSET")) {
    return offset_shape(node, /*spread=*/true);
  }
  if (is("INDIRECT")) {
    return Shape::kReference;
  }
  if (is("ROW") || is("COLUMN")) {
    return arity != 0U && of(node.as_call_arg(0)) != Shape::kScalar ? Shape::kArray : Shape::kScalar;
  }
  if (is("XLOOKUP")) {
    // One cell when the return array runs along the lookup array: one
    // column for a column (or a single cell), one row for a row.
    if (arity < 3U || passed != Shape::kScalar) {
      return Shape::kReference;
    }
    const auto lookup = extent(node.as_call_arg(1));
    const auto result = extent(node.as_call_arg(2));
    if (!lookup || !result) {
      return Shape::kReference;
    }
    if (lookup->second == 1U) {
      return result->second == 1U ? Shape::kScalar : Shape::kReference;
    }
    if (lookup->first == 1U) {
      return result->first == 1U ? Shape::kScalar : Shape::kReference;
    }
    return Shape::kReference;
  }
  return parser::xlsb_returns_array(name) ? Shape::kArray : Shape::kScalar;
}

}  // namespace detail

bool name_formula_computes_value(const parser::AstNode& body) {
  return detail::Shapes::computes_value(body);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
