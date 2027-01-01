//
// The static judgements behind a formula record's flags: the dynamic-array
// mark, `fCalcExp`, always-calculate, a volatile call, and where a legacy
// formula shows `@`.
// Declared in `io/xlsb/ptg_writer.h`.

#include <algorithm>
#include <cstdint>
#include <initializer_list>
#include <string_view>
#include <vector>

#include "io/future_functions.h"
#include "io/xlsb/ptg_operand_class.h"
#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/func_id_table.h"
#include "utils/arena.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using detail::FlagScope;
using detail::IsBuiltin;
using detail::kPtgValueClass;
using detail::Shape;
using detail::Shapes;
using detail::Slot;
using detail::SlotClass;

bool IsConstantArray(const parser::AstNode& node);
bool IsOneOf(std::string_view name, std::initializer_list<std::string_view> names);

/// Walker behind `formula_is_dynamic_array`: true when `node`, at `slot`
/// (`root` for the formula's own node), is multi-valued where Excel would
/// otherwise take one value: the root, an operator's operand, or an argument
/// its parameter evaluates element by element (`Shapes::lifts`).
bool MarksDynamic(Shapes& shapes, const parser::AstNode& node, Slot slot, bool root) {
  using parser::NodeKind;
  const Shape shape = shapes.of(node);
  if (shape != Shape::kScalar && (root || slot.operand || Shapes::lifts(slot.letter, shape))) {
    return true;
  }
  switch (node.kind()) {
    case NodeKind::UnaryOp:
      return MarksDynamic(shapes, node.as_unary_operand(), Slot{slot.letter, true}, false);
    case NodeKind::BinaryOp:
      return parser::any_child_node(node, [&](const parser::AstNode& operand) {
        return MarksDynamic(shapes, operand, Slot{slot.letter, true}, false);
      });
    case NodeKind::RangeOp:
      return parser::any_child_node(
          node, [&](const parser::AstNode& operand) { return MarksDynamic(shapes, operand, Slot{'R', false}, false); });
    case NodeKind::IntersectOp:
      return MarksDynamic(shapes, node.as_intersect_lhs(), Slot{'R', false}, false) ||
             MarksDynamic(shapes, node.as_intersect_rhs(), Slot{'R', false}, false);
    case NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        if (MarksDynamic(shapes, node.as_union_child(i), Slot{'R', false}, false)) {
          return true;
        }
      }
      return false;
    case NodeKind::Call: {
      const std::string_view name = node.as_call_name();
      const bool builtin = !shapes.calls_binding(node.as_call_name()) && IsBuiltin(name);
      // ROW, COLUMN and TRANSPOSE over a multi-cell reference mark the formula (`SUM(ROW(INDEX(A1:B2,0,1)))`), except
      // ROW and COLUMN as the direct argument of a forced-array or array parameter (`SUMPRODUCT(ROW(A1:A2))`,
      // `ROWS(ROW(A1:A2))`); TRANSPOSE marks there too (`SUMPRODUCT(TRANSPOSE(A1:A2))`). Over an array they do not.
      const bool transpose = strings::case_insensitive_eq(name, "TRANSPOSE");
      if (builtin && node.as_call_arity() != 0U && (transpose || IsOneOf(name, {"ROW", "COLUMN"})) &&
          (transpose || (slot.letter != 'F' && slot.letter != 'X')) &&
          shapes.of(node.as_call_arg(0)) == Shape::kReference) {
        return true;
      }
      for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
        // A LAMBDA's arguments are bound whole; a built-in's argument itself is judged here, its parts below.
        const parser::AstNode& arg = node.as_call_arg(i);
        const char letter = parser::xlsb_parameter_class(name, i);
        // An array constant is an array at an `I` parameter in any formula (`SUM(CHOOSE({1;2},A1,A2))`): the call's
        // result is judged where it is used.
        const bool constant_array_slot = letter == 'I' && IsConstantArray(arg);
        // Several areas at a value parameter mark the formula (`ABS((A1:A2,C1:C2))`); at the root they do not.
        const bool union_value = letter == 'V' && arg.kind() == NodeKind::UnionOp;
        if ((builtin && ((!constant_array_slot && Shapes::lifts_argument(name, i, letter, arg, shapes.of(arg))) ||
                         union_value || shapes.lifts_computed_name(letter, arg))) ||
            MarksDynamic(shapes, arg, Slot{builtin && (letter == 'F' || letter == 'X') ? letter : '\0', false},
                         false)) {
          return true;
        }
      }
      return false;
    }
    case NodeKind::LambdaCall:
      for (std::uint32_t i = 0; i < node.as_lambda_call_arity(); ++i) {
        if (MarksDynamic(shapes, node.as_lambda_call_arg(i), Slot{}, false)) {
          return true;
        }
      }
      return false;
    case NodeKind::LetBinding: {
      const std::uint32_t n = node.as_let_binding_count();
      bool marks = false;
      for (std::uint32_t i = 0; i < n; ++i) {
        marks = marks || MarksDynamic(shapes, node.as_let_binding_expr(i), Slot{'S', false}, false);
        shapes.bind(node.as_let_binding_name(i), shapes.of(node.as_let_binding_expr(i)));
      }
      marks = marks || MarksDynamic(shapes, node.as_let_body(), Slot{'S', false}, root);
      shapes.unbind(n);
      return marks;
    }
    case NodeKind::ImplicitIntersection:
      // The operand is intersected; what it is computed from is not.
      return MarksDynamic(shapes, node.as_implicit_intersection_operand(), Slot{'Y', false}, false);
    default:
      // Leaves, `#`, and a LAMBDA, whose body is evaluated where it is called.
      return false;
  }
}

/// True when `node` is an array constant, or an operator whose array operands all are (`{">","="}&0`).
bool IsConstantArray(const parser::AstNode& node) {
  using parser::NodeKind;
  bool any = false;
  switch (node.kind()) {
    case NodeKind::ArrayLiteral:
      return true;
    case NodeKind::UnaryOp:
      return IsConstantArray(node.as_unary_operand());
    case NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        const parser::AstNode& operand = node.as_binary_operand(i);
        if (IsConstantArray(operand)) {
          any = true;
        } else if (operand.kind() != NodeKind::Literal || operand.as_literal().is_ref()) {
          return false;
        }
      }
      return any;
    default:
      return false;
  }
}

bool IsOneOf(std::string_view name, std::initializer_list<std::string_view> names) {
  return std::any_of(names.begin(), names.end(),
                     [&](std::string_view fn) { return strings::case_insensitive_eq(name, fn); });
}

/// Where a reference a node produces is used: `iterated` by a parameter that
/// takes an array of references in an array context, or `kept` as a
/// reference by a parameter that is neither value nor array class.
struct Use {
  bool iterated = false;
  bool kept = false;
  /// A value parameter of a formula saved without the mark that takes an array in Excel 365 (`TRANSPOSE`).
  bool narrowed = false;
  /// Evaluated as an array only because an array parameter (`ROWS`) holds it directly.
  bool forced_by_array_parameter = false;
  /// An `I` parameter that takes its argument whole (`TYPE`), not element by element.
  bool whole = false;
};

/// Walker behind `legacy_intersections`: where Excel 365 shows an `@` in a
/// formula saved without the dynamic-array mark (cell by cell
/// as in its formula2 text). A multi-valued node takes one wherever an
/// area would be value class.
class LegacyIntersections {
 public:
  LegacyIntersections(const NameShapes& names, std::vector<const parser::AstNode*>& out)
      : shapes_(names, /*lifting=*/false), out_(out) {}

  /// `covered` when the value of `node` is already the value of an
  /// intersected node, the body of an intersected LET or LAMBDA call: it
  /// takes no second `@` (`@LET(a,A1:A3,a)`).
  void walk(const parser::AstNode& node, Slot slot, bool root, bool covered = false, Use use = {}) {
    // Everything under a forced-array or array parameter is evaluated as an
    // array, nested calls included (`SUMPRODUCT(ABS(A1:A2))`,
    // `XMATCH(TRUE,ISBLANK(B1:B3))` show no `@`).
    // A computed array takes the class of a value where an area would be array class (`TYPE(@INDEX({1;2;3},2))`).
    const bool intersects_spread = this->intersects_spread(node, use);
    const Shape shape = intersects_spread ? shapes_.of_unspread(node) : shapes_.of(node);
    bool value_slot = root || SlotClass(slot, shape == Shape::kReference, PtgEvaluation::kLegacy) == kPtgValueClass;
    if (!root && IsConstantArray(node) &&
        (slot.letter == 'I' || slot.letter == 'S' || (slot.letter == 'V' && array_ok_))) {
      // An array constant, or an operator over array constants, is an array in an `I` or `S` parameter
      // (`CHOOSE({1;2},1,2)`, `SUM({1,2}*{3,4})`), and in a value parameter where an array is accepted
      // (`SUM(ABS({-1,-2}))`, `SUM(COUNTIFS(A1:A3,{">","="}&0))`); an operand takes its operator's parameter.
      value_slot = false;
    } else if (!root && !slot.operand) {
      if (shape == Shape::kArray && node.kind() == parser::NodeKind::Call) {
        const std::string_view name = node.as_call_name();
        // ROW and COLUMN over several cells give one value to an `S` parameter (`SUM(@ROW(A1:A3))`), and an array
        // a built-in always returns gives one to a reference parameter outside an array context (`N(@SEQUENCE(3))`).
        value_slot = value_slot || (slot.letter == 'S' && IsOneOf(name, {"ROW", "COLUMN"})) ||
                     (slot.letter == 'R' && !array_ok_ && parser::xlsb_returns_array(name));
        // An array a built-in always returns is taken whole by such a parameter (`TYPE(TAKE(A1:A3,1))`); INDEX's
        // result is not one of those (`TYPE(@INDEX({1;2;3},2))`).
        if (use.whole && !shapes_.calls_binding(node.as_call_name()) && parser::xlsb_returns_array(name)) {
          value_slot = false;
        }
      }
    }
    // An array of references can never be an array where Excel 365 alone takes one
    // (`TRANSPOSE(@OFFSET(A1:A3,{0;1},0))`).
    const bool narrowed = use.narrowed && spreads_references(node) && !intersects_spread;
    const bool value = !covered && (narrowed || (!in_forced_array_ && value_slot));
    if (node.kind() == parser::NodeKind::ImplicitIntersection) {
      // A written `@` is listed when it is the one Excel would show; its
      // operand never takes a second one.
      const parser::AstNode& operand = node.as_implicit_intersection_operand();
      if (value && shapes_.of(operand) != Shape::kScalar) {
        out_.push_back(&node);
      }
      walk_children(operand, slot, root, /*covered=*/true, use);
      return;
    }
    const bool intersected = value && shape != Shape::kScalar;
    if (intersected) {
      out_.push_back(&node);
    }
    walk_children(node, slot, root, covered || intersected, use);
  }

 private:
  void walk_children(const parser::AstNode& node, Slot slot, bool root, bool covered, Use use) {
    using parser::NodeKind;
    switch (node.kind()) {
      case NodeKind::UnaryOp:
        walk(node.as_unary_operand(), Slot{slot.letter, true}, false);
        return;
      case NodeKind::BinaryOp:
        for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
          walk(node.as_binary_operand(i), Slot{slot.letter, true}, false);
        }
        return;
      case NodeKind::RangeOp:
        for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
          walk(node.as_range_operand(i), Slot{'R', false}, false, false, Use{false, true});
        }
        return;
      case NodeKind::IntersectOp:
        walk(node.as_intersect_lhs(), Slot{'R', false}, false, false, Use{false, true});
        walk(node.as_intersect_rhs(), Slot{'R', false}, false, false, Use{false, true});
        return;
      case NodeKind::UnionOp:
        for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
          walk(node.as_union_child(i), Slot{'R', false}, false, false, Use{false, true});
        }
        return;
      case NodeKind::Call:
        walk_call(node, slot, use);
        return;
      case NodeKind::LambdaCall: {
        for (std::uint32_t i = 0; i < node.as_lambda_call_arity(); ++i) {
          walk(node.as_lambda_call_arg(i), Slot{}, false, false, Use{false, true});
        }
        // A LAMBDA called where it is written runs its body here, and a
        // parameter may be bound to a range (`@LAMBDA(x,@x+1)(2)`).
        const parser::AstNode& callee = node.as_lambda_call_callee();
        if (callee.kind() == NodeKind::Lambda) {
          const std::uint32_t n = callee.as_lambda_param_count();
          for (std::uint32_t i = 0; i < n; ++i) {
            shapes_.bind(callee.as_lambda_param(i), Shape::kReference);
          }
          walk(callee.as_lambda_body(), slot, root, covered);
          shapes_.unbind(n);
        }
        return;
      }
      case NodeKind::LetBinding: {
        const std::uint32_t n = node.as_let_binding_count();
        for (std::uint32_t i = 0; i < n; ++i) {
          walk(node.as_let_binding_expr(i), Slot{}, false);
          shapes_.bind(node.as_let_binding_name(i), shapes_.of(node.as_let_binding_expr(i)));
        }
        walk(node.as_let_body(), slot, root, covered);
        shapes_.unbind(n);
        return;
      }
      default:
        // Leaves; a LAMBDA body is evaluated where it is called, not here.
        return;
    }
  }

  void walk_call(const parser::AstNode& node, Slot slot, Use use) {
    const std::string_view name = node.as_call_name();
    const bool builtin = !shapes_.calls_binding(node.as_call_name()) && IsBuiltin(name);
    // A call that is an array-class operand (`AGGREGATE(15,6,ROW(A1:A3)/ISNUMBER(MATCH(A1:A3,B1:B3,0)),1)`)
    // evaluates its arguments as arrays.
    const bool array_operand = slot.operand && SlotClass(slot, /*area=*/true, PtgEvaluation::kLegacy) != kPtgValueClass;
    const bool builds = builtin && IsOneOf(name, {"OFFSET", "INDIRECT"});
    const bool intersect_spread = intersects_spread(node, use);
    // INDEX and XLOOKUP give one reference: an array constant they would spread over is intersected where the result
    // is used as a reference (`SUBTOTAL(9,INDEX(A1:B3,0,@{1,2}))`).
    const bool picks = builtin && (use.kept || use.iterated) && IsOneOf(name, {"INDEX", "XLOOKUP"});
    const bool per_element = builtin && IsOneOf(name, {"MAP", "REDUCE", "SCAN", "BYROW", "BYCOL"});
    const bool call_array_ok = array_ok_;
    for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
      const parser::AstNode& arg = node.as_call_arg(i);
      const Slot param = builtin ? Slot{shapes_.parameter_class(name, i), false} : Slot{};
      if (per_element && arg.kind() == parser::NodeKind::Lambda) {
        walk_per_element_body(arg);
        continue;
      }
      const bool forced_outside = in_forced_array_;
      const FlagScope forced(in_forced_array_,
                             in_forced_array_ || array_operand || param.letter == 'F' || param.letter == 'X');
      const FlagScope array_ok(array_ok_, array_ok_ || in_forced_array_ || param.letter == 'S');
      if ((builds || picks) && param.letter == 'V' && arg.kind() == parser::NodeKind::ArrayLiteral) {
        if (intersect_spread || picks) {
          out_.push_back(&arg);
        }
        continue;
      }
      if (builds && param.letter == 'V' && shapes_.of_array_operand(arg) != Shape::kScalar) {
        // An area or a computed array is intersected (`OFFSET(A1,@A1:A3,0)`), a computed one at its own operands
        // (`OFFSET(A1,@ROW(A1:A3)-1,0)`), unless a forced-array parameter around the call evaluates it as an array;
        // an array parameter holding the call does not.
        const FlagScope lifted(in_forced_array_,
                               in_forced_array_ && !intersects_arguments(use) && !use.forced_by_array_parameter);
        walk(arg, param, false);
        continue;
      }
      Use arg_use{false, param.letter != 'V' && param.letter != 'F'};
      arg_use.iterated = builtin && call_array_ok && parser::xlsb_iterates_references(name, i);
      arg_use.narrowed = builtin && param.letter == 'V' && parser::xlsb_parameter_class(name, i) != 'V';
      arg_use.forced_by_array_parameter = param.letter == 'X' && !forced_outside && !array_operand;
      arg_use.whole = builtin && param.letter == 'I' && !Shapes::lifts_argument(name, i, 'I', arg, Shape::kArray);
      walk(arg, param, false, false, arg_use);
    }
  }

  /// OFFSET or INDIRECT spread over an array argument builds an array of references. Where that array is neither
  /// iterated nor turned into values, each array argument is intersected instead (`ROWS(OFFSET(A1,@{0;1},0))`).
  bool intersects_spread(const parser::AstNode& node, Use use) {
    return intersects_arguments(use) && spreads_references(node);
  }

  bool intersects_arguments(Use use) const { return !use.iterated && !use.narrowed && (use.kept || !array_ok_); }

  bool spreads_references(const parser::AstNode& node) {
    if (node.kind() != parser::NodeKind::Call || shapes_.calls_binding(node.as_call_name()) ||
        !IsOneOf(node.as_call_name(), {"OFFSET", "INDIRECT"})) {
      return false;
    }
    // OFFSET's base is a reference however many cells it spans. An operator is a value here, as in `Shapes`, until
    // a forced array evaluates it.
    const std::uint32_t first = strings::case_insensitive_eq(node.as_call_name(), "OFFSET") ? 1U : 0U;
    for (std::uint32_t i = first; i < node.as_call_arity(); ++i) {
      if (shapes_.of(node.as_call_arg(i)) == Shape::kArray) {
        return true;
      }
    }
    return false;
  }

  /// The body of a LAMBDA a built-in calls once per element (`MAP(A1:A2,LAMBDA(x,@ROW(x)))`), whose parameters may be
  /// bound to ranges; a body that is a parameter returns that element as it is.
  void walk_per_element_body(const parser::AstNode& lambda) {
    const std::uint32_t n = lambda.as_lambda_param_count();
    for (std::uint32_t i = 0; i < n; ++i) {
      shapes_.bind(lambda.as_lambda_param(i), Shape::kReference);
    }
    const parser::AstNode& body = lambda.as_lambda_body();
    const bool parameter =
        body.kind() == parser::NodeKind::NameRef && body.as_name_sheet().empty() && shapes_.bound(body.as_name());
    {
      const FlagScope array_ok(array_ok_, false);
      const FlagScope forced(in_forced_array_, false);
      walk(body, Slot{}, /*root=*/true, parameter);
    }
    shapes_.unbind(n);
  }

  Shapes shapes_;
  std::vector<const parser::AstNode*>& out_;
  bool in_forced_array_ = false;
  /// An array is accepted here: under an argument evaluated as an array, or an `S` parameter's.
  bool array_ok_ = false;
};

/// True when every node of `node` is one value by its kind alone, so no `@` can stand in it. A kind or a built-in not
/// listed here may still be one value; `LegacyIntersections` judges it.
bool HoldsSingleValuesOnly(const parser::AstNode& node) {
  using parser::NodeKind;
  switch (node.kind()) {
    case NodeKind::Literal:
    case NodeKind::ErrorLiteral:
      return true;
    case NodeKind::Ref:
      return !node.as_ref().is_full_col && !node.as_ref().is_full_row;
    case NodeKind::Call: {
      const std::string_view name = node.as_call_name();
      if (!IsBuiltin(name) || IsOneOf(name, {"INDEX", "OFFSET", "INDIRECT", "XLOOKUP"}) ||
          parser::xlsb_returns_array(name)) {
        return false;
      }
      break;
    }
    case NodeKind::UnaryOp:
    case NodeKind::BinaryOp:
      break;
    default:
      return false;
  }
  return !parser::any_child_node(node, [](const parser::AstNode& child) { return !HoldsSingleValuesOnly(child); });
}

}  // namespace

bool formula_is_dynamic_array(const parser::AstNode& root, const NameShapes& names) {
  Shapes shapes(names);
  return MarksDynamic(shapes, root, Slot{}, /*root=*/true);
}

namespace {

/// `node` is the value `name_sets_calc_exp` looks for, or reaches one through operators.
bool ValueSetsCalcExp(const parser::AstNode& node, const parser::ParenCounts& parens) {
  using parser::NodeKind;
  if (parens.count(&node) != 0U) {
    return false;
  }
  switch (node.kind()) {
    case NodeKind::Call: {
      // A call through a name (a LAMBDA, or one Excel does not know) counts as a LAMBDA call.
      const std::string_view name = node.as_call_name();
      return !IsBuiltin(name) || parser::xlsb_sets_calc_exp(name);
    }
    case NodeKind::LetBinding:
    case NodeKind::Lambda:
    case NodeKind::LambdaCall:
    case NodeKind::SpillRef:
      return true;
    case NodeKind::UnaryOp:
      return ValueSetsCalcExp(node.as_unary_operand(), parens);
    case NodeKind::BinaryOp:
    case NodeKind::RangeOp:
      return parser::any_child_node(node,
                                    [&](const parser::AstNode& operand) { return ValueSetsCalcExp(operand, parens); });
    default:
      return false;
  }
}

/// `node` refers, anywhere within it, to a defined name `names` flags.
bool RefersToCalcExpName(const parser::AstNode& node, const NameShapes& names) {
  const bool name_ref = node.kind() == parser::NodeKind::NameRef ||
                        (node.kind() == parser::NodeKind::Call && !IsBuiltin(node.as_call_name()));
  if (name_ref && names && names(node).calc_exp) {
    return true;
  }
  for (const parser::AstNode& child : parser::child_range(node)) {
    if (RefersToCalcExpName(child, names)) {
      return true;
    }
  }
  return false;
}

/// A LET / LAMBDA name in scope; `value` marks a LET name bound to something other than a LAMBDA.
struct LocalName {
  std::string_view name;
  bool value = false;
};

/// The innermost binding of `name`, or null when it is not a local name.
const LocalName* FindLocal(const std::vector<LocalName>& bound, std::string_view name) {
  for (auto it = bound.rbegin(); it != bound.rend(); ++it) {
    if (strings::case_insensitive_eq(it->name, name)) {
      return &*it;
    }
  }
  return nullptr;
}

/// `name` is a LET / LAMBDA name in scope.
bool IsBoundName(const std::vector<std::string_view>& bound, std::string_view name) {
  return std::any_of(bound.begin(), bound.end(),
                     [&](std::string_view b) { return strings::case_insensitive_eq(b, name); });
}

/// Strips only the future-function prefixes: lexical and defined-name lookup see add-in prefixes as written.
std::string_view HostCallLookupName(std::string_view name) {
  for (const std::string_view prefix : {parser::kFnWsPrefix, parser::kFnPrefix}) {
    if (name.size() > prefix.size() && strings::case_insensitive_starts_with(name, prefix)) {
      return name.substr(prefix.size());
    }
  }
  return name;
}

/// Returns the callee's registration state.
HostRecalc LookupHost(HostFunctionRecalc host, std::string_view written) {
  return host.lookup != nullptr ? host.lookup(host.context, written) : HostRecalc::kAbsent;
}

/// Whether `written` is a built-in of some host that `host` lacks, so a call to it is an unknown call there.
bool LackedByHost(ExcelHost host, std::string_view written) {
  return !call_binds_builtin(host, written) &&
         (call_binds_builtin(ExcelHost::kMac365, written) || call_binds_builtin(ExcelHost::kWin365, written));
}

/// Includes the flags of a registered host call.
void IncludeHostCall(HostRecalc registered, FormulaRecalcFlags& flags) {
  flags.calls_registered_host = true;
  flags.always_calculates |= registered == HostRecalc::kAlways;
}

/// An already volatile formula still needs host presence to interpret the stored cell mark.
void CollectRecalcFlags(const parser::AstNode& node, const NameShapes& names, std::vector<LocalName>& bound,
                        HostFunctionRecalc host, FormulaRecalcFlags& flags) {
  using parser::NodeKind;
  if (flags.always_calculates && (host.lookup == nullptr || flags.calls_registered_host)) {
    return;
  }
  const auto is_bound = [&](std::string_view name) { return FindLocal(bound, name) != nullptr; };
  const auto include_shape = [&](NameShape shape) {
    flags.always_calculates |= shape.always_calculates;
    flags.calls_registered_host |= shape.calls_registered_host;
  };
  switch (node.kind()) {
    case NodeKind::Call: {
      const std::string_view written = node.as_call_name();
      if (parser::is_volatile_function_name(written)) {
        flags.always_calculates = true;
      } else if (!IsBuiltin(written) || LackedByHost(host.excel, written)) {
        const bool written_bound = is_bound(written);
        const NameShape written_shape = names && !written_bound ? names(node) : NameShape{};
        const HostRecalc registered = LookupHost(host, written);
        if (registered != HostRecalc::kAbsent) {
          const std::string_view lookup = HostCallLookupName(written);
          bool shadowed = written_bound || written_shape.defined;
          if (lookup != written) {
            shadowed = is_bound(lookup);
            if (names && !shadowed) {
              Arena arena;
              if (const parser::AstNode* unprefixed = parser::make_call(arena, lookup, nullptr, 0U)) {
                shadowed = names(*unprefixed).defined;
              }
            }
          }
          if (!shadowed) {
            IncludeHostCall(registered, flags);
            break;
          }
        }
        if (!written_bound) {
          include_shape(written_shape);
          flags.always_calculates |= !written_shape.defined;
        } else {
          // `LET(B,5,B(1))` calls a value, not a function.
          flags.always_calculates |= FindLocal(bound, written)->value;
        }
      }
      break;
    }
    case NodeKind::NameRef:
    case NodeKind::ExternalRef:
      if (names && ((node.kind() == NodeKind::NameRef && !is_bound(node.as_name())) ||
                    (node.kind() == NodeKind::ExternalRef && parser::is_self_book_name_ref(node)))) {
        include_shape(names(node));
      }
      break;
    case NodeKind::LambdaCall: {
      if (parser::is_external_name_call(node)) {
        const HostRecalc registered = LookupHost(host, node.as_lambda_call_callee().as_external_ref_name());
        if (registered != HostRecalc::kAbsent) {
          IncludeHostCall(registered, flags);
        } else {
          flags.always_calculates = true;
        }
        break;
      }
      // A call through a reference (A1(1)) is not a call to a known function; a built-in's bare name (`(SUM)(1)`) is.
      const parser::AstNode& callee_node = node.as_lambda_call_callee();
      const NodeKind callee = callee_node.kind();
      if (callee == NodeKind::NameRef && callee_node.as_name_sheet().empty() && !is_bound(callee_node.as_name()) &&
          !(names && names(callee_node).defined) && IsBuiltin(callee_node.as_name())) {
        flags.always_calculates |= parser::is_volatile_function_name(callee_node.as_name());
        break;
      }
      flags.always_calculates |=
          callee != NodeKind::Lambda && callee != NodeKind::LambdaCall && callee != NodeKind::Call;
      break;
    }
    case NodeKind::LetBinding: {
      const std::size_t depth = bound.size();
      for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
        CollectRecalcFlags(node.as_let_binding_expr(i), names, bound, host, flags);
        bound.push_back({node.as_let_binding_name(i), node.as_let_binding_expr(i).kind() != NodeKind::Lambda});
      }
      CollectRecalcFlags(node.as_let_body(), names, bound, host, flags);
      bound.resize(depth);
      return;
    }
    case NodeKind::Lambda: {
      const std::size_t depth = bound.size();
      for (std::uint32_t i = 0; i < node.as_lambda_param_count(); ++i) {
        bound.push_back({node.as_lambda_param(i)});
      }
      CollectRecalcFlags(node.as_lambda_body(), names, bound, host, flags);
      bound.resize(depth);
      return;
    }
    default:
      break;
  }
  for (const parser::AstNode& child : parser::child_range(node)) {
    CollectRecalcFlags(child, names, bound, host, flags);
  }
}

/// Walker behind `function_value_refs`; `bound` holds the LET / LAMBDA names in scope.
void CollectFunctionValues(const parser::AstNode& node, const NameShapes& names, std::vector<std::string_view>& bound,
                           std::vector<const parser::AstNode*>& out) {
  using parser::NodeKind;
  const std::size_t depth = bound.size();
  switch (node.kind()) {
    case NodeKind::NameRef: {
      const std::string_view name = node.as_name();
      const bool is_bound = IsBoundName(bound, name);
      if (node.as_name_sheet().empty() && !is_bound && !(names && names(node).defined) && IsBuiltin(name)) {
        out.push_back(&node);
      }
      return;
    }
    case NodeKind::LetBinding:
      for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
        CollectFunctionValues(node.as_let_binding_expr(i), names, bound, out);
        bound.push_back(node.as_let_binding_name(i));
      }
      CollectFunctionValues(node.as_let_body(), names, bound, out);
      bound.resize(depth);
      return;
    case NodeKind::Lambda:
      for (std::uint32_t i = 0; i < node.as_lambda_param_count(); ++i) {
        bound.push_back(node.as_lambda_param(i));
      }
      CollectFunctionValues(node.as_lambda_body(), names, bound, out);
      bound.resize(depth);
      return;
    default:
      for (const parser::AstNode& child : parser::child_range(node)) {
        CollectFunctionValues(child, names, bound, out);
      }
      return;
  }
}

}  // namespace

std::vector<const parser::AstNode*> function_value_refs(const parser::AstNode& root, const NameShapes& names) {
  std::vector<std::string_view> bound;
  std::vector<const parser::AstNode*> out;
  CollectFunctionValues(root, names, bound, out);
  return out;
}

bool name_sets_calc_exp(const parser::AstNode& root, const NameShapes& names) {
  parser::ParenCounts parens;
  parser::collect_parenthesized_nodes(root, parens);
  return ValueSetsCalcExp(root, parens) || RefersToCalcExpName(root, names);
}

FormulaRecalcFlags formula_recalc_flags(const parser::AstNode& root, const NameShapes& names, HostFunctionRecalc host) {
  FormulaRecalcFlags flags{};
  std::vector<LocalName> bound;
  CollectRecalcFlags(root, names, bound, host, flags);
  return flags;
}

std::vector<const parser::AstNode*> legacy_intersections(const parser::AstNode& root, const NameShapes& names) {
  std::vector<const parser::AstNode*> out;
  if (HoldsSingleValuesOnly(root)) {
    return out;
  }
  LegacyIntersections(names, out).walk(root, Slot{}, /*root=*/true);
  return out;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
