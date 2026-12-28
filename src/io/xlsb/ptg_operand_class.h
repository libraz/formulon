//
// Internal to the Ptg encoder (`ptg_writer.cpp`) and the formula-flag
// analyses: where a node sits (`Slot`), the class bits a reference takes
// there (`SlotClass`), and the result `Shape` Excel judges a node to have.

#ifndef FORMULON_IO_XLSB_PTG_OPERAND_CLASS_H_
#define FORMULON_IO_XLSB_PTG_OPERAND_CLASS_H_

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

// Formula arguments which denote cells and ranges use the reference-class
// base bytes. The result of a function call, in contrast, is a value-class
// Ptg (its low 5-bit type plus class bits `0x40`). Using `| 0x40` on the
// already class-marked base byte had emitted array-class
// references (for example 0x65 instead of PtgArea 0x25), while leaving
// function results in the reference class. Excel repairs those streams.
constexpr std::uint8_t kPtgValueClass = 0x40;

constexpr std::uint8_t kPtgReferenceClass = 0x20;
constexpr std::uint8_t kPtgArrayClass = 0x60;

/// Where a node sits in a formula: the parameter-class letter
/// (`xlsb_parameter_class`) of the built-in argument it is, or is inside,
/// 0 elsewhere; `operand` when it is an operator's operand there; `array`
/// when the slot evaluates as an array (`parser::xlsb_argument_array_context`,
/// carried down through operators and calls that return one value), which
/// rule and validation formulas read.
struct Slot {
  char letter = 0;
  bool operand = false;
  bool array = false;
};

/// Class bits Excel gives a cell (`area == false`) or area reference at
/// `slot` (per parameter; see `xlsb_parameter_class`). Outside
/// every built-in an operand is value class and a direct argument keeps
/// reference class.
std::uint8_t SlotClass(Slot slot, bool area, PtgEvaluation evaluation = PtgEvaluation::kDynamicArray);

/// A node's result as Excel 365 judges it statically (as the
/// dynamic-array marks it gives formulas and the `@`s it shows in legacy
/// ones reflect): one value, a reference that may cover several cells, or an array.
enum class Shape : std::uint8_t { kScalar, kReference, kArray };

/// True when a call to `name` is a built-in Excel knows, by id or by hidden name.
bool IsBuiltin(std::string_view name);

/// `Shape` of formula nodes, tracking the LET / LAMBDA bindings in scope
/// while a walker descends. With `lifting` off, a node is multi-valued only
/// by what it is or returns, not through operators or element-wise
/// evaluation of its arguments: what a legacy formula intersects.
class Shapes {
 public:
  explicit Shapes(const NameShapes& names, bool lifting = true) : names_(names), lifting_(lifting) {}

  /// A multi-valued argument at a direct `letter` parameter, which the
  /// built-in then evaluates element by element: any at a value (`V`) or
  /// `I` parameter, and an array at a reference (`R`) one.
  static bool lifts(char letter, Shape shape) {
    return shape != Shape::kScalar && (letter == 'V' || letter == 'I' || (letter == 'R' && shape == Shape::kArray));
  }

  /// `lifts` for argument `arg` (of shape `shape`) at `index` of the built-in
  /// `name`: VLOOKUP's and HLOOKUP's index, and FORMULATEXT's and ISFORMULA's
  /// reference, also take a multi-valued argument element by element. At an
  /// `I` parameter the function takes whole (TEXTBEFORE's delimiter, TYPE),
  /// only an area does: a spill reference or an array is the value taken.
  static bool lifts_argument(std::string_view name, std::uint32_t index, char letter, const parser::AstNode& arg,
                             Shape shape);

  void bind(std::string_view name, Shape shape) { scope_.emplace_back(name, shape); }
  void unbind(std::size_t count) { scope_.resize(scope_.size() - count); }

  bool bound(std::string_view name) const {
    return std::any_of(scope_.begin(), scope_.end(),
                       [&](const auto& b) { return strings::case_insensitive_eq(b.first, name); });
  }

  /// Whether a call spelled `call_name` calls a LET or LAMBDA binding. A built-in's spelling calls the built-in even
  /// where a binding shares it (`LET(T,LAMBDA(x,x),T(5))` calls T).
  bool calls_binding(std::string_view call_name) const;

  Shape of(const parser::AstNode& node);

  /// `of(node)` where operators evaluate as arrays, as under an array-class
  /// parameter (`INDEX(A1:A5*2,2)` indexes an array even without lifting).
  Shape of_array_operand(const parser::AstNode& node);

  /// `of(node)` when each array argument of an OFFSET call gives it one value
  /// (`OFFSET(A1,@{0;2},0)` is one cell).
  Shape of_unspread(const parser::AstNode& node);

  /// Class of argument `index` of the built-in `name` in the formulas this
  /// model describes: `xlsb_legacy_parameter_class` without lifting.
  char parameter_class(std::string_view name, std::uint32_t index) const;

  /// `name_formula_computes_value` for a name whose formula is `body`.
  static bool computes_value(const parser::AstNode& body);

  /// `arg` names a defined name whose formula computes a value, which a
  /// reference (`R`) parameter takes element by element (`T(nm)`).
  bool lifts_computed_name(char letter, const parser::AstNode& arg) const;

 private:
  const std::pair<std::string_view, Shape>* binding(const parser::AstNode& node) const;

  NameShape defined(const parser::AstNode& node) const { return names_ ? names_(node) : NameShape{}; }

  Shape name_shape(const parser::AstNode& node) const;

  /// The expression `node` stands for: the body of a LET, or the binding that
  /// body names, through bindings naming earlier ones (`LET(x,1,y,x,y)` is
  /// `1`); `node` itself otherwise.
  static const parser::AstNode& let_value(const parser::AstNode& node);

  /// `value` is a positive integer constant Excel stores as `PtgInt` (equal to
  /// `want` unless that is 0), literally, through a name or bound by LET.
  bool positive_int(const parser::AstNode& value, std::uint32_t want = 0U) const;

  /// `value` is MATCH of one lookup value, directly or bound by LET: an
  /// index Excel takes as one row or column of INDEX's source.
  bool one_match(const parser::AstNode& value);

  /// Rows and columns of the one plain rectangle `node` denotes, if it does.
  std::optional<std::pair<std::uint32_t, std::uint32_t>> extent(const parser::AstNode& node) const;

  Shape call_shape(const parser::AstNode& node);

  Shape offset_shape(const parser::AstNode& node, bool spread);

  const NameShapes& names_;
  const bool lifting_;
  std::vector<std::pair<std::string_view, Shape>> scope_;
};

/// Sets `flag` to `value` while it lives.
class FlagScope {
 public:
  FlagScope(bool& flag, bool value) : flag_(flag), saved_(flag) { flag_ = value; }
  ~FlagScope() { flag_ = saved_; }
  FlagScope(const FlagScope&) = delete;
  FlagScope& operator=(const FlagScope&) = delete;

 private:
  bool& flag_;
  const bool saved_;
};

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PTG_OPERAND_CLASS_H_
