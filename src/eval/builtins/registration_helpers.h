
#ifndef FORMULON_EVAL_BUILTINS_REGISTRATION_HELPERS_H_
#define FORMULON_EVAL_BUILTINS_REGISTRATION_HELPERS_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <string_view>

#include "eval/function_registry.h"
#include "utils/strings.h"

namespace formulon {
namespace eval {
namespace builtins_detail {

using BuiltinImpl = Value (*)(const Value*, std::uint32_t, Arena&);

/// Impl of a host-service stub: the first error argument, else the fixed error `E`.
template <ErrorCode E>
Value fixed_error_stub(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (args[i].is_error()) {
      return args[i];
    }
  }
  return Value::error(E);
}

struct BuiltinRegistration {
  std::string_view name;
  std::uint32_t min_arity;
  std::uint32_t max_arity;
  BuiltinImpl impl;
  bool propagate_errors = true;
  bool accepts_ranges = false;
  bool range_filter_numeric_only = false;
  bool range_filter_bool_coercible = false;
  bool range_filter_a_coerce = false;
  FunctionDef::BlankScalarPolicy blank_scalar_policy = FunctionDef::BlankScalarPolicy::Allow;
  ErrorCode blank_scalar_error = ErrorCode::Value;
  // The auto policy follows the dispatcher: range-aware eager built-ins
  // reduce their flattened inputs, while ordinary eager built-ins broadcast
  // array-valued children. A registration may override this for a less
  // common shape, including an intrinsic array producer.
  FunctionDef::ResultShape result_shape = FunctionDef::ResultShape::kAuto;
  ParamSet atp_params = ParamSet::kNone;
  bool atp_omitted_optional_is_na = false;
  bool last_arg_scalar = false;
  bool absent_on_mac = false;
  bool checks_args_last_first = false;
  const FoldOps* fold = nullptr;
  const OmittedArgDefault* omitted_defaults = nullptr;
  std::uint32_t omitted_default_count = 0;
  bool first_arg_scalar = false;
  GridArg grid_arg = GridArg::kElementError;
  ParamSet pass_params = ParamSet::kNone;
  ParamSet paired_params = ParamSet::kNone;
  NestedElement nested_element = NestedElement::kAsValueError;
  bool first_arg_shapes = false;
};

/// Gives a range-aware reducer its one-value-at-a-time form; see `FoldOps`.
constexpr BuiltinRegistration with_fold(BuiltinRegistration def, const FoldOps* fold) noexcept {
  def.fold = fold;
  return def;
}

/// `def` reading a group cell among an array argument's values by `how`; see `FunctionDef::nested_element`.
constexpr BuiltinRegistration nested(BuiltinRegistration def, NestedElement how) noexcept {
  def.nested_element = how;
  return def;
}

/// `def` passing the error elements of an array argument in each of `params` unstamped (`FunctionDef::pass_params`).
constexpr BuiltinRegistration passing(BuiltinRegistration def, ParamSet params) noexcept {
  def.pass_params = params;
  return def;
}

/// `def` taking its result's shape from an array first argument alone (`FunctionDef::first_arg_shapes`).
constexpr BuiltinRegistration shaped_by_first(BuiltinRegistration def) noexcept {
  def.first_arg_shapes = true;
  return def;
}

/// `def` pairing a reference of several cells with an array literal across `params` (`FunctionDef::paired_params`).
constexpr BuiltinRegistration paired(BuiltinRegistration def, ParamSet params) noexcept {
  def.paired_params = params;
  return def;
}

/// Declares the defaults `def`'s omitted argument slots take; see
/// `FunctionDef::omitted_defaults`.
template <std::size_t N>
constexpr BuiltinRegistration with_omitted_defaults(BuiltinRegistration def,
                                                    const OmittedArgDefault (&defaults)[N]) noexcept {
  def.omitted_defaults = defaults;
  def.omitted_default_count = static_cast<std::uint32_t>(N);
  return def;
}

/// Marks `def` as a former Analysis-ToolPak function, every parameter under the rule; see
/// `FunctionDef::atp_params`.
constexpr BuiltinRegistration analysis_toolpak(BuiltinRegistration def) noexcept {
  def.atp_params = ParamSet::kAll;
  return def;
}

/// `analysis_toolpak` whose omitted optional slots are `#N/A` as well; see
/// `FunctionDef::atp_omitted_optional_is_na`.
constexpr BuiltinRegistration analysis_toolpak_no_omitted_default(BuiltinRegistration def) noexcept {
  def.atp_params = ParamSet::kAll;
  def.atp_omitted_optional_is_na = true;
  return def;
}

/// Marks the last argument of a range-aware `def` as a single value; see
/// `FunctionDef::last_arg_scalar`. The call reduces to one value unless an
/// array there lifts it.
constexpr BuiltinRegistration scalar_last_arg(BuiltinRegistration def) noexcept {
  def.last_arg_scalar = true;
  def.result_shape = FunctionDef::ResultShape::kReduce;
  return def;
}

/// Marks the first argument of a range-aware `def` as a single value; see
/// `FunctionDef::first_arg_scalar`.
constexpr BuiltinRegistration scalar_first_arg(BuiltinRegistration def) noexcept {
  def.first_arg_scalar = true;
  def.result_shape = FunctionDef::ResultShape::kReduce;
  return def;
}

/// Reads a reference grid argument of `def` by its elements' top-left cells; see
/// `FunctionDef::grid_arg`.
constexpr BuiltinRegistration grid_top_left(BuiltinRegistration def) noexcept {
  def.grid_arg = GridArg::kTopLeft;
  return def;
}

/// Reads a reference grid argument of `def` element by element as values; see
/// `FunctionDef::grid_arg`.
constexpr BuiltinRegistration grid_per_value(BuiltinRegistration def) noexcept {
  def.grid_arg = GridArg::kPerValue;
  return def;
}

/// Makes a call of `def` given a reference grid argument #N/A; see
/// `FunctionDef::grid_arg`.
constexpr BuiltinRegistration grid_whole_na(BuiltinRegistration def) noexcept {
  def.grid_arg = GridArg::kWholeNA;
  return def;
}

/// Marks `def` as producing an array result regardless of its inputs.
constexpr BuiltinRegistration array_result(BuiltinRegistration def) noexcept {
  def.result_shape = FunctionDef::ResultShape::kArray;
  return def;
}

/// Marks `def` as a function Mac Excel does not provide; see
/// `FunctionDef::absent_on_mac`.
constexpr BuiltinRegistration absent_on_mac(BuiltinRegistration def) noexcept {
  def.absent_on_mac = true;
  return def;
}

/// Marks `def` as checking its arguments last to first; see
/// `FunctionDef::checks_args_last_first`.
constexpr BuiltinRegistration checks_args_last_first(BuiltinRegistration def) noexcept {
  def.checks_args_last_first = true;
  return def;
}

inline bool registration_name_is(std::string_view name, std::string_view expected) noexcept {
  return strings::case_insensitive_eq(name, expected);
}

template <std::size_t N>
inline bool registration_name_in(std::string_view name, const std::array<std::string_view, N>& names) noexcept {
  for (const std::string_view expected : names) {
    if (registration_name_is(name, expected)) {
      return true;
    }
  }
  return false;
}

inline FunctionDef::ResultShape infer_builtin_result_shape(std::string_view name, bool accepts_ranges) noexcept {
  static constexpr std::array<std::string_view, 17> kBroadcast = {
      "ABS",  "EXP",   "INT",   "LN",  "LOG",      "ROUND",   "ROUNDDOWN",    "ROUNDUP", "SIGN",
      "SQRT", "VALUE", "POWER", "MOD", "QUOTIENT", "CEILING", "ECMA.CEILING", "FLOOR"};
  static constexpr std::array<std::string_view, 15> kReduce = {"SUM",     "SUMSQ", "PRODUCT", "AVERAGE", "MIN",
                                                               "MAX",     "COUNT", "COUNTA",  "CONCAT",  "ROWS",
                                                               "COLUMNS", "AREAS", "SHEETS",  "GCD",     "LCM"};
  if (registration_name_in(name, kBroadcast)) {
    return FunctionDef::ResultShape::kBroadcast;
  }
  if (registration_name_in(name, kReduce)) {
    return FunctionDef::ResultShape::kReduce;
  }
  return accepts_ranges ? FunctionDef::ResultShape::kReduce : FunctionDef::ResultShape::kBroadcast;
}

inline void register_builtin_functions(FunctionRegistry& registry, const BuiltinRegistration* defs, std::size_t count) {
  for (std::size_t i = 0; i < count; ++i) {
    const BuiltinRegistration& def = defs[i];
    FunctionDef fn{def.name, def.min_arity, def.max_arity, def.impl, def.propagate_errors};
    fn.accepts_ranges = def.accepts_ranges;
    fn.range_filter_numeric_only = def.range_filter_numeric_only;
    fn.range_filter_bool_coercible = def.range_filter_bool_coercible;
    fn.range_filter_a_coerce = def.range_filter_a_coerce;
    fn.blank_scalar_policy = def.blank_scalar_policy;
    fn.blank_scalar_error = def.blank_scalar_error;
    fn.result_shape = def.result_shape == FunctionDef::ResultShape::kAuto
                          ? infer_builtin_result_shape(def.name, def.accepts_ranges)
                          : def.result_shape;
    fn.atp_params = def.atp_params;
    fn.atp_omitted_optional_is_na = def.atp_omitted_optional_is_na;
    fn.last_arg_scalar = def.last_arg_scalar;
    fn.absent_on_mac = def.absent_on_mac;
    fn.checks_args_last_first = def.checks_args_last_first;
    fn.fold = def.fold;
    fn.grid_arg = def.grid_arg;
    fn.omitted_defaults = def.omitted_defaults;
    fn.omitted_default_count = def.omitted_default_count;
    fn.first_arg_scalar = def.first_arg_scalar;
    fn.pass_params = def.pass_params;
    fn.paired_params = def.paired_params;
    fn.nested_element = def.nested_element;
    fn.first_arg_shapes = def.first_arg_shapes;
    registry.register_function(fn);
  }
}

}  // namespace builtins_detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_BUILTINS_REGISTRATION_HELPERS_H_
