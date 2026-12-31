#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/builtin_names.h"
#include "io/future_functions.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_encoder.h"
#include "io/xlsb/ptg_operand_class.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "parser/func_id_table.h"
#include "utils/status_macros.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

Expected<void, Error> Encoder::emit_call(const parser::AstNode& node) {
  // A call that can return a reference keeps reference class where its
  // parameter takes one (`ROWS(OFFSET(A1,0,0))` -> 0x22).
  const bool reference_slot = std::exchange(call_in_reference_slot_, false);
  const std::uint8_t result_class = std::exchange(call_class_, kPtgValueClass);
  // A named LAMBDA's token outside the formulas it is known for stays value class.
  const std::uint8_t name_call_class = reference_slot    ? kPtgReferenceClass
                                       : measured_calls_ ? result_class
                                                         : kPtgValueClass;
  const std::string_view raw_name = node.as_call_name();
  const std::string_view record_name = callee_record_name(raw_name);
  const std::string_view name = record_name;
  // The arguments take the call's array evaluation unless its result is a reference or an array.
  const FlagScope args_array(call_args_array_,
                             std::exchange(call_array_, false) && !parser::xlsb_result_ends_array_context(name));
  // Excel stores REDUCE as a call that may return a reference too, though the engine gives its accumulator's value.
  const bool reference_result =
      reference_slot && (eval::builtin_returns_reference(name) || strings::case_insensitive_eq(name, "REDUCE"));
  // A call spelled as a built-in of the host binds the built-in, not a LET / LAMBDA name.
  if (in_let_scope(node.as_call_name()) && !call_binds_builtin(host_, name)) {
    return emit_name_call(node, name_call_class, node.as_call_name());
  }
  if (const std::string_view addin_name = xlsb_addin_function_name(node.as_call_name()); !addin_name.empty()) {
    return emit_addin_call(node, addin_name, name_call_class);
  }
  if (UsesHiddenNameRoute(name)) {
    return emit_future_function_call(node, name,
                                     reference_result  ? kPtgReferenceClass
                                     : measured_calls_ ? result_class
                                                       : kPtgValueClass);
  }
  const parser::XlsbFuncEntry* entry = parser::lookup_func_by_name(name);
  if (entry == nullptr && find_name_key(name_table_, record_name) != name_table_.end()) {
    return emit_name_call(node, name_call_class, record_name);
  }
  if (entry == nullptr) {
    // A callee with no id whose name the caller's table lacks. Encoding it
    // through the hidden-name route would make real Excel resolve a
    // hidden `_xlfn.<NAME>` that does not exist (#NAME?), and guessing an
    // id would silently substitute a different function — so the encode
    // fails instead. A callee Excel really has no id for takes that route
    // only by being enumerated in `io::xlsb_uses_hidden_name`.
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: no XLSB function id known for callee",
                      std::string(kCtx) + std::string(" fn=") + std::string(name));
  }
  const std::uint8_t token_class = reference_result ? kPtgReferenceClass : result_class;
  // An enclosing array evaluation stops at the arguments of OFFSET, INDIRECT or INDEX written at reference class
  // (`SUM(ROW(OFFSET(P3,0,0,Z1,1)))` keeps Z1 at value class); a call passing an argument through (IF) carries it.
  const bool is_index = strings::case_insensitive_eq(name, "INDEX");
  const bool stops_array_context =
      measured_calls_ && reference_result &&
      (is_index || strings::case_insensitive_eq(name, "OFFSET") || strings::case_insensitive_eq(name, "INDIRECT"));
  const FlagScope scope(
      in_array_operand_,
      !stops_array_context && (in_array_operand_ || (measured_calls_ && token_class == kPtgArrayClass)));
  const std::uint32_t arity = node.as_call_arity();
  std::vector<std::size_t> gotos;
  if (strings::case_insensitive_eq(name, "IF") && (arity == 2U || arity == 3U)) {
    RETURN_IF_ERROR(emit_call_arg(node, name, 0U));
    const std::size_t attr_if = emit_attr(PtgAttrKind::If);
    RETURN_IF_ERROR(emit_call_arg(node, name, 1U));
    if (arity == 2U) {
      emit_space(node, parser::WhitespaceSlot::kBeforeText);
    }
    gotos.push_back(emit_attr(PtgAttrKind::Goto));
    RETURN_IF_ERROR(patch_u16(attr_if + 2U, out_.size() - (attr_if + 4U)));
    if (arity == 3U) {
      RETURN_IF_ERROR(emit_call_arg(node, name, 2U));
      emit_space(node, parser::WhitespaceSlot::kBeforeText);
      gotos.push_back(emit_attr(PtgAttrKind::Goto));
    }
  } else if (strings::case_insensitive_eq(name, "CHOOSE") && arity >= 2U) {
    RETURN_IF_ERROR(emit_call_arg(node, name, 0U));
    // PtgAttrChoose: the choice count, then one offset per choice and one
    // past the last, each from the start of that offset table.
    const std::size_t table = emit_attr(PtgAttrKind::Choose, static_cast<std::uint16_t>(arity - 1U)) + 4U;
    out_.resize(table + 2U * arity);
    for (std::uint32_t i = 1; i < arity; ++i) {
      RETURN_IF_ERROR(patch_u16(table + 2U * (i - 1U), out_.size() - table));
      RETURN_IF_ERROR(emit_call_arg(node, name, i));
      if (i + 1U == arity) {
        emit_space(node, parser::WhitespaceSlot::kBeforeText);
      }
      gotos.push_back(emit_attr(PtgAttrKind::Goto));
    }
    RETURN_IF_ERROR(patch_u16(table + 2U * (arity - 1U), out_.size() - table));
  } else if (strings::case_insensitive_eq(name, "IFERROR") && arity == 2U) {
    RETURN_IF_ERROR(emit_call_arg(node, name, 0U));
    const std::size_t attr_if_error = emit_attr(PtgAttrKind::IfError);
    RETURN_IF_ERROR(emit_call_arg(node, name, 1U));
    emit_space(node, parser::WhitespaceSlot::kBeforeText);
    RETURN_IF_ERROR(patch_u16(attr_if_error + 2U, out_.size() - (attr_if_error + 4U)));
    gotos.push_back(emit_attr(PtgAttrKind::Goto));
  } else {
    for (std::uint32_t i = 0; i < arity; ++i) {
      // INDEX takes its row, column and area numbers at value class at any class of its own
      // (`TRANSPOSE(INDEX(P3:Q4,Z1,0))` keeps Z1 at 0x44).
      const FlagScope numbers(in_array_operand_, in_array_operand_ && !(measured_calls_ && is_index && i > 0U));
      RETURN_IF_ERROR(emit_call_arg(node, name, i));
    }
  }
  // Each PtgAttrGoto lands on the last byte of the call token that follows.
  const auto patch_gotos = [&]() -> Expected<void, Error> {
    for (const std::size_t at : gotos) {
      RETURN_IF_ERROR(patch_u16(at + 2U, out_.size() - (at + 4U) - 1U));
    }
    return Expected<void, Error>::Ok();
  };
  if (arity == 0U) {
    emit_space(node, parser::WhitespaceSlot::kBeforeClose);
  }
  // The run before the name follows the arguments, ahead of the call token or, above, of the last jump to it.
  if (gotos.empty()) {
    emit_space(node, parser::WhitespaceSlot::kBeforeText);
  }
  // Excel 365 stores a one-argument SUM as `PtgAttrSum` rather than a call.
  if (arity == 1U && strings::case_insensitive_eq(name, "SUM")) {
    emit_u8(out_, kPtgAttr);
    emit_u8(out_, static_cast<std::uint8_t>(PtgAttrKind::Sum));
    emit_u16(out_, 0);
    return Expected<void, Error>::Ok();
  }
  const bool use_var = entry->variadic || entry->arg_min != entry->arg_max;
  if (use_var) {
    if (arity > 0xFF) {
      return unsupported_node("Call(arity>255)");
    }
    emit_u8(out_, ClassedPtg(kPtgFuncVar, token_class));  // PtgFuncVar result
    emit_u8(out_, static_cast<std::uint8_t>(arity));
    emit_u16(out_, entry->id);
  } else {
    if (arity != entry->arg_min) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: fixed-arity function arity mismatch",
                        std::string(kCtx) + std::string(" fn=") + std::string(name));
    }
    emit_u8(out_, ClassedPtg(kPtgFunc, token_class));  // PtgFunc result
    emit_u16(out_, entry->id);
  }
  return patch_gotos();
}

std::string_view Encoder::callee_record_name(std::string_view raw_name) const {
  const std::string_view normalized_name = xlsb_user_function_record_name(raw_name);
  if (normalized_name != raw_name && find_name_key(name_table_, raw_name) != name_table_.end()) {
    return raw_name;
  }
  return normalized_name;
}

Expected<void, Error> Encoder::emit_call_arg(const parser::AstNode& node, std::string_view name, std::uint32_t i) {
  const char letter = parser::xlsb_parameter_class(name, i);
  // In a name's body a value parameter of a call returning a reference or an array stays value class
  // (`SEQUENCE(A1)` -> 0x5A, `ABS(A1)` -> 0x7A).
  const bool one_value =
      name_body_ && letter == 'V' && (parser::xlsb_sets_calc_exp(name) || parser::xlsb_result_ends_array_context(name));
  const FlagScope scope(in_array_operand_, in_array_operand_ && !one_value);
  next_slot_ = Slot{letter, false, rule_ && (call_args_array_ || parser::xlsb_argument_array_context(name, i))};
  RETURN_IF_ERROR(emit(node.as_call_arg(i)));
  if (i + 1U == node.as_call_arity()) {
    emit_space(node, parser::WhitespaceSlot::kBeforeClose);
  }
  return Expected<void, Error>::Ok();
}

std::size_t Encoder::emit_attr(PtgAttrKind kind, std::uint16_t data) {
  const std::size_t at = out_.size();
  emit_u8(out_, kPtgAttr);
  emit_u8(out_, static_cast<std::uint8_t>(kind));
  emit_u16(out_, data);
  return at;
}

Expected<void, Error> Encoder::patch_u16(std::size_t at, std::size_t value, const char* what) {
  if (value > 0xFFFFU) {
    return unsupported_node(what);
  }
  store_u16(out_.data() + at, static_cast<std::uint16_t>(value));
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_future_function_call(const parser::AstNode& node, std::string_view name,
                                                         std::uint8_t cls) {
  const std::size_t callee_at = out_.size();
  RETURN_IF_ERROR(emit_hidden_callee(name));
  const std::size_t args_at = out_.size();
  const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
  const std::uint32_t arity = node.as_call_arity();
  std::size_t first_end = args_at;
  std::uint32_t union_errors = 0;
  bool union_first = false;
  for (std::uint32_t i = 0; i < arity; ++i) {
    const std::size_t arg_at = out_.size();
    RETURN_IF_ERROR(emit_call_arg(node, name, i));
    if (i == 0U) {
      first_end = out_.size();
    }
    if (node.as_call_arg(i).kind() == parser::NodeKind::UnionOp && mem_err_at_ == arg_at) {
      ++union_errors;
      union_first = i == 0U;
    }
  }
  if (union_errors == 1U) {
    RETURN_IF_ERROR(place_callee_after_first_token(callee_at, args_at, first_end, union_first));
  } else if (name_body_ && arity != 0U && first_end > args_at &&
             out_[args_at] == ClassedPtg(kPtgMemFunc, kPtgValueClass)) {
    // Excel moves the callee into a value-class wrapper of a name body's first argument.
    constexpr std::size_t kMemFuncHeader = 3U;  // ptg, cce
    RETURN_IF_ERROR(place_callee_in_memory_token(callee_at, args_at, kMemFuncHeader, 1U));
  }
  if (arity == 0U) {
    emit_space(node, parser::WhitespaceSlot::kBeforeClose);
  }
  emit_space(node, parser::WhitespaceSlot::kBeforeText);
  // +1 for the name-ref operand.
  return emit_hidden_call_tail(arity + 1, "Call(arity>254, future function)", cls);
}

Expected<void, Error> Encoder::emit_hidden_callee(std::string_view name) {
  const auto it = name_table_.find(xlsb_hidden_function_name(name));
  if (it == name_table_.end()) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                      "xlsb encoder: hidden-name callee has no BrtName registered",
                      std::string(kCtx) + std::string(" fn=") + std::string(name));
  }
  emit_name_ptg(kPtgName, it->second);  // PtgName (reference-class): the callee name-ref
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::place_callee_after_first_token(std::size_t callee_at, std::size_t args_at,
                                                              std::size_t first_end, bool union_first) {
  if (union_first) {
    constexpr std::size_t kMemErrHeader = 7U;  // ptg, err, three unused bytes, cce
    constexpr std::size_t kCceOffset = 5U;
    return place_callee_in_memory_token(callee_at, args_at, kMemErrHeader, kCceOffset);
  }
  constexpr std::size_t kPtgIntBytes = 3U;
  constexpr std::size_t kPtgNumBytes = 9U;
  const std::size_t len = first_end - args_at;
  const std::uint8_t first = out_[args_at];
  if (!((first == kPtgInt && len == kPtgIntBytes) || (first == kPtgNum && len == kPtgNumBytes))) {
    return Expected<void, Error>::Ok();
  }
  std::rotate(out_.begin() + static_cast<std::ptrdiff_t>(callee_at),
              out_.begin() + static_cast<std::ptrdiff_t>(args_at),
              out_.begin() + static_cast<std::ptrdiff_t>(first_end));
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::place_callee_in_memory_token(std::size_t callee_at, std::size_t args_at,
                                                            std::size_t header, std::size_t cce_offset) {
  const std::size_t cce = load_u16(out_.data() + args_at + cce_offset) + (args_at - callee_at);
  RETURN_IF_ERROR(patch_u16(args_at + cce_offset, cce, "memory token (cce>65535)"));
  std::rotate(out_.begin() + static_cast<std::ptrdiff_t>(callee_at),
              out_.begin() + static_cast<std::ptrdiff_t>(args_at),
              out_.begin() + static_cast<std::ptrdiff_t>(args_at + header));
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_spill_ref(const parser::AstNode& node, std::uint8_t cls) {
  RETURN_IF_ERROR(emit_hidden_callee("ANCHORARRAY"));
  if (const parser::AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
    RETURN_IF_ERROR(emit(*anchor));
  } else {
    // Always a PtgFuncVar argument below, so it stays reference-class.
    RETURN_IF_ERROR(emit_ref(node.as_spill_ref(), kPtgReferenceClass));
  }
  // cparams 2: name-ref + one anchor operand.
  return emit_hidden_call_tail(2, "ANCHORARRAY(too many operands)", cls);
}

Expected<void, Error> Encoder::emit_implicit_intersection(const parser::AstNode& node, bool reference_slot) {
  const bool array_mode = name_body_ || evaluation_ == PtgEvaluation::kLegacyArray;
  // At a parameter that takes a reference, `@x` and its operand stay reference class (`SUM(@A1:A2)`).
  const std::uint8_t result_class = reference_slot                    ? kPtgReferenceClass
                                    : array_mode && in_array_operand_ ? kPtgArrayClass
                                                                      : kPtgValueClass;
  RETURN_IF_ERROR(emit_hidden_callee("SINGLE"));
  next_slot_ = Slot{array_mode || reference_slot ? 'R' : parser::xlsb_parameter_class("SINGLE", 0), false};
  RETURN_IF_ERROR(emit(node.as_implicit_intersection_operand()));
  emit_u8(out_, ClassedPtg(kPtgFuncVar, result_class));  // PtgFuncVar result
  emit_u8(out_, 2);                                      // cparams: name-ref + the operand
  emit_u16(out_, kFutureFunctionId);
  return Expected<void, Error>::Ok();
}

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
