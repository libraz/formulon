#include <algorithm>
#include <cstdint>
#include <string>
#include <string_view>

#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_encoder.h"
#include "io/xlsb/ptg_operand_class.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record_writer.h"
#include "parser/formula_prefix.h"
#include "utils/status_macros.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {
namespace {

/// The record name a reference spelled `name` resolves to: a cell-shaped name
/// held as `_xlnm.<cell>` is the plain `<cell>` record.
std::string_view RecordName(std::string_view name) {
  return strings::case_insensitive_eq(parser::cell_shaped_name_prefix(name), parser::kNamePrefix)
             ? parser::cell_shaped_name_bare(name)
             : name;
}

/// The spelling a reference `name` is matched against a scope's bare
/// parameter names with; a `_xlnm.` name is never a parameter.
std::string_view ScopeName(std::string_view name) {
  return strings::case_insensitive_eq(parser::cell_shaped_name_prefix(name), parser::kNamePrefix)
             ? std::string_view()
             : parser::cell_shaped_name_bare(name);
}

}  // namespace

bool Encoder::in_let_scope(std::string_view name) const {
  return std::any_of(let_scope_.begin(), let_scope_.end(), [name = ScopeName(name)](const auto& binding) {
    return !name.empty() && parser::same_param_name(binding.first, name);
  });
}

Expected<void, Error> Encoder::emit_name_ref(std::string_view name, std::uint8_t cls) {
  // A NameRef spelled differently from its binding but equal under the name fold is still that parameter.
  for (auto it = let_scope_.rbegin(); it != let_scope_.rend(); ++it) {
    if (!ScopeName(name).empty() && parser::same_param_name(it->first, ScopeName(name))) {
      emit_name_ptg(ClassedPtg(kPtgName, cls), it->second);  // PtgName
      return Expected<void, Error>::Ok();
    }
  }
  const auto it = find_name_key(name_table_, RecordName(name));
  if (it == name_table_.end()) {
    return name_not_in_table(name);
  }
  emit_name_ptg(ClassedPtg(kPtgName, cls), it->second);  // PtgName
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_sheet_name_ref(std::string_view sheet, std::string_view name, std::uint8_t cls) {
  const int itab = resolve_ixti(sheet_names_, sheet);
  if (itab < 0) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet-qualified name names no sheet",
                      std::string(kCtx) + std::string(" sheet=") + std::string(sheet));
  }
  name = RecordName(name);
  auto it = name_table_.find(sheet_scoped_name_key(itab, name));
  if (it == name_table_.end()) {
    it = name_table_.find(sheet_scoped_name_key(-1, name));
  }
  // A spelling equal only under the wide fold resolves in the same order.
  if (it == name_table_.end()) {
    it = find_wide_name_key(name_table_, sheet_scoped_name_key(itab, name));
  }
  if (it == name_table_.end()) {
    it = find_wide_name_key(name_table_, sheet_scoped_name_key(-1, name));
  }
  if (it == name_table_.end()) {
    return name_not_in_table(name);
  }
  return emit_name_x(it->second, cls);
}

Expected<void, Error> Encoder::emit_self_book_name_ref(std::string_view name, std::uint8_t cls) {
  auto it = name_table_.find(sheet_scoped_name_key(-1, name));
  if (it == name_table_.end()) {
    it = find_wide_name_key(name_table_, sheet_scoped_name_key(-1, name));
  }
  if (it != name_table_.end() && host_itab_ >= 0) {
    const std::string host_key = sheet_scoped_name_key(host_itab_, name);
    if (name_table_.find(host_key) != name_table_.end() ||
        find_wide_name_key(name_table_, host_key) != name_table_.end()) {
      emit_name_ptg(ClassedPtg(kPtgName, cls), it->second);  // PtgName
      return Expected<void, Error>::Ok();
    }
  }
  for (std::size_t itab = 0; it == name_table_.end() && itab < sheet_names_.size(); ++itab) {
    it = name_table_.find(sheet_scoped_name_key(static_cast<std::int32_t>(itab), name));
  }
  // A spelling equal only under the wide fold resolves in the same order.
  for (std::size_t itab = 0; it == name_table_.end() && itab < sheet_names_.size(); ++itab) {
    it = find_wide_name_key(name_table_, sheet_scoped_name_key(static_cast<std::int32_t>(itab), name));
  }
  if (it == name_table_.end()) {
    it = find_name_key(name_table_, name);
  }
  if (it == name_table_.end()) {
    return name_not_in_table(name);
  }
  return emit_name_x(it->second, cls);
}

void Encoder::emit_name_ptg(std::uint8_t tag, std::uint32_t ilbl) {
  emit_u8(out_, tag);
  emit_u32(out_, ilbl);
}

std::string Encoder::param_storage_name(std::string_view bare) {
  return std::string(parser::kParamPrefix) + std::string(parser::param_name_unprefixed(bare));
}

Expected<void, Error> Encoder::name_not_in_table(std::string_view name) {
  return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: name reference not in name table",
                    std::string(kCtx) + std::string(" name=") + std::string(name));
}

Expected<void, Error> Encoder::emit_name_x(std::uint32_t ilbl, std::uint8_t cls, std::uint32_t book) {
  ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(kXtiNoSheet, kXtiNoSheet, book));
  emit_u8(out_, ClassedPtg(kPtgNameX, cls));  // PtgNameX
  emit_u16(out_, ixti);
  emit_u32(out_, ilbl);
  return Expected<void, Error>::Ok();
}

Slot Encoder::LambdaSlot() const {
  // LET's and LAMBDA's arguments, and a LAMBDA call's, evaluate as an array in a rule.
  return Slot{0, false, rule_};
}

Expected<void, Error> Encoder::emit_lambda_call(const parser::AstNode& node, std::uint8_t cls) {
  const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
  next_slot_ = LambdaSlot();
  RETURN_IF_ERROR(emit(node.as_lambda_call_callee()));
  const std::uint32_t arity = node.as_lambda_call_arity();
  for (std::uint32_t i = 0; i < arity; ++i) {
    next_slot_ = LambdaSlot();
    RETURN_IF_ERROR(emit(node.as_lambda_call_arg(i)));
  }
  return emit_hidden_call_tail(arity + 1, "LambdaCall(arity>254)", cls);
}

Expected<void, Error> Encoder::emit_name_call(const parser::AstNode& node, std::uint8_t cls,
                                              std::string_view callee_name) {
  // Unlike a built-in's, the run before a name's call stands ahead of the name token.
  emit_space(node, parser::WhitespaceSlot::kBeforeText);
  RETURN_IF_ERROR(emit_name_ref(callee_name));
  const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
  const std::uint32_t arity = node.as_call_arity();
  for (std::uint32_t i = 0; i < arity; ++i) {
    next_slot_ = LambdaSlot();
    RETURN_IF_ERROR(emit(node.as_call_arg(i)));
  }
  emit_space(node, parser::WhitespaceSlot::kBeforeClose);
  return emit_hidden_call_tail(arity + 1, "Call(arity>254, named LAMBDA)", cls);
}

Expected<void, Error> Encoder::emit_addin_call(const parser::AstNode& node, std::string_view name, std::uint8_t cls) {
  const auto index = sheet_ranges_.find_addin_name(name);
  if (!index) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: add-in name not in table",
                      std::string(kCtx) + std::string(" fn=") + std::string(name));
  }
  const auto book = static_cast<std::uint32_t>(sheet_ranges_.links.size() + index->first + 1U);
  emit_space(node, parser::WhitespaceSlot::kBeforeText);
  RETURN_IF_ERROR(emit_name_x(static_cast<std::uint32_t>(index->second + 1U), kPtgReferenceClass, book));
  const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
  const std::uint32_t arity = node.as_call_arity();
  for (std::uint32_t i = 0; i < arity; ++i) {
    next_slot_ = LambdaSlot();
    RETURN_IF_ERROR(emit(node.as_call_arg(i)));
  }
  emit_space(node, parser::WhitespaceSlot::kBeforeClose);
  return emit_hidden_call_tail(arity + 1, "Call(arity>254, add-in function)", cls);
}

Expected<void, Error> Encoder::emit_lambda(const parser::AstNode& node) {
  const auto it_lambda = name_table_.find(std::string(parser::kFnPrefix) + "LAMBDA");
  if (it_lambda == name_table_.end()) {
    return unsupported_node("Lambda(_xlfn.LAMBDA not registered)");
  }
  emit_name_ptg(kPtgName, it_lambda->second);  // PtgName (reference-class): the LAMBDA name-ref
  const std::uint32_t n = node.as_lambda_param_count();
  const std::uint32_t first_optional = n - node.as_lambda_optional_count();
  for (std::uint32_t i = 0; i < n; ++i) {
    const std::string_view raw_name = parser::cell_shaped_name_bare(node.as_lambda_param(i));
    // The body's uses go through `_xlpm.<name>`; an optional parameter is declared by `_xlop.<name>`.
    const auto it_param = name_table_.find(param_storage_name(raw_name));
    const auto it_declared = i >= first_optional
                                 ? name_table_.find(std::string(parser::kOptionalParamPrefix) +
                                                    std::string(parser::param_name_unprefixed(raw_name)))
                                 : it_param;
    if (it_param == name_table_.end() || it_declared == name_table_.end()) {
      return unsupported_node("Lambda(param name not registered)");
    }
    emit_name_ptg(kPtgName, it_declared->second);  // PtgName (reference-class): the parameter name-ref
    let_scope_.emplace_back(raw_name, it_param->second);
    shapes_.bind(node.as_lambda_param(i), Shape::kArray);  // bound to whatever a call passes
  }
  if (measured_calls_) {
    next_slot_ = Slot{'S', false};
  } else {
    next_slot_ = LambdaSlot();
  }
  auto status = emit(node.as_lambda_body());
  let_scope_.resize(let_scope_.size() - n);
  shapes_.unbind(n);
  RETURN_IF_ERROR(status);
  emit_space(node, parser::WhitespaceSlot::kBeforeText);
  return emit_hidden_call_tail(n + 2, "Lambda(too many parameters)", kPtgValueClass);
}

Expected<void, Error> Encoder::emit_hidden_call_tail(std::uint32_t cparams, const char* too_many, std::uint8_t cls) {
  if (cparams > 0xFF) {
    return unsupported_node(too_many);
  }
  emit_u8(out_, ClassedPtg(kPtgFuncVar, cls));  // PtgFuncVar result
  emit_u8(out_, static_cast<std::uint8_t>(cparams));
  emit_u16(out_, kFutureFunctionId);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_let(const parser::AstNode& node, std::uint8_t cls) {
  const auto it_let = name_table_.find(std::string(parser::kFnPrefix) + "LET");
  if (it_let == name_table_.end()) {
    return unsupported_node("LetBinding(_xlfn.LET not registered)");
  }
  emit_name_ptg(kPtgName, it_let->second);  // PtgName (reference-class): the LET name-ref
  // A rule or a validation evaluates LET's bindings and body as an array.
  const FlagScope scope(in_array_operand_,
                        in_array_operand_ || lets_as_array_ || (measured_calls_ && cls == kPtgArrayClass));
  // Bindings and the body take their argument the way an `S` parameter does.
  const Slot slot = measured_calls_ ? Slot{'S', false} : LambdaSlot();
  const std::uint32_t n = node.as_let_binding_count();
  for (std::uint32_t i = 0; i < n; ++i) {
    const std::string_view raw_name = parser::cell_shaped_name_bare(node.as_let_binding_name(i));
    const auto it_param = name_table_.find(param_storage_name(raw_name));
    if (it_param == name_table_.end()) {
      return unsupported_node("LetBinding(param name not registered)");
    }
    emit_name_ptg(kPtgName, it_param->second);  // PtgName (reference-class): the binding-name-ref
    next_slot_ = slot;
    RETURN_IF_ERROR(emit(node.as_let_binding_expr(i)));
    // Subsequent binding expressions and the body can reference this
    // binding; push it onto scope only after its own value expression
    // has been emitted (a binding cannot reference itself).
    let_scope_.emplace_back(raw_name, it_param->second);
    shapes_.bind(node.as_let_binding_name(i), shapes_.of(node.as_let_binding_expr(i)));
  }
  next_slot_ = slot;
  auto status = emit(node.as_let_body());
  let_scope_.resize(let_scope_.size() - n);
  shapes_.unbind(n);
  RETURN_IF_ERROR(status);
  emit_space(node, parser::WhitespaceSlot::kBeforeText);
  return emit_hidden_call_tail(1U + (2U * n) + 1U, "LetBinding(too many bindings)", cls);
}

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
