// @size-budget: 62 KB

//
// Implementation of the AST -> Ptg encoder. See `io/xlsb/ptg_writer.h`.
//
// The encoder recurses post-order. Helper `emit_*` functions append the
// little-endian wire form for each token; the shapes are byte-matched to
// the decoder in `ptg_reader.cpp`.

#include "io/xlsb/ptg_writer.h"

#include <algorithm>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/future_functions.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_encoder.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/ptg_operand_class.h"
#include "io/xlsb/ptg_space.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_whitespace.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "parser/ast_format.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {
Error unsupported_node(const char* kind) {
  return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                    std::string("xlsb encoder cannot lower AST node kind: ") + kind, kCtx);
}

std::uint8_t error_wire_code(ErrorCode e) {
  const std::int32_t code = ooxml_code(e);
  if (code < 0 || code > 0xFF) {
    return 0x09;  // #UNKNOWN!
  }
  return static_cast<std::uint8_t>(code);
}

namespace {

/// Emits a u16 code-unit count + UTF-16LE units for `text` (UTF-8 in).
/// Mirrors `read_ptg_string` in the decoder; fails when the count exceeds u16.
Expected<void, Error> emit_ptg_string_body(std::vector<std::uint8_t>& dst, std::string_view text) {
  const std::size_t count_at = dst.size();
  emit_u16(dst, 0);
  const std::size_t units = emit_utf16_units(dst, text);
  if (units > 0xFFFFU) {
    return unsupported_node("string literal (>65535 code units)");
  }
  store_u16(dst.data() + count_at, static_cast<std::uint16_t>(units));
  return Expected<void, Error>::Ok();
}

}  // namespace

Encoder::Encoder(const parser::AstNode& root, const std::vector<std::string>& sheet_names,
                 const SheetRangeTable& sheet_ranges, const NameTable& name_table, PtgRootClass root_class,
                 ExcelHost host, std::optional<PtgBaseCell> base, PtgEvaluation evaluation, const NameShapes& names,
                 parser::FormulaWhitespace whitespace, const NameOperandHook& name_operand, std::int32_t host_itab)
    : name_operand_(name_operand),
      host_itab_(host_itab),
      host_(host),
      sheet_names_(sheet_names),
      sheet_ranges_(sheet_ranges),
      name_table_(name_table),
      base_(base),
      evaluation_(evaluation == PtgEvaluation::kValidation || evaluation == PtgEvaluation::kLoadedValidation
                      ? PtgEvaluation::kLegacy
                      : evaluation),
      lets_as_array_(evaluation == PtgEvaluation::kConditionalFormat || evaluation == PtgEvaluation::kValidation ||
                     evaluation == PtgEvaluation::kLoadedValidation),
      validation_(evaluation == PtgEvaluation::kValidation || evaluation == PtgEvaluation::kLoadedValidation),
      rule_((evaluation == PtgEvaluation::kConditionalFormat || evaluation == PtgEvaluation::kValidation) &&
            root_class == PtgRootClass::kValue),
      offset_whole_axes_(evaluation == PtgEvaluation::kLegacy || evaluation == PtgEvaluation::kValidation ||
                         evaluation == PtgEvaluation::kLoadedValidation ||
                         evaluation == PtgEvaluation::kConditionalFormat),
      shapes_(names),
      promote_root_(root_class == PtgRootClass::kValue),
      name_body_(root_class == PtgRootClass::kReference && !base),
      whitespace_(std::move(whitespace)) {
  parser::collect_parenthesized_nodes(root, parens_);
  // PtgNum holds its own sign; only parentheses the source wrote become PtgParen.
  for (auto it = parens_.begin(); it != parens_.end();) {
    const parser::AstNode& n = *it->first;
    const bool bare_negative = n.kind() == parser::NodeKind::Literal && n.as_literal().is_number() &&
                               n.as_literal().as_number() < 0.0 && n.paren_depth() == 0U;
    it = bare_negative ? parens_.erase(it) : std::next(it);
  }
  function_values_ = function_value_refs(root, names);
  if (evaluation_ == PtgEvaluation::kLegacy) {
    implied_at_ = legacy_intersections(root, names);
    // With nothing to intersect, a legacy formula means what it means typed
    // into Excel 365, and is written the same way.
    if (implied_at_.empty()) {
      evaluation_ = PtgEvaluation::kDynamicArray;
    }
  }
  measured_calls_ = !base && evaluation_ == PtgEvaluation::kDynamicArray;
  marked_ = promote_root_ && !base && evaluation == PtgEvaluation::kDynamicArray;
  // A defined name's body is evaluated as an array formula throughout.
  in_array_operand_ = name_body_;
}

Expected<void, Error> Encoder::emit(const parser::AstNode& node) {
  RETURN_IF_ERROR(emit_node(node));
  if (const auto it = parens_.find(&node); it != parens_.end()) {
    for (unsigned i = 1; i <= it->second; ++i) {
      emit_space(node, parser::WhitespaceSlot::kBeforeOpen, static_cast<std::uint16_t>(i));
      emit_space(node, parser::WhitespaceSlot::kBeforeClose, static_cast<std::uint16_t>(i));
      emit_u8(out_, kPtgParen);  // PtgParen, one per pair
    }
  }
  return Expected<void, Error>::Ok();
}

void Encoder::emit_attr_semi() {
  emit_u8(out_, kPtgAttr);
  emit_u8(out_, static_cast<std::uint8_t>(PtgAttrKind::Semi));
  emit_u16(out_, 0);
}

void Encoder::fold_attr_semi() {
  if (out_.size() >= 8U && out_[4] == kPtgAttr && out_[5] == static_cast<std::uint8_t>(PtgAttrKind::Space)) {
    out_.erase(out_.begin(), out_.begin() + 4);
    out_[1] = static_cast<std::uint8_t>(PtgAttrKind::SpaceSemi);
  }
}

bool Encoder::has_space(const parser::AstNode& node, parser::WhitespaceSlot slot) const {
  return parser::find_whitespace(whitespace_, node, slot) != nullptr;
}

void Encoder::emit_space(const parser::AstNode& node, parser::WhitespaceSlot slot, std::uint16_t index) {
  for (const parser::WhitespaceRun& run : whitespace_) {
    if (run.node != &node || run.slot != slot || run.index != index) {
      continue;
    }
    const std::uint8_t type = ptg_space_type(slot, run.ch == '\n');
    emit_attr(PtgAttrKind::Space, static_cast<std::uint16_t>(type | (run.count << 8)));
  }
}

Expected<void, Error> Encoder::emit_node(const parser::AstNode& node) {
  const bool root = std::exchange(is_root_, false);
  // Root promotion applies only to the single outermost node, and only when the caller wants it.
  const bool promote = root && promote_root_;
  const Slot slot = std::exchange(next_slot_, Slot{});
  const bool range_operand = std::exchange(range_operand_, false);
  // In an array (CSE) formula, an argument under a parameter other than a value one is evaluated as an array, and so is
  // everything inside it; a rule's token follows its own slot alone (`Slot::array`).
  const bool non_value_parameter = slot.letter != 0 && slot.letter != 'V';
  const FlagScope scope(
      in_array_operand_,
      rule_ ? slot.array : in_array_operand_ || (non_value_parameter && evaluation_ == PtgEvaluation::kLegacyArray));
  // A reference's class follows its slot in a cell formula, a defined name's
  // body and a validation formula, a list's source included; a sparkline's
  // references keep reference class.
  auto cls = [&](bool area) -> std::uint8_t {
    if (promote) {
      return kPtgValueClass;
    }
    const std::uint8_t c = promote_root_ || name_body_ || validation_
                               ? SlotClass(slot, area || MarkedAsArea(slot), evaluation_)
                               : kPtgReferenceClass;
    if (rule_ && c != kPtgReferenceClass) {
      return slot.array ? kPtgArrayClass : kPtgValueClass;
    }
    return in_array_operand_ && c == kPtgValueClass ? kPtgArrayClass : c;
  };
  // A call's token: reference class where its slot takes a reference, else
  // the class its result takes there (`CallClass`). A defined name's body
  // takes a reference at its root, and so does a call (LET and LAMBDA calls
  // included) at the root of a list validation's source.
  const bool call_root = node.kind() == parser::NodeKind::Call || node.kind() == parser::NodeKind::LetBinding ||
                         node.kind() == parser::NodeKind::LambdaCall;
  const bool reference_slot =
      !promote && (root ? name_body_ || (!promote_root_ && call_root)
                        : (promote_root_ || name_body_) && SlotClass(slot, true, evaluation_) == kPtgReferenceClass);
  switch (node.kind()) {
    case parser::NodeKind::Literal:
    case parser::NodeKind::ErrorLiteral:
    case parser::NodeKind::Ref:
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::ArrayLiteral:
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef:
      // A single operand token: the whitespace before its text precedes it.
      emit_space(node, parser::WhitespaceSlot::kBeforeText);
      break;
    default:
      break;
  }
  switch (node.kind()) {
    case parser::NodeKind::Literal:
      return emit_literal(node.as_literal());
    case parser::NodeKind::ErrorLiteral: {
      const parser::RefErrorSite* site = node.as_ref_error_site();
      if (site != nullptr && site->form == parser::RefErrorSite::Form::kDeadSheet && site->has_address) {
        return emit_dead_sheet_ref(*site, cls(site->is_range || site->first.is_full_col || site->first.is_full_row));
      }
      // A cell-relative formula (a rule or validation) stores a #REF! qualified by a sheet of this book or by
      // another workbook as a reference error too.
      const bool qualified_site =
          base_ && site != nullptr &&
          (site->form == parser::RefErrorSite::Form::kExternal ||
           (site->form == parser::RefErrorSite::Form::kQualified && resolve_ixti(sheet_names_, site->sheet) >= 0));
      if ((measured_calls_ || qualified_site) && node.as_error_literal() == ErrorCode::Ref) {
        // Excel stores a written #REF! as a reference error with its slot's class.
        return emit_ref_error(site, cls(false));
      }
      emit_u8(out_, kPtgErr);  // PtgErr
      emit_u8(out_, error_wire_code(node.as_error_literal()));
      return Expected<void, Error>::Ok();
    }
    case parser::NodeKind::Ref:
      return emit_ref(node.as_ref(), cls(node.as_ref().is_full_col || node.as_ref().is_full_row));
    case parser::NodeKind::Ref3D:
      return emit_ref3d(node, promote);
    case parser::NodeKind::UnaryOp:
      return emit_unary(node, slot);
    case parser::NodeKind::BinaryOp:
      return emit_binary(node, slot);
    case parser::NodeKind::RangeOp:
      // A defined name's body wraps a range in a value slot in a value-class `PtgMemFunc`.
      return emit_range(node, promote || (name_body_ && !reference_slot && !in_memory_token_), cls(true),
                        name_body_ && reference_slot);
    case parser::NodeKind::UnionOp:
    case parser::NodeKind::IntersectOp:
      // A cell formula takes the value of an operation at its root and in a value slot (`ABS((A1:A2,C1:C2))`); a
      // defined name's body wraps one at its root and in a reference-class slot.
      return emit_reference_operation(
          node, root || (promote_root_ && cls(true) == kPtgValueClass) || (name_body_ && reference_slot));
    case parser::NodeKind::Call:
      call_in_reference_slot_ = reference_slot;
      call_class_ = CallClass(node, slot, promote);
      call_array_ = slot.array;
      return emit_call(node);
    case parser::NodeKind::ArrayLiteral: {
      // An array constant takes its slot's class, array where that would be reference; a rule's is value class
      // outside an array slot.
      const std::uint8_t c = rule_ && !slot.array ? kPtgValueClass : measured_calls_ ? cls(true) : kPtgArrayClass;
      return emit_array(node, c == kPtgReferenceClass ? kPtgArrayClass : c);
    }
    case parser::NodeKind::NameRef: {
      if (name_operand_ && node.as_name_sheet().empty()) {
        if (const auto sx = name_operand_(node)) {
          emit_u8(out_, kPtgSxName);
          emit_u8(out_, kEptgSxName);
          emit_u32(out_, *sx);
          return Expected<void, Error>::Ok();
        }
      }
      // A name's class follows what it stands for, as an area's or a cell's.
      const std::uint8_t name_cls = cls(measured_calls_ && shapes_.of(node) != Shape::kScalar);
      if (!node.as_name_sheet().empty()) {
        return emit_sheet_name_ref(node.as_name_sheet(), node.as_name(), name_cls);
      }
      // A built-in named as a value is its hidden `_xleta.` name, always value class.
      if (std::find(function_values_.begin(), function_values_.end(), &node) != function_values_.end()) {
        if (const auto it = name_table_.find(function_value_storage_name(node.as_name())); it != name_table_.end()) {
          emit_name_ptg(ClassedPtg(kPtgName, kPtgValueClass), it->second);  // PtgName
          return Expected<void, Error>::Ok();
        }
      }
      return emit_name_ref(node.as_name(), name_cls);
    }
    case parser::NodeKind::ExternalRef:
      if (parser::is_self_book_name_ref(node)) {
        return emit_self_book_name_ref(node.as_external_ref_name(),
                                       cls(measured_calls_ && shapes_.of(node) != Shape::kScalar));
      }
      // A table's class follows a local table's, a name's a local name's, a cell's or an area's a local
      // reference's.
      if (node.as_external_ref_is_table()) {
        return emit_external_ref(node, cls(true), promote);
      }
      return emit_external_ref(
          node, cls(node.as_external_ref_name().empty() ? shapes_.of(node) != Shape::kScalar : measured_calls_),
          promote);
    case parser::NodeKind::StructuredRef:
      return encode_ptg_list(out_, node, cls(true), sheet_ranges_);
    case parser::NodeKind::SpillRef:
      return emit_spill_ref(node,
                            range_operand ? kPtgReferenceClass : HiddenCallClass(node, slot, promote, reference_slot));
    case parser::NodeKind::ImplicitIntersection:
      if (std::find(implied_at_.begin(), implied_at_.end(), &node) != implied_at_.end()) {
        is_root_ = root;
        next_slot_ = slot;
        return emit(node.as_implicit_intersection_operand());
      }
      return emit_implicit_intersection(node, reference_slot);
    case parser::NodeKind::Lambda:
      return emit_lambda(node);
    case parser::NodeKind::LetBinding:
      return emit_let(node, HiddenCallClass(node, slot, promote, reference_slot));
    case parser::NodeKind::LambdaCall:
      return emit_lambda_call(node, HiddenCallClass(node, slot, promote, reference_slot));
    case parser::NodeKind::ErrorPlaceholder:
      return unsupported_node("ErrorPlaceholder");
  }
  return unsupported_node("unknown");
}

std::uint8_t Encoder::CallClass(const parser::AstNode& node, Slot slot, bool promote) {
  if (promote) {
    return kPtgValueClass;
  }
  if (in_array_operand_) {
    return kPtgArrayClass;
  }
  if (!measured_calls_) {
    return kPtgValueClass;
  }
  return SlotClass(Slot{slot.letter, true}, MarkedAsArea(slot) || shapes_.of(node) != Shape::kScalar, evaluation_);
}

std::uint8_t Encoder::HiddenCallClass(const parser::AstNode& node, Slot slot, bool promote, bool reference_slot) {
  if (!measured_calls_) {
    // A cell-relative body (shared formula, rule, validation) keeps reference class where its slot takes one.
    return base_ && reference_slot ? kPtgReferenceClass : rule_ && slot.array ? kPtgArrayClass : kPtgValueClass;
  }
  return reference_slot ? kPtgReferenceClass : CallClass(node, slot, promote);
}

Expected<void, Error> Encoder::emit_literal(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Blank:
      emit_u8(out_, kPtgMissArg);  // PtgMissArg
      return Expected<void, Error>::Ok();
    case ValueKind::Number: {
      const double d = v.as_number();
      // Prefer PtgInt for small non-negative integers.
      if (d >= 0.0 && d <= 65535.0 && d == static_cast<double>(static_cast<std::uint16_t>(d))) {
        emit_u8(out_, kPtgInt);  // PtgInt
        emit_u16(out_, static_cast<std::uint16_t>(d));
      } else {
        emit_u8(out_, kPtgNum);  // PtgNum
        emit_double(out_, d);
      }
      return Expected<void, Error>::Ok();
    }
    case ValueKind::Bool:
      emit_u8(out_, kPtgBool);  // PtgBool
      emit_u8(out_, v.as_boolean() ? 1U : 0U);
      return Expected<void, Error>::Ok();
    case ValueKind::Text:
      emit_u8(out_, kPtgStr);  // PtgStr
      return emit_ptg_string_body(out_, v.as_text());
    case ValueKind::Error:
      emit_u8(out_, kPtgErr);  // PtgErr
      emit_u8(out_, error_wire_code(v.as_error()));
      return Expected<void, Error>::Ok();
    case ValueKind::Picture:
      // A picture is never a formula literal; stored as a cell value would be.
      emit_u8(out_, kPtgErr);  // PtgErr
      emit_u8(out_, error_wire_code(ErrorCode::Value));
      return Expected<void, Error>::Ok();
    case ValueKind::Array:
    case ValueKind::Lambda:
    case ValueKind::Ref:
      return unsupported_node("Literal(non-scalar)");
  }
  return unsupported_node("Literal(unknown)");
}

Expected<void, Error> Encoder::emit_operand(const parser::AstNode& node, Slot slot) {
  next_slot_ = Slot{slot.letter, true, slot.array};
  return emit(node);
}

Expected<void, Error> Encoder::emit_unary(const parser::AstNode& node, Slot slot) {
  const parser::AstNode& operand = node.as_unary_operand();
  // Excel stores a negated number literal as the number it is (`-1` ->
  // PtgNum -1.0). Stored cell text has already absorbed such a sign into a
  // zero (`=-0` is stored as `=0`), so a `-` left over a zero is an
  // operator Excel kept (`=--0` is stored as `=-0`).
  if (measured_calls_ && node.as_unary_op() == parser::UnaryOp::Minus && operand.kind() == parser::NodeKind::Literal &&
      operand.as_literal().is_number() && operand.as_literal().as_number() != 0.0 && parens_.count(&operand) == 0U &&
      !has_space(operand, parser::WhitespaceSlot::kBeforeText)) {
    emit_space(node, parser::WhitespaceSlot::kBeforeText);
    return emit_literal(Value::number(-operand.as_literal().as_number()));
  }
  RETURN_IF_ERROR(emit_operand(operand, slot));
  switch (node.as_unary_op()) {
    // The run before a sign follows its operand, ahead of the sign token, as Excel stores `=1+ -A1`.
    case parser::UnaryOp::Plus:
      emit_space(node, parser::WhitespaceSlot::kBeforeText);
      emit_u8(out_, kPtgUplus);  // PtgUplus
      break;
    case parser::UnaryOp::Minus:
      emit_space(node, parser::WhitespaceSlot::kBeforeText);
      emit_u8(out_, kPtgUminus);  // PtgUminus
      break;
    case parser::UnaryOp::Percent:
      emit_space(node, parser::WhitespaceSlot::kBeforeOperator);
      emit_u8(out_, kPtgPercent);  // PtgPercent
      break;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_binary(const parser::AstNode& node, Slot slot) {
  RETURN_IF_ERROR(emit_operand(node.as_binary_operand(0), slot));
  for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
    RETURN_IF_ERROR(emit_operand(node.as_binary_operand(i), slot));
    emit_space(node, parser::WhitespaceSlot::kBeforeOperator, static_cast<std::uint16_t>(i - 1U));
    emit_u8(out_, ptg_of_binop(node.as_binary_op(i - 1U)));
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_array(const parser::AstNode& node, std::uint8_t cls) {
  // The token carries the column and row counts less one as u16s, then
  // bytes Excel leaves unused; the dimensions and elements go into
  // `extra_` (this formula's `rgcb`): rows and columns as u32s, then each
  // element row-major as a tag byte and its payload.
  const std::uint32_t rows = node.as_array_rows();
  const std::uint32_t cols = node.as_array_cols();
  emit_u8(out_, ClassedPtg(kPtgArray, cls));  // PtgArray
  emit_u16(out_, static_cast<std::uint16_t>(cols - 1U));
  emit_u16(out_, static_cast<std::uint16_t>(rows - 1U));
  for (int i = 0; i < 10; ++i) {
    emit_u8(out_, 0);
  }
  emit_u32(extra_, rows);
  emit_u32(extra_, cols);
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c) {
      const parser::AstNode& elem = node.as_array_element(r, c);
      if (elem.kind() == parser::NodeKind::ErrorLiteral) {
        emit_u8(extra_, 4);  // error: the code, then three unused bytes
        emit_u32(extra_, error_wire_code(elem.as_error_literal()));
        continue;
      }
      if (elem.kind() != parser::NodeKind::Literal) {
        return unsupported_node("ArrayLiteral(element)");
      }
      const Value& v = elem.as_literal();
      switch (v.kind()) {
        case ValueKind::Number:
          emit_u8(extra_, 0);
          emit_double(extra_, v.as_number());
          break;
        case ValueKind::Text:
          emit_u8(extra_, 1);  // u16 count + UTF-16LE
          RETURN_IF_ERROR(emit_ptg_string_body(extra_, v.as_text()));
          break;
        case ValueKind::Bool:
          emit_u8(extra_, 2);
          emit_u8(extra_, v.as_boolean() ? 1U : 0U);
          break;
        case ValueKind::Error:
          emit_u8(extra_, 4);
          emit_u32(extra_, error_wire_code(v.as_error()));
          break;
        default:
          return unsupported_node("ArrayLiteral(element)");
      }
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace detail

namespace {

using detail::Encoder;
using detail::SourceWhitespace;

}  // namespace

Expected<EncodedFormula, Error> encode_ptgs(const parser::AstNode& node, const std::vector<std::string>& sheet_names,
                                            const SheetRangeTable& sheet_ranges, const NameTable& name_table,
                                            PtgRootClass root_class, ExcelHost host, std::optional<PtgBaseCell> base,
                                            PtgEvaluation evaluation, const NameShapes& names, std::string_view source,
                                            const NameOperandHook& name_operand, std::int32_t host_itab) {
  parser::FormulaWhitespace whitespace;
  if (source.find_first_of(" \n") != std::string_view::npos) {
    SourceWhitespace(source, whitespace).collect(node);
  }
  Encoder enc(node, sheet_names, sheet_ranges, name_table, root_class, host, base, evaluation, names,
              std::move(whitespace), name_operand, host_itab);
  // A formula calling a volatile function itself (not through a name) opens
  // with `PtgAttrSemi`, without which Excel does not recalculate it
  // (in cells and name bodies; the u16 is unused). A whitespace
  // attr opening the formula carries the flag instead.
  const bool volatile_formula = parser::calls_volatile_function(node);
  if (volatile_formula) {
    enc.emit_attr_semi();
  }
  auto status = enc.emit(node);
  if (!status) {
    return std::move(status.error());
  }
  if (volatile_formula) {
    enc.fold_attr_semi();
  }
  return enc.take();
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
