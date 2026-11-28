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
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/future_functions.h"
#include "io/xlsb/func_id_table.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/ptg_operand_class.h"
#include "io/xlsb/ptg_space.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_whitespace.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "sheet_name.h"
#include "utils/a1_ref.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr const char* kCtx = "context=xlsb_ptg_writer";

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

using detail::FlagScope;
using detail::kPtgArrayClass;
using detail::kPtgReferenceClass;
using detail::kPtgValueClass;
using detail::Shape;
using detail::Shapes;
using detail::Slot;
using detail::SlotClass;
using detail::SourceWhitespace;

/// Built-ins whose result can be a reference, for the class of their
/// call token.
bool ReturnsReference(std::string_view name) {
  for (const std::string_view fn : {"INDEX", "INDIRECT", "CHOOSE", "IF", "OFFSET", "IFS", "SWITCH", "XLOOKUP",
                                    "TRIMRANGE", "_TRO_ALL", "_TRO_LEADING", "_TRO_TRAILING"}) {
    if (strings::case_insensitive_eq(name, fn)) {
      return true;
    }
  }
  return false;
}

constexpr std::uint8_t kPtgTypeMask = 0x1FU;

constexpr std::uint8_t ValueClassPtg(std::uint8_t reference_class_ptg) {
  return static_cast<std::uint8_t>((reference_class_ptg & kPtgTypeMask) | kPtgValueClass);
}

/// `reference_class_ptg` carrying the class bits `cls` instead.
constexpr std::uint8_t ClassedPtg(std::uint8_t reference_class_ptg, std::uint8_t cls) {
  return static_cast<std::uint8_t>((reference_class_ptg & kPtgTypeMask) | cls);
}

Error unsupported_node(const char* kind) {
  return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                    std::string("xlsb encoder cannot lower AST node kind: ") + kind, kCtx);
}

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

std::uint8_t error_wire_code(ErrorCode e) {
  const std::int32_t code = ooxml_code(e);
  if (code < 0 || code > 0xFF) {
    return 0x09;  // #UNKNOWN!
  }
  return static_cast<std::uint8_t>(code);
}

/// Packs a reference's column field (14-bit column plus the two
/// relative-flag bits), shared by `RgceLoc` and each `RgceArea` corner.
/// The relative bit is *set* when the coordinate is relative (i.e. not
/// `$`-anchored), matching the decoder.
std::uint16_t pack_area_col(const parser::Reference& ref) {
  std::uint16_t col = static_cast<std::uint16_t>(ref.col & kPtgColumnMask);
  if (!ref.col_abs) {
    col |= kPtgColumnRelativeBit;
  }
  if (!ref.row_abs) {
    col |= kPtgRowRelativeBit;
  }
  return col;
}

/// Emits the RgceLoc (u32 row + u16 col with relative-flag bits) for a
/// single-cell reference.
void emit_loc(std::vector<std::uint8_t>& dst, const parser::Reference& ref) {
  emit_u32(dst, ref.row);
  emit_u16(dst, pack_area_col(ref));
}

/// Emits the `RgceArea` two-corner range coordinate: rows first, then
/// columns — `row1(u32), row2(u32), col1(u16 w/ flags), col2(u16 w/
/// flags)` — NOT two back-to-back `RgceLoc` (`emit_loc`) pairs. Verified
/// against a real Excel-365-produced `xl/worksheets/sheetN.bin` (see
/// `ptg_reader.cpp`'s `read_area`, the decoder counterpart).
void emit_area(std::vector<std::uint8_t>& dst, const parser::Reference& a, const parser::Reference& b) {
  emit_u32(dst, a.row);
  emit_u32(dst, b.row);
  emit_u16(dst, pack_area_col(a));
  emit_u16(dst, pack_area_col(b));
}

/// Turns `first`:`last` over whole columns or rows (per `first`'s flags)
/// into the grid-spanning area XLSB stores, its spanned axis absolute
/// (`A:A` -> 0x4000, `1:1` -> 0x8000..0xBFFF).
void SpanGrid(parser::Reference& first, parser::Reference& last) {
  if (first.is_full_col) {
    first.row = 0;
    last.row = a1::kMaxRows - 1U;
    first.row_abs = last.row_abs = true;
  } else if (first.is_full_row) {
    first.col = 0;
    last.col = a1::kMaxCols - 1U;
    first.col_abs = last.col_abs = true;
  }
  first.is_full_col = first.is_full_row = last.is_full_col = last.is_full_row = false;
}

/// True when either axis of `ref` is relative.
bool IsRelative(const parser::Reference& ref) {
  return !ref.row_abs || !ref.col_abs;
}

/// `ref` with each relative axis replaced by its offset from `base` modulo
/// the grid (2^20 rows, 2^14 columns), the `PtgRefN` / `PtgAreaN` field.
parser::Reference OffsetFrom(parser::Reference ref, PtgBaseCell base) {
  if (!ref.row_abs) {
    ref.row = (ref.row - base.row) & kPtgRowMask;
  }
  if (!ref.col_abs) {
    ref.col = (ref.col - base.col) & kPtgColumnMask;
  }
  return ref;
}

/// One rectangle of a precomputed reference result (`PtgMemArea`'s cache).
struct Rect {
  std::uint32_t row_first;
  std::uint32_t row_last;
  std::uint32_t col_first;
  std::uint32_t col_last;
};

/// Fills `out` with the rectangles `node` denotes when it is built from
/// plain same-sheet cell and area references by `,` and single-area ` `
/// alone, so they can be computed without evaluation; an empty
/// intersection leaves no rectangle. False for anything else.
bool StaticRects(const parser::AstNode& node, std::vector<Rect>& out) {
  auto plain = [](const parser::AstNode& n) {
    return n.kind() == parser::NodeKind::Ref && n.as_ref().sheet.empty() && !n.as_ref().is_full_col &&
           !n.as_ref().is_full_row;
  };
  switch (node.kind()) {
    case parser::NodeKind::Ref:
      if (!plain(node)) {
        return false;
      }
      out.push_back(Rect{node.as_ref().row, node.as_ref().row, node.as_ref().col, node.as_ref().col});
      return true;
    case parser::NodeKind::RangeOp: {
      // One area token keeps the cell-only rule; a longer chain names the
      // bounding box of its endpoints, where a whole column spans every row
      // and a whole row every column.
      const bool area = node.as_range_arity() == 2U && parser::range_token_width(node, 0) == 2U;
      bool seen = false;
      Rect box{};
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        const parser::AstNode& operand = node.as_range_operand(i);
        Rect r{};
        if (operand.kind() == parser::NodeKind::Ref && (plain(operand) || (!area && operand.as_ref().sheet.empty()))) {
          const parser::Reference& ref = operand.as_ref();
          r = Rect{ref.is_full_col ? 0U : ref.row, ref.is_full_col ? a1::kMaxRows - 1U : ref.row,
                   ref.is_full_row ? 0U : ref.col, ref.is_full_row ? a1::kMaxCols - 1U : ref.col};
        } else if (operand.kind() == parser::NodeKind::RangeOp && !area) {
          std::vector<Rect> inner;
          if (!StaticRects(operand, inner) || inner.size() != 1U) {
            return false;
          }
          r = inner[0];
        } else {
          return false;
        }
        box = seen ? Rect{std::min(box.row_first, r.row_first), std::max(box.row_last, r.row_last),
                          std::min(box.col_first, r.col_first), std::max(box.col_last, r.col_last)}
                   : r;
        seen = true;
      }
      out.push_back(box);
      return true;
    }
    case parser::NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        if (!StaticRects(node.as_union_child(i), out)) {
          return false;
        }
      }
      return true;
    case parser::NodeKind::IntersectOp: {
      std::vector<Rect> lhs;
      std::vector<Rect> rhs;
      if (!StaticRects(node.as_intersect_lhs(), lhs) || !StaticRects(node.as_intersect_rhs(), rhs) ||
          lhs.size() != 1U || rhs.size() != 1U) {
        return false;
      }
      const Rect r{std::max(lhs[0].row_first, rhs[0].row_first), std::min(lhs[0].row_last, rhs[0].row_last),
                   std::max(lhs[0].col_first, rhs[0].col_first), std::min(lhs[0].col_last, rhs[0].col_last)};
      if (r.row_first <= r.row_last && r.col_first <= r.col_last) {
        out.push_back(r);
      }
      return true;
    }
    default:
      return false;
  }
}

class Encoder {
 public:
  Encoder(const parser::AstNode& root, const std::vector<std::string>& sheet_names, const SheetRangeTable& sheet_ranges,
          const NameTable& name_table, PtgRootClass root_class, std::optional<PtgBaseCell> base,
          PtgEvaluation evaluation, const NameShapes& names, parser::FormulaWhitespace whitespace,
          const NameOperandHook& name_operand, std::int32_t host_itab)
      : name_operand_(name_operand),
        host_itab_(host_itab),
        sheet_names_(sheet_names),
        sheet_ranges_(sheet_ranges),
        name_table_(name_table),
        base_(base),
        evaluation_(evaluation),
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
    if (evaluation == PtgEvaluation::kLegacy) {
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

  /// Emits `node`, then `PtgParen` wherever the formula text parenthesises
  /// it: Excel renders a formula from its tokens, and without `PtgParen`
  /// shows `(1+2)*3` as `1+2*3`.
  Expected<void, Error> emit(const parser::AstNode& node) {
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

  EncodedFormula take() { return EncodedFormula{std::move(out_), std::move(extra_)}; }

  void emit_attr_semi() {
    emit_u8(out_, kPtgAttr);
    emit_u8(out_, static_cast<std::uint8_t>(PtgAttrKind::Semi));
    emit_u16(out_, 0);
  }

  /// Drops the leading `PtgAttrSemi` when a `PtgAttrSpace` follows it, which
  /// then carries the volatile flag as `PtgAttrSpaceSemi`.
  void fold_attr_semi() {
    if (out_.size() >= 8U && out_[4] == kPtgAttr && out_[5] == static_cast<std::uint8_t>(PtgAttrKind::Space)) {
      out_.erase(out_.begin(), out_.begin() + 4);
      out_[1] = static_cast<std::uint8_t>(PtgAttrKind::SpaceSemi);
    }
  }

 private:
  /// True when the source kept whitespace at `slot` of `node`.
  bool has_space(const parser::AstNode& node, parser::WhitespaceSlot slot) const {
    return parser::find_whitespace(whitespace_, node, slot) != nullptr;
  }

  /// Emits one `PtgAttrSpace` per whitespace run kept at `slot` / `index`
  /// of `node`, in order.
  void emit_space(const parser::AstNode& node, parser::WhitespaceSlot slot, std::uint16_t index = 0) {
    for (const parser::WhitespaceRun& run : whitespace_) {
      if (run.node != &node || run.slot != slot || run.index != index) {
        continue;
      }
      const std::uint8_t type = ptg_space_type(slot, run.ch == '\n');
      emit_attr(PtgAttrKind::Space, static_cast<std::uint16_t>(type | (run.count << 8)));
    }
  }

  Expected<void, Error> emit_node(const parser::AstNode& node) {
    const bool root = std::exchange(is_root_, false);
    // Root promotion applies only to the single outermost node, and only when the caller wants it.
    const bool promote = root && promote_root_;
    const Slot slot = std::exchange(next_slot_, Slot{});
    // A conditional-format operand under a parameter other than a value one
    // is evaluated as an array, and so is everything inside it; in an array
    // (CSE) formula, any argument under such a parameter is.
    const bool non_value_parameter = slot.letter != 0 && slot.letter != 'V';
    const FlagScope scope(in_array_operand_,
                          in_array_operand_ || (non_value_parameter &&
                                                ((evaluation_ == PtgEvaluation::kConditionalFormat && slot.operand) ||
                                                 evaluation_ == PtgEvaluation::kLegacyArray)));
    // A reference's class follows its slot in a cell formula and a defined
    // name's body; other formulas without a value root keep reference class.
    auto cls = [&](bool area) -> std::uint8_t {
      if (promote) {
        return kPtgValueClass;
      }
      const std::uint8_t c =
          promote_root_ || name_body_ ? SlotClass(slot, area || MarkedAsArea(slot), evaluation_) : kPtgReferenceClass;
      return in_array_operand_ && c == kPtgValueClass ? kPtgArrayClass : c;
    };
    // A call's token: reference class where its slot takes a reference, else
    // the class its result takes there (`CallClass`).
    const bool reference_slot =
        !promote &&
        (root ? name_body_ : (promote_root_ || name_body_) && SlotClass(slot, true, evaluation_) == kPtgReferenceClass);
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
        // A cell-relative formula (a rule or validation) stores another workbook's #REF! as a reference error too.
        const bool external_site = site != nullptr && site->form == parser::RefErrorSite::Form::kExternal && base_;
        if ((measured_calls_ || external_site) && node.as_error_literal() == ErrorCode::Ref) {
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
        return emit_range(node, promote, cls(true));
      case parser::NodeKind::UnionOp:
      case parser::NodeKind::IntersectOp:
        return emit_reference_operation(node, root);
      case parser::NodeKind::Call:
        call_in_reference_slot_ = reference_slot;
        call_class_ = CallClass(node, slot, promote);
        return emit_call(node);
      case parser::NodeKind::ArrayLiteral: {
        // An array constant takes its slot's class, array where that would be reference.
        const std::uint8_t c = measured_calls_ ? cls(true) : kPtgArrayClass;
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
        if (!node.as_external_ref_structured().empty()) {
          return emit_external_ref(node, cls(true), promote);
        }
        return emit_external_ref(
            node, cls(node.as_external_ref_name().empty() ? shapes_.of(node) != Shape::kScalar : measured_calls_),
            promote);
      case parser::NodeKind::StructuredRef:
        return encode_ptg_list(out_, node, cls(true), sheet_ranges_);
      case parser::NodeKind::SpillRef:
        return emit_spill_ref(node, HiddenCallClass(node, slot, promote, reference_slot));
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

  /// Class of the token of a call at `slot` whose result is not taken as a
  /// reference: value at a cell formula's root, array inside an array scope,
  /// else what an operand of its shape takes at `slot` (in cell
  /// formulas: `SUM(SEQUENCE(2))` -> 0x62, `SUM(ABS(A1))` -> 0x41,
  /// `ROWS(ABS(A1))` -> 0x61).
  std::uint8_t CallClass(const parser::AstNode& node, Slot slot, bool promote) {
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

  /// In a dynamic-array formula a single value at an `S` operand or an `I`
  /// argument takes the class an area takes there (`AND(A1>0,A1:A2>0)` and `IFERROR(A1,A1:A2)` store A1 as 0x64).
  bool MarkedAsArea(Slot slot) const { return marked_ && (slot.letter == 'I' || (slot.operand && slot.letter == 'S')); }

  /// Class of a `LET`, `#` or LAMBDA call token: as a built-in's in a cell
  /// formula or a defined name (reference class where the slot takes one
  /// and `reference_slot` says the token may return one), else value.
  std::uint8_t HiddenCallClass(const parser::AstNode& node, Slot slot, bool promote, bool reference_slot) {
    if (!measured_calls_) {
      return kPtgValueClass;
    }
    return reference_slot ? kPtgReferenceClass : CallClass(node, slot, promote);
  }

  Expected<void, Error> emit_literal(const Value& v) {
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

  /// Emits `PtgName` (reference-class) for a defined-name reference,
  /// OR — when `name` matches a LET/LAMBDA parameter currently in scope
  /// (`let_scope_`, innermost binding first) — for that parameter's
  /// hidden `_xlpm.<name>` placeholder. `name_table_` must already
  /// carry every name this encoder is asked to reference — the caller
  /// (`write_xlsb`) builds it from `collect_ptg_names` before encoding
  /// any cell, so a live `NameRef` always resolves.
  bool in_let_scope(std::string_view name) const {
    return std::any_of(let_scope_.begin(), let_scope_.end(), [name = ScopeName(name)](const auto& binding) {
      return !name.empty() && strings::case_insensitive_eq(binding.first, name);
    });
  }

  /// `cls`: the class a defined name takes where it sits (see `SlotClass`);
  /// a LET / LAMBDA parameter stays 0x23.
  Expected<void, Error> emit_name_ref(std::string_view name, std::uint8_t cls = kPtgReferenceClass) {
    // Case-insensitive: LET/LAMBDA parameter names resolve case-insensitively
    // (Excel folds ASCII case on name resolution), so a NameRef spelled in a
    // different case than its binding is still that parameter.
    for (auto it = let_scope_.rbegin(); it != let_scope_.rend(); ++it) {
      if (!ScopeName(name).empty() && strings::case_insensitive_eq(it->first, ScopeName(name))) {
        emit_name_ptg(measured_calls_ ? ClassedPtg(kPtgName, cls) : kPtgName, it->second);  // PtgName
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

  /// Emits `PtgNameX` for `sheet!name`, naming the record local to `sheet`
  /// when one exists, else the workbook-scoped one, which is what the
  /// reference resolves to. A name defined in neither names the empty stub
  /// record scoped to `sheet` that Excel 365 saves for it (never another
  /// sheet's definition). Excel writes a sheet-qualified name as `PtgNameX`
  /// through a book-scope `BrtExternSheet` entry rather than as `PtgName`.
  Expected<void, Error> emit_sheet_name_ref(std::string_view sheet, std::string_view name, std::uint8_t cls) {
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

  /// Emits the self-book `[0]!name`. On a sheet whose own local name of that
  /// spelling hides the workbook-scoped one, Excel stores a `PtgName` of the
  /// workbook-scoped record; otherwise `PtgNameX` names the workbook-scoped
  /// record, else the lowest sheet's local one. An undefined name falls back to
  /// its placeholder record.
  Expected<void, Error> emit_self_book_name_ref(std::string_view name, std::uint8_t cls) {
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

  /// The `PtgName`-family tag `tag` followed by the record index `ilbl`.
  void emit_name_ptg(std::uint8_t tag, std::uint32_t ilbl) {
    emit_u8(out_, tag);
    emit_u32(out_, ilbl);
  }

  /// The hidden `_xlpm.` record name of the LET / LAMBDA parameter `bare`.
  static std::string param_storage_name(std::string_view bare) {
    return std::string(parser::kParamPrefix) + std::string(bare);
  }

  /// The refusal for a name reference with no record in the name table.
  static Expected<void, Error> name_not_in_table(std::string_view name) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: name reference not in name table",
                      std::string(kCtx) + std::string(" name=") + std::string(name));
  }

  /// Emits `PtgNameX` for record `ilbl` through the sheetless
  /// `BrtExternSheet` entry of `book` (0: this workbook's own names).
  Expected<void, Error> emit_name_x(std::uint32_t ilbl, std::uint8_t cls, std::uint32_t book = 0U) {
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(kXtiNoSheet, kXtiNoSheet, book));
    emit_u8(out_, ClassedPtg(kPtgNameX, cls));  // PtgNameX
    emit_u16(out_, ixti);
    emit_u32(out_, ilbl);
    return Expected<void, Error>::Ok();
  }

  /// Encodes a `LambdaCall` the way Excel 365 stores any LAMBDA
  /// invocation: the callee operand (`Sheet1!Fn` / `[0]!Fn` as `PtgNameX`, or an
  /// inline `LAMBDA(...)` / curried call), then the arguments, then
  /// `PtgFuncVar` with the `id == 255` sentinel and `cparams == arity + 1`.
  Expected<void, Error> emit_lambda_call(const parser::AstNode& node, std::uint8_t cls) {
    const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
    RETURN_IF_ERROR(emit(node.as_lambda_call_callee()));
    const std::uint32_t arity = node.as_lambda_call_arity();
    for (std::uint32_t i = 0; i < arity; ++i) {
      RETURN_IF_ERROR(emit(node.as_lambda_call_arg(i)));
    }
    return emit_hidden_call_tail(arity + 1, "LambdaCall(arity>254)", cls);
  }

  /// Encodes `Fn(args)` whose callee is a defined name or an in-scope LET /
  /// LAMBDA parameter: the callee `PtgName`, the arguments, then
  /// `PtgFuncVar(255)`, as Excel 365 saves a call to a named LAMBDA.
  Expected<void, Error> emit_name_call(const parser::AstNode& node, std::uint8_t cls, std::string_view callee_name) {
    RETURN_IF_ERROR(emit_name_ref(callee_name));
    const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
    const std::uint32_t arity = node.as_call_arity();
    for (std::uint32_t i = 0; i < arity; ++i) {
      RETURN_IF_ERROR(emit(node.as_call_arg(i)));
    }
    emit_space(node, parser::WhitespaceSlot::kBeforeClose);
    return emit_hidden_call_tail(arity + 1, "Call(arity>254, named LAMBDA)", cls);
  }

  /// Encodes `_xll.NAME(args)` through the workbook's appended add-in
  /// supporting book: `PtgNameX`, the arguments, then `PtgFuncVar(255)`.
  Expected<void, Error> emit_addin_call(const parser::AstNode& node, std::string_view name, std::uint8_t cls) {
    const auto index = sheet_ranges_.find_addin_name(name);
    if (!index) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: add-in name not in table",
                        std::string(kCtx) + std::string(" fn=") + std::string(name));
    }
    const auto book = static_cast<std::uint32_t>(sheet_ranges_.links.size() + index->first + 1U);
    RETURN_IF_ERROR(emit_name_x(static_cast<std::uint32_t>(index->second + 1U), kPtgReferenceClass, book));
    const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
    const std::uint32_t arity = node.as_call_arity();
    for (std::uint32_t i = 0; i < arity; ++i) {
      RETURN_IF_ERROR(emit(node.as_call_arg(i)));
    }
    emit_space(node, parser::WhitespaceSlot::kBeforeClose);
    return emit_hidden_call_tail(arity + 1, "Call(arity>254, add-in function)", cls);
  }

  /// Encodes a `Lambda` as Excel 365 saves one: `PtgName(_xlfn.LAMBDA)`, a
  /// `PtgName(_xlpm.<param>)` per parameter, the body with the parameters
  /// in scope, then `PtgFuncVar(255)` with `cparams == params + 2`.
  /// An optional `[param]` is declared by `PtgName(_xlop.<param>)` instead.
  Expected<void, Error> emit_lambda(const parser::AstNode& node) {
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
                                   ? name_table_.find(std::string(parser::kOptionalParamPrefix) + std::string(raw_name))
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
    }
    auto status = emit(node.as_lambda_body());
    let_scope_.resize(let_scope_.size() - n);
    shapes_.unbind(n);
    RETURN_IF_ERROR(status);
    return emit_hidden_call_tail(n + 2, "Lambda(too many parameters)", kPtgValueClass);
  }

  /// Emits the `PtgFuncVar(255)` that closes a hidden-name-route call whose
  /// `cparams` operands (callee name-ref included) are already on the stack.
  Expected<void, Error> emit_hidden_call_tail(std::uint32_t cparams, const char* too_many, std::uint8_t cls) {
    if (cparams > 0xFF) {
      return unsupported_node(too_many);
    }
    emit_u8(out_, ClassedPtg(kPtgFuncVar, cls));  // PtgFuncVar result
    emit_u8(out_, static_cast<std::uint8_t>(cparams));
    emit_u16(out_, kFutureFunctionId);
    return Expected<void, Error>::Ok();
  }

  /// Encodes a `LetBinding` the same way a real Excel-365-produced
  /// `xl/worksheets/sheetN.bin` does: `PtgName(ilbl for "_xlfn.LET")`,
  /// then for each binding `PtgName(ilbl for "_xlpm.<name>")` + the
  /// value expression, then the body, then `PtgFuncVar` with
  /// `id == 255` and `cparams == 1 + 2*n + 1` (LET name-ref + `n`
  /// name/value pairs + body). Verified against real bytes — see
  /// `ptg_reader.cpp`'s LET handling in `decode_future_function`.
  Expected<void, Error> emit_let(const parser::AstNode& node, std::uint8_t cls) {
    const auto it_let = name_table_.find(std::string(parser::kFnPrefix) + "LET");
    if (it_let == name_table_.end()) {
      return unsupported_node("LetBinding(_xlfn.LET not registered)");
    }
    emit_name_ptg(kPtgName, it_let->second);  // PtgName (reference-class): the LET name-ref
    const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
    // Bindings and the body take their argument the way an `S` parameter does.
    const Slot slot = measured_calls_ ? Slot{'S', false} : Slot{};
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
    return emit_hidden_call_tail(1U + (2U * n) + 1U, "LetBinding(too many bindings)", cls);
  }

  /// `cls`: the class bits the reference takes where it sits (see
  /// `SlotClass`); a cell formula's entire body is value class.
  Expected<void, Error> emit_ref(const parser::Reference& ref, std::uint8_t cls) {
    if (ref.is_full_col || ref.is_full_row) {
      // XLSB has no standalone whole-column / whole-row token. Encode the
      // logical extent as an Area using Excel's grid sentinels; this is
      // semantically identical to A:A / 1:1 and, crucially, keeps one
      // unsupported formula from aborting the entire workbook save.
      parser::Reference first = ref;
      parser::Reference last = ref;
      SpanGrid(first, last);
      return emit_area_ref(first, last, ref.sheet, cls);
    }
    if (ref.sheet.empty() && base_ && IsRelative(ref)) {
      emit_u8(out_, ClassedPtg(kPtgRefN, cls));  // PtgRefN
      emit_loc(out_, OffsetFrom(ref, *base_));
      return Expected<void, Error>::Ok();
    }
    if (ref.sheet.empty()) {
      emit_u8(out_, ClassedPtg(kPtgRef, cls));  // PtgRef
      emit_loc(out_, ref);
      return Expected<void, Error>::Ok();
    }
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_single_sheet_ixti(ref.sheet));
    emit_ref3d_at(ixti, ref, cls);
    return Expected<void, Error>::Ok();
  }

  /// `PtgArea` for the rectangle `first`:`last`, or `PtgArea3d` on `sheet`.
  Expected<void, Error> emit_area_ref(const parser::Reference& first, const parser::Reference& last,
                                      std::string_view sheet, std::uint8_t cls) {
    if (sheet.empty()) {
      emit_u8(out_, ClassedPtg(kPtgArea, cls));  // PtgArea
      emit_area(out_, first, last);
      return Expected<void, Error>::Ok();
    }
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_single_sheet_ixti(sheet));
    emit_area3d_at(ixti, first, last, cls);
    return Expected<void, Error>::Ok();
  }

  /// `ref` as a `PtgRef3d` / `PtgArea3d` corner stores it: offset from the
  /// formula's cell when the formula is cell-relative.
  parser::Reference Rebased(const parser::Reference& ref) const { return base_ ? OffsetFrom(ref, *base_) : ref; }

  /// `PtgRef3d` of the cell `ref` through the XTI `ixti`.
  void emit_ref3d_at(std::uint16_t ixti, const parser::Reference& ref, std::uint8_t cls) {
    emit_u8(out_, ClassedPtg(kPtgRef3d, cls));  // PtgRef3d
    emit_u16(out_, ixti);
    emit_loc(out_, Rebased(ref));
  }

  /// `PtgArea3d` of the rectangle `first`:`last` through the XTI `ixti`.
  void emit_area3d_at(std::uint16_t ixti, const parser::Reference& first, const parser::Reference& last,
                      std::uint8_t cls) {
    emit_u8(out_, ClassedPtg(kPtgArea3d, cls));  // PtgArea3d
    emit_u16(out_, ixti);
    emit_area(out_, Rebased(first), Rebased(last));
  }

  /// A deleted sheet's address (`#REF!A1`, `#REF!A1:B2`, `#REF!A:A`): the
  /// reference token through the deleted-sheet XTI.
  Expected<void, Error> emit_dead_sheet_ref(const parser::RefErrorSite& site, std::uint8_t cls) {
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(kXtiDeletedSheet, kXtiDeletedSheet));
    parser::Reference first = site.first;
    parser::Reference last = site.is_range ? site.last : site.first;
    if (!site.is_range && !first.is_full_col && !first.is_full_row) {
      emit_ref3d_at(ixti, first, cls);
      return Expected<void, Error>::Ok();
    }
    SpanGrid(first, last);
    emit_area3d_at(ixti, first, last, cls);
    return Expected<void, Error>::Ok();
  }

  /// A written `#REF!` with a zero location: `PtgRefErr3d` through the XTI
  /// of the sheet it names (the deleted-sheet XTI for `#REF!#REF!`, a link's
  /// for another workbook's), else `PtgRefErr`, also for a sheet the
  /// workbook lacks.
  Expected<void, Error> emit_ref_error(const parser::RefErrorSite* site, std::uint8_t cls) {
    if (site != nullptr && site->form == parser::RefErrorSite::Form::kExternal) {
      const std::uint32_t position = external_link_position(sheet_ranges_, site->path, site->book);
      if (position == 0U) {
        return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                          "xlsb encoder: cross-workbook reference names no saved link",
                          std::string(kCtx) + std::string(" book=") + std::string(site->book));
      }
      const XlsbLinkTables& link = sheet_ranges_.links[position - 1U];
      const int first = external_sheet_index(link, site->sheet);
      const int last = site->sheet_end.empty() ? first : external_sheet_index(link, site->sheet_end);
      if (first < 0 || last < 0) {
        return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                          "xlsb encoder: external sheet not in its link's sheet list",
                          std::string(kCtx) + std::string(" sheet=") + std::string(site->sheet));
      }
      ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(first, last, position));
      emit_u8(out_, ClassedPtg(kPtgRefErr3d, cls));  // PtgRefErr3d
      emit_u16(out_, ixti);
      // The unused location of a cell-relative formula is A1 as its anchor sees it.
      if (base_) {
        emit_loc(out_, Rebased(parser::Reference{}));
      } else {
        emit_u32(out_, 0);
        emit_u16(out_, 0);
      }
      return Expected<void, Error>::Ok();
    }
    const bool dead = site != nullptr && site->form == parser::RefErrorSite::Form::kDeadSheet;
    const int itab = dead ? kXtiDeletedSheet : site != nullptr ? resolve_ixti(sheet_names_, site->sheet) : -1;
    if (!dead && itab < 0) {
      emit_u8(out_, ClassedPtg(kPtgRefErr, cls));  // PtgRefErr
      emit_u32(out_, 0);
      emit_u16(out_, 0);
      return Expected<void, Error>::Ok();
    }
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(itab, itab));
    emit_u8(out_, ClassedPtg(kPtgRefErr3d, cls));  // PtgRefErr3d
    emit_u16(out_, ixti);
    emit_u32(out_, 0);
    emit_u16(out_, 0);
    return Expected<void, Error>::Ok();
  }

  /// Encodes a `Ref3D` node over a sheet span resolved to `ixti` through
  /// `sheet_ranges_`. A single-cell tail (`Sheet1:Sheet3!A1`) emits
  /// `PtgRef3d(ixti) + RgceLoc`; a range tail (`Sheet1:Sheet3!A1:B2`) emits
  /// `PtgArea3d(ixti) + RgceArea`. `promote`: see `emit_ref`.
  Expected<void, Error> emit_ref3d(const parser::AstNode& node, bool promote) {
    const std::string_view begin = node.as_ref3d_sheet_begin();
    const std::string_view end = node.as_ref3d_sheet_end();
    const int itab_begin = resolve_ixti(sheet_names_, begin);
    const int itab_end = resolve_ixti(sheet_names_, end);
    if (itab_begin < 0 || itab_end < 0) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet not found for 3-D range",
                        std::string(kCtx) + std::string(" sheets=") + std::string(begin) + ":" + std::string(end));
    }
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(itab_begin, itab_end));
    // A value/array-class 3-D reference used as a function
    // argument reads back as #REF! in real Excel -- do not promote here.
    const std::uint8_t cls = promote ? kPtgValueClass : kPtgReferenceClass;
    if (node.as_ref3d_is_range()) {
      emit_area3d_at(ixti, node.as_ref3d_cell(), node.as_ref3d_cell_end(), cls);
    } else {
      emit_ref3d_at(ixti, node.as_ref3d_cell(), cls);
    }
    return Expected<void, Error>::Ok();
  }

  /// Encodes a cross-workbook reference through the XTI naming its link: a
  /// defined name as `PtgNameX` into the link part's name list, a cell or
  /// rectangle as `PtgRef3d` / `PtgArea3d` over the link's sheets, a table as
  /// a nonresident `PtgList` over the link's file-stem sheet (see
  /// `XlsbLinkTables::table_itab`). A span across
  /// sheets keeps reference class, as a local 3-D one does.
  Expected<void, Error> emit_external_ref(const parser::AstNode& node, std::uint8_t cls, bool promote) {
    const std::uint32_t position = external_link_position(sheet_ranges_, node);
    if (position == 0U) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                        "xlsb encoder: cross-workbook reference names no saved link",
                        std::string(kCtx) + std::string(" book=") + std::string(node.as_external_ref_book()));
    }
    const XlsbLinkTables& link = sheet_ranges_.links[position - 1U];
    const std::string_view name = node.as_external_ref_name();
    if (node.kind() == parser::NodeKind::ExternalRef && !node.as_external_ref_structured().empty()) {
      if (link.table_itab < 0) {
        return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                          "xlsb encoder: external table reference's link has no file name or no sheet entry, or a "
                          "sheet spelled as it that is not its last sheet",
                          std::string(kCtx) + std::string(" name=") + std::string(name));
      }
      ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(link.table_itab, link.table_itab, position));
      return encode_external_ptg_list(out_, extra_, node, cls, ixti);
    }
    if (!name.empty()) {
      const std::uint32_t ilbl = external_name_ilbl(link, name);
      if (ilbl == 0U) {
        return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                          "xlsb encoder: external name not in its link's name list",
                          std::string(kCtx) + std::string(" name=") + std::string(name));
      }
      return emit_name_x(ilbl, cls, position);
    }
    const std::string_view sheet_end = node.as_external_ref_sheet_end();
    const int first = external_sheet_index(link, node.as_external_ref_sheet());
    const int last = sheet_end.empty() ? first : external_sheet_index(link, sheet_end);
    if (first < 0 || last < 0) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                        "xlsb encoder: external sheet not in its link's sheet list",
                        std::string(kCtx) + std::string(" sheet=") + std::string(node.as_external_ref_sheet()));
    }
    ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_range_ixti(first, last, position));
    if (!sheet_end.empty()) {
      cls = promote ? kPtgValueClass : kPtgReferenceClass;
    }
    parser::Reference a = node.as_external_ref_cell();
    parser::Reference b = node.as_external_ref_is_range() ? node.as_external_ref_cell_end() : a;
    if (!node.as_external_ref_is_range() && !a.is_full_col && !a.is_full_row) {
      emit_u8(out_, ClassedPtg(kPtgRef3d, cls));  // PtgRef3d
      emit_u16(out_, ixti);
      emit_loc(out_, a);
      return Expected<void, Error>::Ok();
    }
    // A whole column or row is the grid-spanning area.
    SpanGrid(a, b);
    emit_u8(out_, ClassedPtg(kPtgArea3d, cls));  // PtgArea3d
    emit_u16(out_, ixti);
    emit_area(out_, a, b);
    return Expected<void, Error>::Ok();
  }

  /// Resolves `sheet`'s single-sheet-qualified `ixti` (stored in
  /// `sheet_ranges_` as `(itab, itab)`), so single- and multi-sheet
  /// qualified references share the same `ixti` numbering space. See
  /// the `SheetRangeTable` doc comment for why: once the workbook emits
  /// any `BrtExternSheet` entry, the reader interprets every `ixti` as a
  /// table index rather than a direct sheet index, so a single-sheet ref
  /// cannot fall back to a bare index once a genuine 3-D range exists
  /// anywhere in the same workbook.
  Expected<std::uint16_t, Error> resolve_single_sheet_ixti(std::string_view sheet) {
    const int itab = resolve_ixti(sheet_names_, sheet);
    if (itab < 0) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet not found for 3-D ref",
                        std::string(kCtx) + std::string(" sheet=") + std::string(sheet));
    }
    return resolve_range_ixti(itab, itab);
  }

  Expected<std::uint16_t, Error> resolve_range_ixti(int itab_first, int itab_last, std::uint32_t book = 0U) {
    const int ixti = try_resolve_range_ixti(itab_first, itab_last, book);
    if (ixti < 0) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet range not pre-registered", kCtx);
    }
    return static_cast<std::uint16_t>(ixti);
  }

  /// Non-`Expected` variant for callers (the `PtgArea` fast path) that
  /// fall back to a different encoding on a lookup miss rather than
  /// failing outright. Returns -1 when `(itab_first, itab_last)` is not
  /// in `sheet_ranges_` for `book` (0: this workbook).
  int try_resolve_range_ixti(int itab_first, int itab_last, std::uint32_t book = 0U) const {
    const XtiEntry want{book, itab_first, itab_last};
    for (std::size_t i = 0; i < sheet_ranges_.xti.size(); ++i) {
      if (sheet_ranges_.xti[i] == want) {
        return static_cast<int>(i);
      }
    }
    return -1;
  }

  /// Emits an operator's operand; `slot` is where the operator sits.
  Expected<void, Error> emit_operand(const parser::AstNode& node, Slot slot) {
    next_slot_ = Slot{slot.letter, true};
    return emit(node);
  }

  Expected<void, Error> emit_unary(const parser::AstNode& node, Slot slot) {
    const parser::AstNode& operand = node.as_unary_operand();
    // Excel stores a negated number literal as the number it is (`-1` ->
    // PtgNum -1.0). Stored cell text has already absorbed such a sign into a
    // zero (`=-0` is stored as `=0`), so a `-` left over a zero is an
    // operator Excel kept (`=--0` is stored as `=-0`).
    if (measured_calls_ && node.as_unary_op() == parser::UnaryOp::Minus &&
        operand.kind() == parser::NodeKind::Literal && operand.as_literal().is_number() &&
        operand.as_literal().as_number() != 0.0 && parens_.count(&operand) == 0U &&
        !has_space(operand, parser::WhitespaceSlot::kBeforeText)) {
      emit_space(node, parser::WhitespaceSlot::kBeforeText);
      return emit_literal(Value::number(-operand.as_literal().as_number()));
    }
    RETURN_IF_ERROR(emit_operand(operand, slot));
    switch (node.as_unary_op()) {
      case parser::UnaryOp::Plus:
        emit_u8(out_, kPtgUplus);  // PtgUplus
        break;
      case parser::UnaryOp::Minus:
        emit_u8(out_, kPtgUminus);  // PtgUminus
        break;
      case parser::UnaryOp::Percent:
        emit_space(node, parser::WhitespaceSlot::kBeforeOperator);
        emit_u8(out_, kPtgPercent);  // PtgPercent
        break;
    }
    return Expected<void, Error>::Ok();
  }

  Expected<void, Error> emit_binary(const parser::AstNode& node, Slot slot) {
    RETURN_IF_ERROR(emit_operand(node.as_binary_operand(0), slot));
    for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
      RETURN_IF_ERROR(emit_operand(node.as_binary_operand(i), slot));
      emit_space(node, parser::WhitespaceSlot::kBeforeOperator, static_cast<std::uint16_t>(i - 1U));
      emit_u8(out_, ptg_of_binop(node.as_binary_op(i - 1U)));
    }
    return Expected<void, Error>::Ok();
  }

  /// `cls`: the class of the fast-path Area/Area3d collapse (see
  /// `emit_ref`). A root the general form wraps, `operand+operand+PtgRange`,
  /// in a value-class `PtgMemFunc` instead (`promote`; both as in real
  /// Excel 365).
  Expected<void, Error> emit_range(const parser::AstNode& node, bool promote, std::uint8_t cls) {
    // One area token (`A1:B2`, `A:C`) is a single operand.
    if (node.as_range_arity() == 2U && parser::range_token_width(node, 0) == 2U) {
      bool emitted = false;
      RETURN_IF_ERROR(emit_area_token(node, 0, cls, &emitted));
      if (emitted) {
        return Expected<void, Error>::Ok();
      }
    }
    // Anything else: its tokens joined by `PtgRange`, behind a memory token
    // -- PtgMemArea with the bounding rectangle when that is static, else
    // PtgMemFunc. Only the outermost reference operation carries one.
    std::vector<Rect> rects;
    const bool cached = !in_memory_token_ && promote_root_ && !base_;
    if (cached && StaticRects(node, rects) && rects.size() == 1U) {
      emit_u8(out_, promote ? ValueClassPtg(kPtgMemArea) : kPtgMemArea);  // PtgMemArea
      emit_u32(out_, 0);                                                  // unused
      emit_u32(extra_, 1U);
      emit_u32(extra_, rects[0].row_first);
      emit_u32(extra_, rects[0].row_last);
      emit_u32(extra_, rects[0].col_first);
      emit_u32(extra_, rects[0].col_last);
      return emit_wrapped_range(node);
    }
    if (!promote && !cached) {
      return emit_range_tokens(node);
    }
    emit_u8(out_, promote ? ValueClassPtg(kPtgMemFunc) : kPtgMemFunc);  // PtgMemFunc
    return emit_wrapped_range(node);
  }

  /// Emits `node` after the memory token just written, back-filling the
  /// token's trailing `cce`.
  Expected<void, Error> emit_wrapped_range(const parser::AstNode& node) {
    const std::size_t cce_at = out_.size();
    emit_u16(out_, 0);
    const bool outer = std::exchange(in_memory_token_, true);
    const auto status = emit_range_tokens(node);
    in_memory_token_ = outer;
    RETURN_IF_ERROR(status);
    return patch_memory_cce(cce_at);
  }

  /// Back-fills the `cce` placeholder at `cce_at` with the byte length of
  /// what the memory token covers.
  Expected<void, Error> patch_memory_cce(std::size_t cce_at) {
    const std::size_t cce = out_.size() - cce_at - 2U;
    return patch_u16(cce_at, cce, "memory token (cce>65535)");
  }

  /// Emits a `:` chain token by token, as Excel tokenises it: each area
  /// token as one reference-class operand (`A1:B2:C3:D4` is two areas),
  /// every other operand on its own, and a `PtgRange` after each token but
  /// the first.
  Expected<void, Error> emit_range_tokens(const parser::AstNode& node) {
    const std::uint32_t n = node.as_range_arity();
    for (std::uint32_t i = 0; i < n;) {
      const std::uint32_t width = parser::range_token_width(node, i);
      bool emitted = false;
      if (width == 2U) {
        RETURN_IF_ERROR(emit_area_token(node, i, kPtgReferenceClass, &emitted));
      }
      if (!emitted) {
        // An area that has no area encoding is its two corners joined by `:`.
        RETURN_IF_ERROR(emit(node.as_range_operand(i)));
        if (width == 2U) {
          RETURN_IF_ERROR(emit(node.as_range_operand(i + 1U)));
          emit_u8(out_, kPtgRange);  // PtgRange
        }
      }
      if (i > 0U) {
        emit_u8(out_, kPtgRange);  // PtgRange
      }
      i += width;
    }
    return Expected<void, Error>::Ok();
  }

  /// Emits operands `i` and `i + 1` of `node`, an area token, as one
  /// PtgArea / PtgAreaN / PtgArea3d; sets `*emitted` false, writing nothing,
  /// when the pair has no area encoding.
  Expected<void, Error> emit_area_token(const parser::AstNode& node, std::uint32_t i, std::uint8_t cls, bool* emitted) {
    *emitted = true;
    const parser::AstNode& lhs = node.as_range_operand(i);
    const parser::Reference& a = lhs.as_ref();
    const parser::Reference& b = node.as_range_operand(i + 1U).as_ref();
    // The area token stands where the first endpoint's text starts.
    const auto lead = [&]() { emit_space(lhs, parser::WhitespaceSlot::kBeforeText); };
    // Whole columns (`A:B`) or whole rows (`1:2`) are one area.
    if (b.sheet.empty() && ((a.is_full_col && b.is_full_col) || (a.is_full_row && b.is_full_row))) {
      parser::Reference first = a;
      parser::Reference last = b;
      SpanGrid(first, last);
      lead();
      return emit_area_ref(first, last, a.sheet, cls);
    }
    if (!a.is_full_col && !a.is_full_row && !b.is_full_col && !b.is_full_row && b.sheet.empty()) {
      if (a.sheet.empty() && base_ && (IsRelative(a) || IsRelative(b))) {
        lead();
        emit_u8(out_, ClassedPtg(kPtgAreaN, cls));  // PtgAreaN
        emit_area(out_, OffsetFrom(a, *base_), OffsetFrom(b, *base_));
        return Expected<void, Error>::Ok();
      }
      if (a.sheet.empty()) {
        lead();
        emit_u8(out_, ClassedPtg(kPtgArea, cls));  // PtgArea
        emit_area(out_, a, b);
        return Expected<void, Error>::Ok();
      }
      const int itab = resolve_ixti(sheet_names_, a.sheet);
      const int ixti = itab >= 0 ? try_resolve_range_ixti(itab, itab) : -1;
      if (ixti >= 0) {
        lead();
        emit_u8(out_, ClassedPtg(kPtgArea3d, cls));  // PtgArea3d
        emit_u16(out_, static_cast<std::uint16_t>(ixti));
        emit_area(out_, Rebased(a), Rebased(b));
        return Expected<void, Error>::Ok();
      }
    }
    *emitted = false;
    return Expected<void, Error>::Ok();
  }

  Expected<void, Error> emit_union_or_intersect(const parser::AstNode& node) {
    if (node.kind() == parser::NodeKind::IntersectOp) {
      RETURN_IF_ERROR(emit(node.as_intersect_lhs()));
      RETURN_IF_ERROR(emit(node.as_intersect_rhs()));
      emit_space(node, parser::WhitespaceSlot::kBeforeOperator);
      emit_u8(out_, kPtgIsect);  // PtgIsect
      return Expected<void, Error>::Ok();
    }
    const std::uint32_t arity = node.as_union_arity();
    if (arity < 2) {
      return unsupported_node("UnionOp(arity<2)");
    }
    // Emit left-associated: (((a,b),c),d) so each `,` pops exactly two.
    RETURN_IF_ERROR(emit(node.as_union_child(0)));
    for (std::uint32_t i = 1; i < arity; ++i) {
      RETURN_IF_ERROR(emit(node.as_union_child(i)));
      emit_u8(out_, kPtgUnion);  // PtgUnion
    }
    return Expected<void, Error>::Ok();
  }

  /// A union or intersection, inside the memory token Excel 365 puts in
  /// front of it:
  ///   * a cell formula over plain same-sheet references stores the result
  ///     it precomputes: `PtgMemArea` with the rectangles in `rgcb`, or at
  ///     the root, where the value is taken, `PtgMemErr` when that is an
  ///     error (#VALUE! for several areas, #NULL! for an empty intersection);
  ///   * a defined-name body's root takes `PtgMemFunc`.
  /// Other positions and operands stay unwrapped, which Excel also reads.
  Expected<void, Error> emit_reference_operation(const parser::AstNode& node, bool root) {
    if (in_memory_token_) {
      return emit_union_or_intersect(node);  // Only the outermost operation carries one.
    }
    std::vector<Rect> rects;
    // A formula with a base cell (CF / DV) is evaluated per cell, so it has no single result to cache.
    if (promote_root_ && !base_ && StaticRects(node, rects)) {
      if (root && rects.size() != 1U) {
        emit_u8(out_, ValueClassPtg(kPtgMemErr));  // PtgMemErr
        emit_u8(out_, error_wire_code(rects.empty() ? ErrorCode::Null : ErrorCode::Value));
        emit_u8(out_, 0);
        emit_u16(out_, 0);
        return emit_wrapped(node);
      }
      if (!rects.empty()) {
        emit_u8(out_, root ? ValueClassPtg(kPtgMemArea) : kPtgMemArea);  // PtgMemArea
        emit_u32(out_, 0);                                               // unused
        emit_u32(extra_, static_cast<std::uint32_t>(rects.size()));
        for (const Rect& r : rects) {
          emit_u32(extra_, r.row_first);
          emit_u32(extra_, r.row_last);
          emit_u32(extra_, r.col_first);
          emit_u32(extra_, r.col_last);
        }
        return emit_wrapped(node);
      }
    }
    if (!promote_root_ && root) {
      emit_u8(out_, kPtgMemFunc);  // PtgMemFunc
      return emit_wrapped(node);
    }
    return emit_union_or_intersect(node);
  }

  /// Emits `node` after the memory token just written, then back-fills the
  /// token's trailing `cce` with the byte length of what it covers.
  Expected<void, Error> emit_wrapped(const parser::AstNode& node) {
    const std::size_t cce_at = out_.size();
    emit_u16(out_, 0);
    in_memory_token_ = true;
    const auto status = emit_union_or_intersect(node);
    in_memory_token_ = false;
    RETURN_IF_ERROR(status);
    return patch_memory_cce(cce_at);
  }

  Expected<void, Error> emit_call(const parser::AstNode& node) {
    // A call that can return a reference keeps reference class where its
    // parameter takes one (`ROWS(OFFSET(A1,0,0))` -> 0x22).
    const bool reference_slot = std::exchange(call_in_reference_slot_, false);
    const std::uint8_t result_class = std::exchange(call_class_, kPtgValueClass);
    // A named LAMBDA's token outside the formulas it is known for stays value class.
    const std::uint8_t name_call_class = reference_slot    ? kPtgReferenceClass
                                         : measured_calls_ ? result_class
                                                           : kPtgValueClass;
    // A localised formula-bar spelling resolves to the name Excel stores
    // before anything is looked up, so both containers agree on the
    // callee and `func_id_table` needs no alias of its own.
    const std::string_view raw_name = node.as_call_name();
    const std::string_view record_name = callee_record_name(raw_name);
    const std::string_view name = canonical_function_name(record_name);
    const bool reference_result = reference_slot && ReturnsReference(name);
    if (in_let_scope(node.as_call_name())) {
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
    const XlsbFuncEntry* entry = lookup_func_by_name(name);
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
    const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && token_class == kPtgArrayClass));
    const std::uint32_t arity = node.as_call_arity();
    std::vector<std::size_t> gotos;
    if (strings::case_insensitive_eq(name, "IF") && (arity == 2U || arity == 3U)) {
      RETURN_IF_ERROR(emit_call_arg(node, name, 0U));
      const std::size_t attr_if = emit_attr(PtgAttrKind::If);
      RETURN_IF_ERROR(emit_call_arg(node, name, 1U));
      gotos.push_back(emit_attr(PtgAttrKind::Goto));
      RETURN_IF_ERROR(patch_u16(attr_if + 2U, out_.size() - (attr_if + 4U)));
      if (arity == 3U) {
        RETURN_IF_ERROR(emit_call_arg(node, name, 2U));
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
        gotos.push_back(emit_attr(PtgAttrKind::Goto));
      }
      RETURN_IF_ERROR(patch_u16(table + 2U * (arity - 1U), out_.size() - table));
    } else if (strings::case_insensitive_eq(name, "IFERROR") && arity == 2U) {
      RETURN_IF_ERROR(emit_call_arg(node, name, 0U));
      const std::size_t attr_if_error = emit_attr(PtgAttrKind::IfError);
      RETURN_IF_ERROR(emit_call_arg(node, name, 1U));
      RETURN_IF_ERROR(patch_u16(attr_if_error + 2U, out_.size() - (attr_if_error + 4U)));
      gotos.push_back(emit_attr(PtgAttrKind::Goto));
    } else {
      for (std::uint32_t i = 0; i < arity; ++i) {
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

  /// Preserve a prefixed spelling only when workbook collection emitted that
  /// raw candidate; otherwise use the normalized storage name.
  std::string_view callee_record_name(std::string_view raw_name) const {
    const std::string_view normalized_name = xlsb_user_function_record_name(raw_name);
    if (normalized_name != raw_name && find_name_key(name_table_, raw_name) != name_table_.end()) {
      return raw_name;
    }
    return normalized_name;
  }

  /// Emits argument `i` of the call `node`; the spaces before the call's
  /// `)` follow its last argument.
  Expected<void, Error> emit_call_arg(const parser::AstNode& node, std::string_view name, std::uint32_t i) {
    next_slot_ = Slot{xlsb_parameter_class(name, i), false};
    RETURN_IF_ERROR(emit(node.as_call_arg(i)));
    if (i + 1U == node.as_call_arity()) {
      emit_space(node, parser::WhitespaceSlot::kBeforeClose);
    }
    return Expected<void, Error>::Ok();
  }

  /// Emits `PtgAttr` of `kind` with `data` and returns its offset.
  std::size_t emit_attr(PtgAttrKind kind, std::uint16_t data = 0U) {
    const std::size_t at = out_.size();
    emit_u8(out_, kPtgAttr);
    emit_u8(out_, static_cast<std::uint8_t>(kind));
    emit_u16(out_, data);
    return at;
  }

  /// Back-fills a u16 at `at`; fails the encode when `value` does not fit.
  Expected<void, Error> patch_u16(std::size_t at, std::size_t value, const char* what = "jump offset (>65535)") {
    if (value > 0xFFFFU) {
      return unsupported_node(what);
    }
    store_u16(out_.data() + at, static_cast<std::uint16_t>(value));
    return Expected<void, Error>::Ok();
  }

  /// Encodes a call taking the hidden-name route (see
  /// `io/future_functions.h`): `PtgName(ilbl)` naming the callee, then
  /// the real arguments, then `PtgFuncVar` with the `id == 255` sentinel
  /// and `cparams == arity + 1` (the name-ref counts as an operand).
  /// Verified against a real Excel-365-produced
  /// `xl/worksheets/sheetN.bin` for XLOOKUP / TEXTJOIN / CONCAT / IFS /
  /// SEQUENCE and for the bare-in-OOXML `ISO.CEILING` — see
  /// `ptg_reader.cpp`'s `decode_future_function`, the decoder
  /// counterpart. The hidden name is always `_xlfn.`-prefixed even when
  /// OOXML spells the callee bare, so it is spelled by
  /// `xlsb_hidden_function_name` rather than by the OOXML-facing
  /// `storage_function_name`.
  Expected<void, Error> emit_future_function_call(const parser::AstNode& node, std::string_view name,
                                                  std::uint8_t cls) {
    RETURN_IF_ERROR(emit_hidden_callee(name));
    const FlagScope scope(in_array_operand_, in_array_operand_ || (measured_calls_ && cls == kPtgArrayClass));
    const std::uint32_t arity = node.as_call_arity();
    for (std::uint32_t i = 0; i < arity; ++i) {
      RETURN_IF_ERROR(emit_call_arg(node, name, i));
    }
    if (arity == 0U) {
      emit_space(node, parser::WhitespaceSlot::kBeforeClose);
    }
    // +1 for the name-ref operand.
    return emit_hidden_call_tail(arity + 1, "Call(arity>254, future function)", cls);
  }

  /// Emits `PtgName` for the hidden `_xlfn.` name of the callee `name`.
  Expected<void, Error> emit_hidden_callee(std::string_view name) {
    const auto it = name_table_.find(xlsb_hidden_function_name(name));
    if (it == name_table_.end()) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                        "xlsb encoder: hidden-name callee has no BrtName registered",
                        std::string(kCtx) + std::string(" fn=") + std::string(name));
    }
    emit_name_ptg(kPtgName, it->second);  // PtgName (reference-class): the callee name-ref
    return Expected<void, Error>::Ok();
  }

  /// Encodes the postfix `#` spill operator as a call to the hidden
  /// `_xlfn.ANCHORARRAY` name -- Excel's own file-format spelling (see
  /// `eval/dynamic_array/anchor.h` and the matching OOXML storage form in
  /// `ast_format.cpp`'s `StorageEmitter`). Same shape as
  /// `emit_future_function_call`, inlined because the anchor operand comes
  /// from `as_spill_ref_anchor_expr`/`as_spill_ref`, not a `Call` node's
  /// argument list.
  Expected<void, Error> emit_spill_ref(const parser::AstNode& node, std::uint8_t cls) {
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

  /// Encodes a written `@` as a call to the hidden `_xlfn.SINGLE` name,
  /// as Excel 365 saves `=@A1` (`23 <ilbl> 24 .. 42 02 ff 00`).
  /// In a defined name's body, which is evaluated as an array, the operand
  /// is a reference and the token one where its slot takes one (at
  /// the root: `@Sheet1!$A$1:$A$2` -> 0x3B, 0x22).
  /// `SINGLE(operand)`. In a defined name's body and an array (CSE) formula the operand is a reference and the
  /// result takes the class of its slot: reference where `reference_slot` says the slot takes one, array inside an
  /// array scope, else value.
  Expected<void, Error> emit_implicit_intersection(const parser::AstNode& node, bool reference_slot) {
    const bool array_mode = name_body_ || evaluation_ == PtgEvaluation::kLegacyArray;
    const std::uint8_t result_class = !array_mode         ? kPtgValueClass
                                      : reference_slot    ? kPtgReferenceClass
                                      : in_array_operand_ ? kPtgArrayClass
                                                          : kPtgValueClass;
    RETURN_IF_ERROR(emit_hidden_callee("SINGLE"));
    next_slot_ = Slot{array_mode ? 'R' : xlsb_parameter_class("SINGLE", 0), false};
    RETURN_IF_ERROR(emit(node.as_implicit_intersection_operand()));
    emit_u8(out_, ClassedPtg(kPtgFuncVar, result_class));  // PtgFuncVar result
    emit_u8(out_, 2);                                      // cparams: name-ref + the operand
    emit_u16(out_, kFutureFunctionId);
    return Expected<void, Error>::Ok();
  }

  Expected<void, Error> emit_array(const parser::AstNode& node, std::uint8_t cls) {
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

  const NameOperandHook& name_operand_;
  /// The sheet holding the formula, -1 when it has none.
  const std::int32_t host_itab_;
  const std::vector<std::string>& sheet_names_;
  const SheetRangeTable& sheet_ranges_;
  const NameTable& name_table_;
  /// Parenthesis pairs per node, as the formula text prints them
  /// (`parser::collect_parenthesized_nodes`).
  parser::ParenCounts parens_;
  /// True while emitting the operation a memory token covers.
  bool in_memory_token_ = false;
  /// Where the next node `emit_node` starts sits; set by its parent.
  Slot next_slot_;
  /// Base cell of `PtgRefN` / `PtgAreaN` offsets, when the formula has one.
  const std::optional<PtgBaseCell> base_;
  /// See `PtgEvaluation`; a legacy formula with nothing to intersect is
  /// encoded as a dynamic-array one.
  PtgEvaluation evaluation_;
  Shapes shapes_;
  /// The formula's built-ins named as values (`function_value_refs`).
  std::vector<const parser::AstNode*> function_values_;
  /// A cell formula or defined name encoded as Excel 365 types it: calls take
  /// the classes Excel gives them there (`CallClass`), LET / LAMBDA
  /// parameters the class of their slot.
  bool measured_calls_ = false;
  /// A cell formula stored with the dynamic-array mark (`MarkedAsArea`).
  bool marked_ = false;
  /// The next `emit_call`'s slot takes a reference (see `emit_node`).
  bool call_in_reference_slot_ = false;
  /// The next `emit_call`'s token class when it is not a reference (`CallClass`).
  std::uint8_t call_class_ = kPtgValueClass;
  /// Inside a conditional format's array operand (see `emit_node`).
  bool in_array_operand_ = false;
  /// Written `@` nodes a legacy formula stores as nothing.
  std::vector<const parser::AstNode*> implied_at_;
  /// See `emit()`'s `promote` local. Cleared on the first call.
  bool is_root_ = true;
  const bool promote_root_;
  /// A defined name's body: reference-class root, array scope throughout.
  const bool name_body_;
  /// Source whitespace stored as `PtgAttrSpace` (`SourceWhitespace`).
  const parser::FormulaWhitespace whitespace_;
  std::vector<std::uint8_t> out_;
  /// `rgcb`: the array-constant extra-data area `emit_array` appends to.
  std::vector<std::uint8_t> extra_;
  /// Stack of `(parameter name, ilbl)` pairs currently in scope from an
  /// enclosing `LetBinding` (innermost last). Consulted by
  /// `emit_name_ref` before falling back to `name_table_`.
  std::vector<std::pair<std::string_view, std::uint32_t>> let_scope_;
};

}  // namespace

Expected<EncodedFormula, Error> encode_ptgs(const parser::AstNode& node, const std::vector<std::string>& sheet_names,
                                            const SheetRangeTable& sheet_ranges, const NameTable& name_table,
                                            PtgRootClass root_class, std::optional<PtgBaseCell> base,
                                            PtgEvaluation evaluation, const NameShapes& names, std::string_view source,
                                            const NameOperandHook& name_operand, std::int32_t host_itab) {
  parser::FormulaWhitespace whitespace;
  if (source.find_first_of(" \n") != std::string_view::npos) {
    SourceWhitespace(source, whitespace).collect(node);
  }
  Encoder enc(node, sheet_names, sheet_ranges, name_table, root_class, base, evaluation, names, std::move(whitespace),
              name_operand, host_itab);
  // A formula calling a volatile function itself (not through a name) opens
  // with `PtgAttrSemi`, without which Excel does not recalculate it
  // (in cells and name bodies; the u16 is unused). A whitespace
  // attr opening the formula carries the flag instead.
  const bool volatile_formula = formula_calls_volatile(node);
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
