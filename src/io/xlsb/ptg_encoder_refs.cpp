#include <algorithm>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_encoder.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record_writer.h"
#include "parser/reference.h"
#include "utils/a1_ref.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {
namespace {

// A 3-D reference's ixti is a u16.
// @limit: format
constexpr int kMaxIxti = 0xFFFF;

Error IxtiOverflow() {
  return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet range index exceeds 65535", kCtx);
}

constexpr std::uint8_t ValueClassPtg(std::uint8_t reference_class_ptg) {
  return static_cast<std::uint8_t>((reference_class_ptg & kPtgTypeMask) | kPtgValueClass);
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
/// same-sheet cell, area and whole-line references by `,` and single-area ` `
/// alone, so they can be computed without evaluation; an empty
/// intersection leaves no rectangle. False for anything else.
bool StaticRects(const parser::AstNode& node, std::vector<Rect>& out) {
  auto plain = [](const parser::AstNode& n) {
    return n.kind() == parser::NodeKind::Ref && n.as_ref().sheet.empty() && !n.as_ref().is_full_col &&
           !n.as_ref().is_full_row;
  };
  // A whole column spans every row and a whole row every column.
  auto rect_of = [](const parser::Reference& ref) {
    return Rect{ref.is_full_col ? 0U : ref.row, ref.is_full_col ? a1::kMaxRows - 1U : ref.row,
                ref.is_full_row ? 0U : ref.col, ref.is_full_row ? a1::kMaxCols - 1U : ref.col};
  };
  switch (node.kind()) {
    case parser::NodeKind::Ref:
      if (!node.as_ref().sheet.empty()) {
        return false;
      }
      out.push_back(rect_of(node.as_ref()));
      return true;
    case parser::NodeKind::RangeOp: {
      // One area token keeps the cell-only rule unless both ends are whole
      // columns or whole rows; a longer chain names the bounding box of its endpoints.
      const auto whole = [&node](bool parser::Reference::*axis) {
        return node.as_range_operand(0).as_ref().*axis && node.as_range_operand(1).as_ref().*axis;
      };
      const bool area = node.as_range_arity() == 2U && parser::range_token_width(node, 0) == 2U &&
                        !whole(&parser::Reference::is_full_col) && !whole(&parser::Reference::is_full_row);
      bool seen = false;
      Rect box{};
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        const parser::AstNode& operand = node.as_range_operand(i);
        Rect r{};
        if (operand.kind() == parser::NodeKind::Ref && (plain(operand) || (!area && operand.as_ref().sheet.empty()))) {
          r = rect_of(operand.as_ref());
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

}  // namespace

Expected<void, Error> Encoder::emit_ref(const parser::Reference& ref, std::uint8_t cls) {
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

Expected<void, Error> Encoder::emit_area_ref(const parser::Reference& first, const parser::Reference& last,
                                             std::string_view sheet, std::uint8_t cls) {
  // A shared, data-validation or CF formula stores a relative axis of a whole column or row as an offset (measured).
  if (sheet.empty() && base_ && offset_whole_axes_ && (IsRelative(first) || IsRelative(last))) {
    emit_u8(out_, ClassedPtg(kPtgAreaN, cls));  // PtgAreaN
    emit_area(out_, OffsetFrom(first, *base_), OffsetFrom(last, *base_));
    return Expected<void, Error>::Ok();
  }
  if (sheet.empty()) {
    emit_u8(out_, ClassedPtg(kPtgArea, cls));  // PtgArea
    emit_area(out_, first, last);
    return Expected<void, Error>::Ok();
  }
  ASSIGN_OR_RETURN(const std::uint16_t ixti, resolve_single_sheet_ixti(sheet));
  emit_area3d_at(ixti, first, last, cls);
  return Expected<void, Error>::Ok();
}

parser::Reference Encoder::Rebased(const parser::Reference& ref) const {
  return base_ ? OffsetFrom(ref, *base_) : ref;
}

void Encoder::emit_ref3d_at(std::uint16_t ixti, const parser::Reference& ref, std::uint8_t cls) {
  emit_u8(out_, ClassedPtg(kPtgRef3d, cls));  // PtgRef3d
  emit_u16(out_, ixti);
  emit_loc(out_, Rebased(ref));
}

void Encoder::emit_area3d_at(std::uint16_t ixti, const parser::Reference& first, const parser::Reference& last,
                             std::uint8_t cls) {
  emit_u8(out_, ClassedPtg(kPtgArea3d, cls));  // PtgArea3d
  emit_u16(out_, ixti);
  emit_area(out_, Rebased(first), Rebased(last));
}

Expected<void, Error> Encoder::emit_dead_sheet_ref(const parser::RefErrorSite& site, std::uint8_t cls) {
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

Expected<void, Error> Encoder::emit_ref_error(const parser::RefErrorSite* site, std::uint8_t cls) {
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

Expected<void, Error> Encoder::emit_ref3d(const parser::AstNode& node, bool promote) {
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

Expected<void, Error> Encoder::emit_external_ref(const parser::AstNode& node, std::uint8_t cls, bool promote) {
  const std::uint32_t position = external_link_position(sheet_ranges_, node);
  if (position == 0U) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                      "xlsb encoder: cross-workbook reference names no saved link",
                      std::string(kCtx) + std::string(" book=") + std::string(node.as_external_ref_book()));
  }
  const XlsbLinkTables& link = sheet_ranges_.links[position - 1U];
  const std::string_view name = node.as_external_ref_name();
  if (node.kind() == parser::NodeKind::ExternalRef && node.as_external_ref_is_table()) {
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

Expected<std::uint16_t, Error> Encoder::resolve_single_sheet_ixti(std::string_view sheet) {
  const int itab = resolve_ixti(sheet_names_, sheet);
  if (itab < 0) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet not found for 3-D ref",
                      std::string(kCtx) + std::string(" sheet=") + std::string(sheet));
  }
  return resolve_range_ixti(itab, itab);
}

Expected<std::uint16_t, Error> Encoder::resolve_range_ixti(int itab_first, int itab_last, std::uint32_t book) {
  const int ixti = try_resolve_range_ixti(itab_first, itab_last, book);
  if (ixti < 0) {
    return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, "xlsb encoder: sheet range not pre-registered", kCtx);
  }
  if (ixti > kMaxIxti) {
    return IxtiOverflow();
  }
  return static_cast<std::uint16_t>(ixti);
}

int Encoder::try_resolve_range_ixti(int itab_first, int itab_last, std::uint32_t book) const {
  const XtiEntry want{book, itab_first, itab_last};
  for (std::size_t i = 0; i < sheet_ranges_.xti.size(); ++i) {
    if (sheet_ranges_.xti[i] == want) {
      return static_cast<int>(i);
    }
  }
  return -1;
}

Expected<void, Error> Encoder::emit_range(const parser::AstNode& node, bool promote, std::uint8_t cls, bool name_wrap) {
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
  if (!promote && !cached && (!name_wrap || in_memory_token_)) {
    return emit_range_tokens(node);
  }
  emit_u8(out_, promote ? ValueClassPtg(kPtgMemFunc) : kPtgMemFunc);  // PtgMemFunc
  return emit_wrapped_range(node);
}

Expected<void, Error> Encoder::emit_wrapped_range(const parser::AstNode& node) {
  const std::size_t cce_at = out_.size();
  emit_u16(out_, 0);
  const bool outer = std::exchange(in_memory_token_, true);
  const auto status = emit_range_tokens(node);
  in_memory_token_ = outer;
  RETURN_IF_ERROR(status);
  return patch_memory_cce(cce_at);
}

Expected<void, Error> Encoder::patch_memory_cce(std::size_t cce_at) {
  const std::size_t cce = out_.size() - cce_at - 2U;
  return patch_u16(cce_at, cce, "memory token (cce>65535)");
}

Expected<void, Error> Encoder::emit_range_tokens(const parser::AstNode& node) {
  const std::uint32_t n = node.as_range_arity();
  for (std::uint32_t i = 0; i < n;) {
    const std::uint32_t width = parser::range_token_width(node, i);
    bool emitted = false;
    if (width == 2U) {
      RETURN_IF_ERROR(emit_area_token(node, i, kPtgReferenceClass, &emitted));
    }
    if (!emitted) {
      // An area that has no area encoding is its two corners joined by `:`.
      range_operand_ = true;
      RETURN_IF_ERROR(emit(node.as_range_operand(i)));
      if (width == 2U) {
        range_operand_ = true;
        RETURN_IF_ERROR(emit(node.as_range_operand(i + 1U)));
        emit_u8(out_, kPtgRange);  // PtgRange
      }
    }
    if (i > 0U) {
      emit_space(node, parser::WhitespaceSlot::kBeforeOperator, static_cast<std::uint16_t>(i - 1U));
      emit_u8(out_, kPtgRange);  // PtgRange
    }
    i += width;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Encoder::emit_area_token(const parser::AstNode& node, std::uint32_t i, std::uint8_t cls,
                                               bool* emitted) {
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
    if (ixti > kMaxIxti) {
      return IxtiOverflow();
    }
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

Expected<void, Error> Encoder::emit_union_or_intersect(const parser::AstNode& node) {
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

Expected<void, Error> Encoder::emit_reference_operation(const parser::AstNode& node, bool value_taken) {
  if (in_memory_token_) {
    return emit_union_or_intersect(node);  // Only the outermost operation carries one.
  }
  std::vector<Rect> rects;
  // A formula with a base cell (CF / DV) is evaluated per cell, so it has no single result to cache.
  const bool cached = promote_root_ && !base_;
  const bool is_static = cached && StaticRects(node, rects);
  if (is_static) {
    if (value_taken && rects.size() != 1U) {
      mem_err_at_ = out_.size();
      emit_u8(out_, ValueClassPtg(kPtgMemErr));  // PtgMemErr
      emit_u8(out_, error_wire_code(rects.empty() ? ErrorCode::Null : ErrorCode::Value));
      emit_u8(out_, 0);
      emit_u16(out_, 0);
      return emit_wrapped(node);
    }
    if (!rects.empty()) {
      emit_u8(out_, value_taken ? ValueClassPtg(kPtgMemArea) : kPtgMemArea);  // PtgMemArea
      emit_u32(out_, 0);                                                      // unused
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
  if (cached ? !is_static : !promote_root_ && value_taken) {
    emit_u8(out_, cached && value_taken ? ValueClassPtg(kPtgMemFunc) : kPtgMemFunc);  // PtgMemFunc
    return emit_wrapped(node);
  }
  return emit_union_or_intersect(node);
}

Expected<void, Error> Encoder::emit_wrapped(const parser::AstNode& node) {
  const std::size_t cce_at = out_.size();
  emit_u16(out_, 0);
  in_memory_token_ = true;
  const auto status = emit_union_or_intersect(node);
  in_memory_token_ = false;
  RETURN_IF_ERROR(status);
  return patch_memory_cce(cce_at);
}

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
