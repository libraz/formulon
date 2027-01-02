//
// The rectangle a reference pair *declares*, derived in one place.
//
// Excel treats one rectangle identically however it is spelled, so every
// consumer of a static reference has to agree on what `A:A`, `A:C`, `1:3`
// and `A1:C10` name: the dependency extractor (which cells a formula
// reads), the spilling position in `evaluate()` (what a bare range
// spills), `@` / `SINGLE` (what implicit intersection projects onto), and
// `ROWS` / `COLUMNS` (the shape reported for it). A full-axis endpoint is
// the reason they can disagree — it carries a meaningful coordinate only
// on its bounded axis, and the parser leaves the other one unspecified
// (`parser/reference.h`), so a copy of this derivation that reads
// `Reference::row` for a whole-column endpoint silently answers with a
// structure default.
//
// Nothing here consults a Sheet. Narrowing a whole-axis rectangle to the
// target sheet's populated extent is an enumeration decision that belongs
// to `EvalContext::expand_range` alone and must never be reported as a
// shape; `EvalContext::declared_range_rect` is what shape reporting asks
// instead.

#ifndef FORMULON_EVAL_DECLARED_RECT_H_
#define FORMULON_EVAL_DECLARED_RECT_H_

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string_view>

#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "value.h"  // formulon::ErrorCode

namespace formulon {

class Workbook;

namespace eval {

/// Whether sheet spellings `a` and `b` are identical or resolve to the same
/// sheet of `wb`; without a workbook, whether they agree under the case fold.
bool same_sheet_spelling(const Workbook* wb, std::string_view a, std::string_view b) noexcept;

/// Whether `sheet` names a sheet of `wb` other than `own`; false for a name `wb` does not hold.
bool names_other_sheet(const Workbook* wb, std::string_view sheet, const Sheet* own) noexcept;

/// Inclusive, 0-based rectangle in sheet coordinates.
struct DeclaredRect {
  std::uint32_t row_first = 0;
  std::uint32_t row_last = 0;
  std::uint32_t col_first = 0;
  std::uint32_t col_last = 0;
  /// True when the rectangle spans a whole grid axis because an endpoint
  /// was full-axis, rather than being bounded by two named corners.
  bool whole_axis = false;

  constexpr std::uint32_t rows() const noexcept { return row_last - row_first + 1U; }
  constexpr std::uint32_t cols() const noexcept { return col_last - col_first + 1U; }
  constexpr bool single_cell() const noexcept { return row_first == row_last && col_first == col_last; }
};

/// Derives the rectangle `[lhs : rhs]` declares. A single reference is its
/// own pair (`declared_rect(ref, ref)`), which is how `A:A` and `1:1` — the
/// spellings the parser folds into one `Ref` — are handled.
///
/// Endpoint order is normalised, so `A3:A1` and `A1:A3` yield one rectangle.
/// Two failure modes are distinguished because both already have an
/// established Excel vocabulary at the call sites:
///
///   * `#VALUE!` — the pair names no rectangle. A mixed-axis pair (`A:1`),
///     a lone full-axis endpoint composed with a bounded one, and a
///     reference flagged on both axes are all this case.
///   * `#REF!` — a named coordinate lies outside the grid.
inline Expected<DeclaredRect, ErrorCode> declared_rect(const parser::Reference& lhs, const parser::Reference& rhs) {
  // Only same-axis endpoints compose into a rectangle: `A:B3` would have an unbounded corner.
  if (lhs.is_full_col != rhs.is_full_col || lhs.is_full_row != rhs.is_full_row ||
      (lhs.is_full_col && lhs.is_full_row)) {
    return ErrorCode::Value;
  }
  if (lhs.is_full_col) {
    if (lhs.col >= Sheet::kMaxCols || rhs.col >= Sheet::kMaxCols) {
      return ErrorCode::Ref;
    }
    // Neither endpoint's `row` is read: a whole-column reference declares
    // the full grid height whatever the parser left in that field.
    return DeclaredRect{0U, Sheet::kMaxRows - 1U, std::min(lhs.col, rhs.col), std::max(lhs.col, rhs.col),
                        /*whole_axis=*/true};
  }
  if (lhs.is_full_row) {
    if (lhs.row >= Sheet::kMaxRows || rhs.row >= Sheet::kMaxRows) {
      return ErrorCode::Ref;
    }
    return DeclaredRect{std::min(lhs.row, rhs.row), std::max(lhs.row, rhs.row), 0U, Sheet::kMaxCols - 1U,
                        /*whole_axis=*/true};
  }
  if (!Sheet::coord_in_grid(lhs.row, lhs.col) || !Sheet::coord_in_grid(rhs.row, rhs.col)) {
    return ErrorCode::Ref;
  }
  return DeclaredRect{std::min(lhs.row, rhs.row), std::max(lhs.row, rhs.row), std::min(lhs.col, rhs.col),
                      std::max(lhs.col, rhs.col), /*whole_axis=*/false};
}

/// Whether `rect` has more cells than one read takes.
inline bool exceeds_one_read(const DeclaredRect& rect) noexcept {
  return static_cast<std::uint64_t>(rect.rows()) * rect.cols() > kMaxRangeExpansionCells;
}

/// What a reader takes from a range whose filled part has more cells than one read takes.
enum class LargeRead : std::uint8_t {
  kRefused,      ///< Nothing: the read fails with #CALC!.
  kFilledCells,  ///< The filled cells alone, in row-major order, for a reader no blank changes.
};

/// Whether a read of `rect` walks only its filled part: a whole axis, and any rectangle that declares more cells than
/// one read takes. Two ranges of one shape are both walked that way or neither is.
inline bool reads_filled_part(const DeclaredRect& rect) noexcept {
  return rect.whole_axis || exceeds_one_read(rect);
}

/// Whether the filled part of `rect` is cut below its last filled row; otherwise it is cut right of its last filled
/// column. A whole axis is cut along itself, any other rectangle along its longer side.
inline bool filled_part_ends_by_row(const DeclaredRect& rect) noexcept {
  return rect.rows() == Sheet::kMaxRows || (rect.cols() != Sheet::kMaxCols && rect.rows() >= rect.cols());
}

/// The leading `count` cells of a one-wide whole-axis rectangle (`B:B`, `3:3`), which is the part read when that
/// rectangle is paired cell by cell, in order, with `count` cells. False for any other rectangle or a zero count.
inline bool leading_cells_of_whole_line(const DeclaredRect& rect, std::size_t count, DeclaredRect* out) noexcept {
  if (!rect.whole_axis || count == 0U) {
    return false;
  }
  const bool column = rect.rows() == Sheet::kMaxRows && rect.col_first == rect.col_last;
  const bool row = rect.cols() == Sheet::kMaxCols && rect.row_first == rect.row_last;
  if (!column && !row) {
    return false;
  }
  const std::uint32_t len = column ? Sheet::kMaxRows : Sheet::kMaxCols;
  const auto last = static_cast<std::uint32_t>(std::min<std::size_t>(count, len) - 1U);
  *out = rect;
  out->whole_axis = false;
  (column ? out->row_last : out->col_last) = (column ? rect.row_first : rect.col_first) + last;
  return true;
}

/// The sheet qualifier a pair of endpoint qualifiers settles on: a bare side
/// inherits the other side's, and two qualified sides must name the same
/// sheet of `wb` (`same_sheet_spelling`) or the pair is `#VALUE!`. Empty means
/// the context's own sheet. Given the formula's sheet `own`, a bare left side
/// stays on it, so a right qualifier naming another sheet is `#VALUE!` too.
inline Expected<std::string_view, ErrorCode> merge_sheet_qualifiers(std::string_view lhs, std::string_view rhs,
                                                                    const Workbook* wb = nullptr,
                                                                    const Sheet* own = nullptr) {
  if (!lhs.empty() && !rhs.empty()) {
    if (!same_sheet_spelling(wb, lhs, rhs)) {
      return ErrorCode::Value;
    }
    return lhs;
  }
  if (lhs.empty() && own != nullptr && names_other_sheet(wb, rhs, own)) {
    return ErrorCode::Value;
  }
  return lhs.empty() ? rhs : lhs;
}

/// Fills the corner pair of the rectangle `[top, left]..[bottom, right]` on
/// `sheet`, the shape `EvalContext::expand_range` and `resolve_ref` take.
inline void set_rect_corner_refs(std::string_view sheet, std::uint32_t top, std::uint32_t left, std::uint32_t bottom,
                                 std::uint32_t right, parser::Reference* top_left,
                                 parser::Reference* bottom_right) noexcept {
  top_left->sheet = sheet;
  top_left->row = top;
  top_left->col = left;
  bottom_right->sheet = sheet;
  bottom_right->row = bottom;
  bottom_right->col = right;
}

/// Recognises the two AST spellings of a declared rectangle — a bare `Ref`
/// (`A1`, `A:A`, `1:1`) and a `RangeOp` over two `Ref`s — and writes the
/// endpoint pair for `declared_rect`. A single `Ref` yields the same
/// pointer twice.
///
/// Returns false for every other node, including a `RangeOp` whose
/// endpoints are reference-returning calls: those have a rectangle only
/// once evaluated, which is `resolve_range_endpoint`'s job, not this one's.
/// The out-params are left untouched in that case.
inline bool declared_rect_endpoints(const parser::AstNode& node, const parser::Reference** out_lhs,
                                    const parser::Reference** out_rhs) {
  if (node.kind() == parser::NodeKind::Ref) {
    *out_lhs = &node.as_ref();
    *out_rhs = *out_lhs;
    return true;
  }
  if (node.kind() != parser::NodeKind::RangeOp) {
    return false;
  }
  if (node.as_range_arity() != 2U) {
    return false;
  }
  const parser::AstNode& lhs = node.as_range_operand(0);
  const parser::AstNode& rhs = node.as_range_operand(1);
  if (lhs.kind() != parser::NodeKind::Ref || rhs.kind() != parser::NodeKind::Ref) {
    return false;
  }
  *out_lhs = &lhs.as_ref();
  *out_rhs = &rhs.as_ref();
  return true;
}

namespace detail {

/// Running state for `declared_rect_endpoint_pair`'s walk over a `:` chain.
/// Coordinates on an axis a leaf does not bound are folded in anyway and
/// simply never read, matching `declared_rect`'s own rule that a
/// whole-column endpoint's `row` is a structure default.
struct RangeChainFold {
  /// First nonempty qualifier, independent of the first coordinate leaf.
  /// Empty qualifiers inherit and must not hide a later sheet conflict.
  const parser::Reference* representative_sheet = nullptr;
  /// First nonempty qualifier that names a different sheet from
  /// `representative_sheet` (`same_sheet_spelling` against `workbook`), so
  /// the synthesised pair carries the conflict into `merge_sheet_qualifiers`
  /// rather than restating its rule here.
  const parser::Reference* other_sheet = nullptr;
  /// The workbook whose sheets the qualifiers resolve among; null compares them under the case fold.
  const Workbook* workbook = nullptr;
  /// Whether the chain's first leaf carries no qualifier.
  bool first_bare = false;
  /// Extents in the coordinates each leaf actually bounds: a whole-column
  /// leaf spans every row, a whole-row leaf spans every column.
  std::uint32_t row_first = 0;
  std::uint32_t row_last = 0;
  std::uint32_t col_first = 0;
  std::uint32_t col_last = 0;
  bool any_full_col = false;
  bool any_full_row = false;
  bool seen = false;
};

inline bool fold_range_chain(const parser::AstNode& node, RangeChainFold* acc) {
  if (node.kind() == parser::NodeKind::Ref) {
    const parser::Reference& ref = node.as_ref();
    // A leaf's own span, in grid coordinates. A whole-column reference
    // names no row and a whole-row reference names no column, so the
    // unnamed axis contributes the whole grid rather than the structure
    // default sitting in that field.
    const std::uint32_t leaf_row_first = ref.is_full_col ? 0U : ref.row;
    const std::uint32_t leaf_row_last = ref.is_full_col ? Sheet::kMaxRows - 1U : ref.row;
    const std::uint32_t leaf_col_first = ref.is_full_row ? 0U : ref.col;
    const std::uint32_t leaf_col_last = ref.is_full_row ? Sheet::kMaxCols - 1U : ref.col;
    acc->any_full_col = acc->any_full_col || ref.is_full_col;
    acc->any_full_row = acc->any_full_row || ref.is_full_row;
    if (!ref.sheet.empty()) {
      if (acc->representative_sheet == nullptr) {
        acc->representative_sheet = &ref;
      } else if (acc->other_sheet == nullptr &&
                 !same_sheet_spelling(acc->workbook, acc->representative_sheet->sheet, ref.sheet)) {
        acc->other_sheet = &ref;
      }
    }
    if (!acc->seen) {
      acc->first_bare = ref.sheet.empty();
      acc->row_first = leaf_row_first;
      acc->row_last = leaf_row_last;
      acc->col_first = leaf_col_first;
      acc->col_last = leaf_col_last;
      acc->seen = true;
      return true;
    }
    acc->row_first = std::min(acc->row_first, leaf_row_first);
    acc->row_last = std::max(acc->row_last, leaf_row_last);
    acc->col_first = std::min(acc->col_first, leaf_col_first);
    acc->col_last = std::max(acc->col_last, leaf_col_last);
    return true;
  }
  if (node.kind() != parser::NodeKind::RangeOp) {
    return false;
  }
  for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
    if (!fold_range_chain(node.as_range_operand(i), acc)) {
      return false;
    }
  }
  return true;
}

}  // namespace detail

/// Reduces a static reference expression to the endpoint pair that bounds
/// it, following a `:` chain to any depth.
///
/// Excel's `:` yields the bounding box of its two operands and composes, so
/// `A:C:E:G` names columns A through G and `COLUMNS` reports 7 for it. The
/// two-endpoint shapes -- a bare `Ref` and `RangeOp(Ref, Ref)` -- are
/// returned verbatim, so every spelling that resolved before keeps its
/// exact anchors and sheet qualifier and only a genuine chain synthesises
/// corners.
///
/// Returns false when `node` is not a static reference shape at all: a
/// `RangeOp` whose endpoints are reference-returning calls has a rectangle
/// only once evaluated, which is `resolve_range_endpoint`'s job.
///
/// The leaves do not have to bound the same axis. On Excel 365
/// (Mac, ja-JP, 16.112.1): `=COLUMNS(A:C:1:3)` is 16384 and
/// `=ROWS(A:C:1:3)` is 1048576 -- composing a whole-column span with a
/// whole-row span bounds the entire grid, it is not an error. Likewise
/// `=COLUMNS(A:C:E1)` is 5 and `=ROWS(A:C:E1)` is 1048576. The
/// two-endpoint `A:1` earns `#VALUE!` from `declared_rect` and keeps it,
/// but that spelling is a grammar case rather than a semantic one --
/// Excel rejects it when it is typed, so no answer for it is observable.
///
/// A chain's qualifiers resolve among `wb`'s sheets, so width variants of
/// one sheet agree and a third sheet anywhere in the chain is the conflict
/// the pair carries; without a workbook they compare under the case fold.
inline bool declared_rect_endpoint_pair(const parser::AstNode& node, parser::Reference* out_lhs,
                                        parser::Reference* out_rhs, const Workbook* wb = nullptr) {
  const parser::Reference* pair_lhs = nullptr;
  const parser::Reference* pair_rhs = nullptr;
  if (declared_rect_endpoints(node, &pair_lhs, &pair_rhs)) {
    *out_lhs = *pair_lhs;
    *out_rhs = *pair_rhs;
    return true;
  }
  detail::RangeChainFold acc;
  acc.workbook = wb;
  if (!detail::fold_range_chain(node, &acc) || !acc.seen) {
    return false;
  }
  parser::Reference lhs{};
  parser::Reference rhs{};
  // The synthesised pair is spelled so that `declared_rect` re-derives the
  // rectangle just folded, including whether it spans a whole axis --
  // `whole_axis` is what lets range expansion clamp the unbounded side to
  // the populated extent instead of enumerating the full grid.
  if (acc.any_full_col) {
    // Some leaf spans every row, so the row axis is whole and only the
    // column extent is carried. A whole-row leaf has already widened that
    // extent to the entire grid width.
    lhs.is_full_col = true;
    rhs.is_full_col = true;
    lhs.col = acc.col_first;
    rhs.col = acc.col_last;
  } else if (acc.any_full_row) {
    lhs.is_full_row = true;
    rhs.is_full_row = true;
    lhs.row = acc.row_first;
    rhs.row = acc.row_last;
  } else {
    lhs.row = acc.row_first;
    lhs.col = acc.col_first;
    rhs.row = acc.row_last;
    rhs.col = acc.col_last;
  }
  // A bare first leaf keeps the left side bare, so the pair still reads as a right qualifier.
  const parser::Reference* lhs_sheet =
      acc.first_bare && acc.other_sheet == nullptr ? nullptr : acc.representative_sheet;
  const parser::Reference* rhs_sheet = acc.other_sheet != nullptr ? acc.other_sheet : acc.representative_sheet;
  if (lhs_sheet != nullptr) {
    lhs.sheet = lhs_sheet->sheet;
    lhs.sheet_quoted = lhs_sheet->sheet_quoted;
  }
  if (rhs_sheet != nullptr) {
    rhs.sheet = rhs_sheet->sheet;
    rhs.sheet_quoted = rhs_sheet->sheet_quoted;
  }
  *out_lhs = lhs;
  *out_rhs = rhs;
  return true;
}

/// Writes the endpoint pair for `declared_rect` of a single-sheet cell-form
/// `ExternalRef` (`[Book]Sheet!A1:B2`, `[Book]Sheet!A:A`), so a whole column
/// of a supporting workbook declares every row whatever its cache holds.
///
/// Returns false for a defined-name or 3-D `ExternalRef` and for every other
/// node. It is kept apart from `declared_rect_endpoint_pair` because that
/// pair's callers resolve it against this workbook's own sheets.
inline bool external_ref_declared_endpoints(const parser::AstNode& node, const parser::Reference** out_lhs,
                                            const parser::Reference** out_rhs) {
  if (node.kind() != parser::NodeKind::ExternalRef || !node.as_external_ref_name().empty() ||
      !node.as_external_ref_sheet_end().empty()) {
    return false;
  }
  *out_lhs = &node.as_external_ref_cell();
  *out_rhs = &node.as_external_ref_cell_end();
  return true;
}

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_DECLARED_RECT_H_
