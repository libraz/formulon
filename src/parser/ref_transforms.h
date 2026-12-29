//
// Concrete `RefTransform` implementations used for whole-workbook
// edits and copy / cut-paste. The transforms live here rather than in the
// walker header (`ast_shift.h`) because several carry additional context
// (sheet name matching, optional new sheet name to emit).

#ifndef FORMULON_PARSER_REF_TRANSFORMS_H_
#define FORMULON_PARSER_REF_TRANSFORMS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "parser/ast_shift.h"
#include "parser/reference.h"
#include "sheet_name.h"
#include "utils/band.h"

namespace formulon {
namespace parser {

/// Renames every reference that names `old_name` to `new_name`.
///
/// A sheet spelling names `old_name` when it resolves to it among
/// `sheet_list` (the workbook's sheet names, `old_name` among them); without
/// a list, when the two agree under the case fold. Quoting of the new sheet name is recomputed from the new bytes:
/// if it cannot be represented unambiguously in bare A1 syntax, the
/// `Reference.sheet_quoted` flag is set so `format_a1` round-trips with
/// the canonical quoted form.
///
/// 3-D references store their sheet endpoints in a separate span slot. The
/// dedicated `apply_ref3d_span` hook maps those workbook-local endpoint names.
///
/// `old_name`, `new_name` and `sheet_list` must outlive the transform.
class SheetRenameTransform final : public RefTransform {
 public:
  SheetRenameTransform(std::string_view old_name, std::string_view new_name,
                       const sheet_names::NameList* sheet_list = nullptr) noexcept;

  /// Pure mapping from old to new for a single sheet field. Public so
  /// callers that want to manipulate refs outside the AST walker (for
  /// example, table-range rebinding) can reuse the logic.
  std::optional<std::string_view> remap_sheet(std::string_view sheet) const noexcept;

  std::optional<Reference> apply(const Reference& ref) const override;
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override;
  std::optional<std::string_view> apply_name_sheet(std::string_view sheet) const override;

 private:
  std::string_view old_name_;
  std::string_view new_name_;
  const sheet_names::NameList* sheet_list_;
  // Pre-computed quoting decision for the new name. Computing this once at
  // construction time keeps `apply` allocation-free.
  bool new_name_needs_quotes_;
};

/// Rewrites a copied sheet's formulas so references to the source sheet name
/// the copy instead.
///
/// - An ordinary reference or a sheet-scoped name qualified by `source` is
///   requalified by `copy`, its quoting recomputed as `SheetRenameTransform`
///   does. Unqualified references and other sheets are left alone.
/// - A 3-D span with exactly one endpoint on `source` collapses to `#REF!`
///   keeping its address (`#REF!A1`); a span whose two endpoints are both
///   `source` becomes the single-sheet reference `copy!tail`. Any other span
///   is unchanged.
/// - A structured reference whose table name resolves to a `table_map` key
///   among `table_list` takes the mapped display name.
///
/// Spellings resolve among `sheet_list` and `table_list`; a null list falls
/// back to the case fold. `source`, `copy` and the lists must outlive the
/// transform; `table_map` is owned.
class SheetCopyTransform final : public RefTransform {
 public:
  SheetCopyTransform(std::string_view source, std::string_view copy,
                     std::vector<std::pair<std::string, std::string>> table_map,
                     const sheet_names::NameList* sheet_list = nullptr,
                     const sheet_names::NameList* table_list = nullptr);

  std::optional<Reference> apply(const Reference& ref) const override;
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override;
  std::optional<std::string_view> apply_name_sheet(std::string_view sheet) const override;
  std::optional<StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                          std::string_view column) const override;
  RefCollapse collapse_form() const noexcept override { return RefCollapse::kKeepAddress; }

 private:
  SheetRenameTransform rename_;
  std::string_view source_;
  std::string_view copy_;
  std::vector<std::pair<std::string, std::string>> table_map_;
  const sheet_names::NameList* sheet_list_;
  const sheet_names::NameList* table_list_;
};

/// Shifts a formula's relative coordinates by a fixed offset, as when it is
/// copied to another cell.
///
/// Absolute (`$`) coordinates are kept; a whole row / column reference shifts
/// only the axis it carries. A shift past the sheet bounds is `#REF!`
/// (`std::nullopt`), or continues from the opposite edge under `kWrap`.
class CopyTransform final : public RefTransform {
 public:
  enum class GridEdge : std::uint8_t { kRefError, kWrap };

  CopyTransform(std::int32_t row_delta, std::int32_t col_delta, GridEdge edge = GridEdge::kRefError) noexcept
      : row_delta_(row_delta), col_delta_(col_delta), edge_(edge) {}

  std::optional<Reference> apply(const Reference& ref) const override;

 private:
  std::int32_t row_delta_;
  std::int32_t col_delta_;
  GridEdge edge_;
};

/// Rewrites a formula on the edited sheet for a same-sheet cut-paste of the
/// inclusive rectangle `src` to the rectangle whose top-left is `dst`
/// (0-based).
///
/// An unqualified single-cell reference inside `src` moves with it, `$` flags
/// kept as spelled. That is the only input the transform defines: callers
/// refuse any other reference before rewriting. Any other reference asserts,
/// and is left as written in a release build.
class MoveTransform final : public RefTransform {
 public:
  MoveTransform(std::uint32_t src_first_row, std::uint32_t src_first_col, std::uint32_t src_last_row,
                std::uint32_t src_last_col, std::uint32_t dst_row, std::uint32_t dst_col) noexcept
      : src_first_row_(src_first_row),
        src_first_col_(src_first_col),
        src_last_row_(src_last_row),
        src_last_col_(src_last_col),
        dst_row_(dst_row),
        dst_col_(dst_col) {}

  std::optional<Reference> apply(const Reference& ref) const override;
  std::optional<std::pair<Reference, Reference>> apply_range(const Reference& lhs, const Reference& rhs) const override;
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override;
  std::optional<std::string_view> apply_name_sheet(std::string_view sheet) const override;
  std::optional<StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                          std::string_view column) const override;
  bool preserves_ref3d_coordinates() const noexcept override { return true; }

 private:
  std::uint32_t src_first_row_;
  std::uint32_t src_first_col_;
  std::uint32_t src_last_row_;
  std::uint32_t src_last_col_;
  std::uint32_t dst_row_;
  std::uint32_t dst_col_;
};

/// Leaves every reference unchanged; `shift_refs` returns the input tree.
class IdentityTransform final : public RefTransform {
 public:
  std::optional<Reference> apply(const Reference& ref) const override { return ref; }
};

/// Rewrites workbook-local references after removing one sheet.
///
/// `pre_removal_sheet_order` is the workbook's sheet order before the removal;
/// the transform copies the string views so callers may pass a temporary
/// vector, but the referenced sheet-name bytes must remain alive for the
/// duration of `shift_refs`. `removed_index` is an index into that order.
/// Ordinary qualified references naming the removed sheet collapse to
/// `#REF!` keeping their address (`#REF!A1`); local, unqualified references
/// and references to other sheets are left untouched.
///
/// For a 3-D span, removing a middle sheet leaves the textual endpoints
/// unchanged. Removing an endpoint moves that endpoint one sheet inward in
/// the original direction (including reverse spans); a span left on one sheet
/// is spelled as the single-sheet reference. A span whose only sheet
/// is removed collapses to `#REF!`. An unresolved endpoint is preserved when
/// the removed sheet is not resolved by either endpoint; if the other endpoint
/// resolves to the removed sheet, the unresolved counterpart collapses to
/// `#REF!` because the inward direction cannot be determined.
///
/// A sheet spelling resolves among `pre_removal_sheet_order`. A name
/// qualified by the removed sheet collapses to `#REF!` unless it resolves to
/// one of `rebound_names`: those become `[0]!Name`, the workbook-scoped name
/// the removal promotes or rebinds to.
class SheetRemovalTransform final : public RefTransform {
 public:
  SheetRemovalTransform(const std::vector<std::string_view>& pre_removal_sheet_order, std::uint32_t removed_index,
                        std::vector<std::string> rebound_names = {});

  std::optional<Reference> apply(const Reference& ref) const override;
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override;
  std::optional<std::string_view> apply_name_sheet(std::string_view sheet) const override;
  bool rebinds_name_to_book(std::string_view sheet, std::string_view name) const noexcept override;
  RefCollapse collapse_form() const noexcept override { return RefCollapse::kKeepAddress; }

 private:
  static constexpr std::size_t kInvalidSheetIndex = static_cast<std::size_t>(-1);

  std::size_t find_sheet(std::string_view sheet) const noexcept;
  bool is_removed(std::size_t index) const noexcept;

  std::vector<std::string_view> pre_removal_sheet_order_;
  std::size_t removed_index_;
  std::vector<std::string> rebound_names_;
};

/// Rewrites 3-D spans for moving the sheet at `from` to `to` (a position in
/// the sheet list after the sheet is lifted out, as `Workbook::move_sheet`).
///
/// A span's text changes only when the move carries one endpoint across the
/// other: a first endpoint moved past the last takes the sheet that followed
/// it, a last endpoint moved before the first takes the sheet that preceded
/// it. A span left on one sheet, or `X:X` with `X` moved, is spelled as the
/// single-sheet reference. Any other span keeps its text, since membership
/// follows position. A reversed span is read in tab order and, when rewritten,
/// spelled in it. An endpoint that names no sheet leaves the span unchanged.
/// Every other reference is untouched.
///
/// The transform copies `pre_move_sheet_order`.
class SheetMoveTransform final : public RefTransform {
 public:
  SheetMoveTransform(const std::vector<std::string_view>& pre_move_sheet_order, std::uint32_t from, std::uint32_t to);

  std::optional<Reference> apply(const Reference& ref) const override { return ref; }
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override;

 private:
  std::size_t find_sheet(std::string_view sheet) const noexcept;
  std::size_t post_move_index(std::size_t index) const noexcept;

  std::vector<std::string> pre_move_sheet_order_;
  std::size_t from_;
  std::size_t to_;
};

/// Direction of a row/column structural edit.
enum class RowColEdit : std::uint8_t {
  kInsert,  ///< `count` rows/cols inserted starting at `index`.
  kDelete,  ///< `count` rows/cols deleted starting at `index`.
};

/// Axis on which a row/column structural edit operates.
enum class RowColAxis : std::uint8_t {
  kRow,
  kCol,
};

/// Reference rewriter for row / column insert and delete operations.
///
/// The transform applies to references whose sheet field resolves to
/// `target_sheet` among `sheet_list` (the case fold without a list).
/// References with an empty sheet
/// field are local to the formula's owning sheet; whether they fall in
/// scope depends on the formula's location, which is information the
/// per-Reference walker does not carry. The caller therefore runs the
/// transform once per sheet, toggling `local_means_target` when the
/// formula being rewritten lives on the target sheet itself.
///
/// Insert: every coordinate at or past `index` shifts by `count`.
/// Coordinates that would land past the sheet bound (`Sheet::kMaxRows` /
/// `kMaxCols`) collapse to `#REF!` via `std::nullopt`.
///
/// Delete: coordinates strictly less than `index` are unchanged; coords
/// in `[index, index + count)` collapse to `#REF!`; coords at or past
/// `index + count` shift down by `count`. For a range whose endpoints are
/// both in this transform's scope, a deletion that catches one endpoint
/// shrinks the surviving interval just as Excel does; the whole range becomes
/// `#REF!` only when every coordinate in it is deleted.
class RowColShiftTransform final : public RefTransform {
 public:
  RowColShiftTransform(std::string_view target_sheet, RowColAxis axis, RowColEdit edit, std::uint32_t index,
                       std::uint32_t count, bool local_means_target = false,
                       const sheet_names::NameList* sheet_list = nullptr) noexcept;

  /// An Insert / Delete Cells edit confined to `band`, the perpendicular
  /// extent (columns for a row-axis edit, rows for a column-axis one). A
  /// reference adjusts only when its perpendicular extent lies wholly inside
  /// the band; whole columns and whole rows never adjust. On a delete, a
  /// range whose axial extent lies in the deleted interval and that the band
  /// touches at one perpendicular end shrinks to its part outside the band.
  RowColShiftTransform(std::string_view target_sheet, RowColAxis axis, RowColEdit edit, std::uint32_t index,
                       std::uint32_t count, Band band, bool local_means_target = false,
                       const sheet_names::NameList* sheet_list = nullptr) noexcept;

  /// The same edit for a defined-name body: only `$` coordinates name a place on the sheet, a relative one is an
  /// offset from the cell using the name and stays as stored. A band edit moves a reference only when it is all `$`.
  RowColShiftTransform for_name_body() const noexcept {
    RowColShiftTransform copy = *this;
    copy.name_body_ = true;
    return copy;
  }

  /// Whether the edit reads `ref` as a place on the target sheet: in scope, not a name-body offset, and neither a
  /// whole row nor a whole column.
  bool targets(const Reference& ref) const noexcept;

  /// Whether `apply_range` maps `lhs` and `rhs` one endpoint at a time, as the base `RefTransform` does: a pair
  /// across sheets, out of scope, or with whole-axis flags that differ.
  bool maps_range_by_endpoint(const Reference& lhs, const Reference& rhs) const noexcept;

  std::optional<Reference> apply(const Reference& ref) const override;
  std::optional<std::pair<Reference, Reference>> apply_range(const Reference& lhs, const Reference& rhs) const override;
  bool preserves_ref3d_coordinates() const noexcept override { return true; }
  RefCollapse collapse_form() const noexcept override { return RefCollapse::kKeepSheet; }

 private:
  // Whether the edit leaves `ref` alone because it is an offset in a name body.
  bool is_name_offset(const Reference& ref) const noexcept;

  // Returns the rewritten coordinate, or std::nullopt for #REF!.
  std::optional<std::uint32_t> shift_axis(std::uint32_t coord, std::uint32_t bound) const noexcept;

  // Rewrites an inclusive interval on the edited axis. Unlike shift_axis,
  // this clamps an interval around a deletion to its surviving coordinates.
  std::optional<std::pair<std::uint32_t, std::uint32_t>> shift_interval(std::uint32_t first,
                                                                        std::uint32_t last) const noexcept;

  // True iff `ref.sheet` falls within the transform's scope.
  bool sheet_in_scope(std::string_view sheet) const noexcept;

  // True iff the perpendicular interval `[first, last]` lies inside the band
  // (always, for a whole row/column edit).
  bool inside_band(std::uint32_t first, std::uint32_t last) const noexcept;

  // The band edit's rule for a range whose perpendicular extent leaves the
  // band: unchanged, or the delete's shrink to the part outside the band.
  std::pair<Reference, Reference> apply_range_across_band(const Reference& lhs, const Reference& rhs) const;

  std::string_view target_sheet_;
  RowColAxis axis_;
  RowColEdit edit_;
  std::uint32_t index_;
  std::uint32_t count_;
  bool local_means_target_;
  const sheet_names::NameList* sheet_list_;
  std::optional<Band> band_;
  bool name_body_ = false;
};

/// Which end row of a `RowRotationTransform` window moves to the other end; every other window row steps one
/// row towards the end it leaves.
enum class RowRotation : std::uint8_t {
  kLastToFirst,  ///< `last_row` moves up to `first_row`; the rows above it move down one.
  kFirstToLast,  ///< `first_row` moves down to `last_row`; the rows below it move up one.
};

/// The table whose totals row a `RowRotationTransform` moves, as it is before the move: `top_row` is its header
/// row when `has_header`, else its first data row. Its totals row is the window end row that moves.
struct RotatedTable {
  std::uint32_t top_row;
  bool has_header;
};

/// Rewrites references for rotating rows `first_row..last_row` (0-based, `first_row < last_row`) within the
/// column band `band`, in the direction `rotation`: the table's totals row moves from one window end to the other.
/// The row it lands on is the anchor row. A range inside the band maps by the first rule that applies:
/// - A range covering exactly header + data, the whole table, the data or data + totals maps to the same part of
///   the moved table.
/// - A range whose end on the anchor row faces out of the window and whose other end lies past the window's far
///   side stays.
/// - Otherwise each endpoint in the window follows its cell; a pair that would invert becomes the anchor row.
/// A single cell follows the permutation. Under `kLastToFirst` a single cell in the band within `last_row -
/// first_row` rows of the grid end becomes `#REF!`, as the rows the move pushes below the table leave the grid.
/// A range that leaves the band takes, under `kLastToFirst`, the band delete of rows `first_row..last_row - 1`
/// followed by the band insert of as many rows after `first_row`; under `kFirstToLast` it stays. Scope, whole rows
/// and columns and name-body offsets are read as `RowColShiftTransform` reads them.
class RowRotationTransform final : public RefTransform {
 public:
  RowRotationTransform(std::string_view target_sheet, std::uint32_t first_row, std::uint32_t last_row, Band band,
                       RowRotation rotation, RotatedTable table, bool local_means_target = false,
                       const sheet_names::NameList* sheet_list = nullptr) noexcept;

  /// The same rotation for a defined-name body: only an all-`$` reference moves.
  RowRotationTransform for_name_body() const noexcept {
    return RowRotationTransform(erase_.for_name_body(), insert_.for_name_body(), band_, first_row_, last_row_,
                                rotation_, table_);
  }

  std::optional<Reference> apply(const Reference& ref) const override;
  std::optional<std::pair<Reference, Reference>> apply_range(const Reference& lhs, const Reference& rhs) const override;
  bool preserves_ref3d_coordinates() const noexcept override { return true; }
  RefCollapse collapse_form() const noexcept override { return RefCollapse::kKeepSheet; }

  /// True iff columns `first_col..last_col` (0-based) reach both into and out of the band, the shape that
  /// `apply_range` maps as a band edit rather than by the rotation.
  bool straddles_band(std::uint32_t first_col, std::uint32_t last_col) const noexcept {
    return first_col <= band_.last && band_.first <= last_col && (first_col < band_.first || band_.last < last_col);
  }

 private:
  RowRotationTransform(RowColShiftTransform erase, RowColShiftTransform insert, Band band, std::uint32_t first_row,
                       std::uint32_t last_row, RowRotation rotation, RotatedTable table) noexcept
      : erase_(erase),
        insert_(insert),
        band_(band),
        first_row_(first_row),
        last_row_(last_row),
        rotation_(rotation),
        table_(table) {}

  // True iff `ref` lies in the band on a row in `first..last`.
  bool in_rows(const Reference& ref, std::uint32_t first, std::uint32_t last) const noexcept;
  // The row the permutation sends `row` (inside the window) to.
  std::uint32_t rotated_row(std::uint32_t row) const noexcept;
  // The totals row before the move, and the anchor row it lands on.
  std::uint32_t totals_row() const noexcept { return rotation_ == RowRotation::kLastToFirst ? last_row_ : first_row_; }
  std::uint32_t anchor_row() const noexcept { return rotation_ == RowRotation::kLastToFirst ? first_row_ : last_row_; }
  // The rows `top..bottom` of the same table part after the move, when `top..bottom` is a whole part before it.
  std::optional<std::pair<std::uint32_t, std::uint32_t>> moved_table_part(std::uint32_t top,
                                                                          std::uint32_t bottom) const noexcept;

  RowColShiftTransform erase_;
  RowColShiftTransform insert_;
  Band band_;
  std::uint32_t first_row_;
  std::uint32_t last_row_;
  RowRotation rotation_;
  RotatedTable table_;
};

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_REF_TRANSFORMS_H_
