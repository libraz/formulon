//
// Construction helpers for `Ref` values: a one-area reference from parsed
// endpoints, a 3-D span, a union and a grid. They resolve sheet qualifiers
// against the context's workbook and delegate the storage choice to
// `make_ref`.

#ifndef FORMULON_EVAL_REFERENCE_REF_VALUE_H_
#define FORMULON_EVAL_REFERENCE_REF_VALUE_H_

#include <cassert>
#include <cstddef>
#include <cstdint>
#include <string_view>
#include <vector>

#include "eval/declared_rect.h"
#include "parser/reference.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
namespace eval {

class EvalContext;

/// The `RefArea` covering `rect` on the sheets `sheet_first`..`sheet_last`
/// (workbook order; `RefArea::kHomeSheet` for the formula's own sheet). A
/// whole-axis rectangle sets `whole_col` / `whole_row` by the axis it spans.
RefArea make_ref_area(const DeclaredRect& rect, std::uint16_t sheet_first, std::uint16_t sheet_last,
                      RefOrigin origin) noexcept;

/// The rectangle `area` covers; `whole_axis` when it spans a whole row or column.
DeclaredRect ref_area_rect(const RefArea& area) noexcept;

/// A derived `kArea` reference over `rect` on the sheets of the one-area
/// reference `source`, keeping its dynamic mark.
Value derived_area_ref(const Value& source, const DeclaredRect& rect, Arena& arena);

/// The name of sheet `index` (`RefArea::kHomeSheet` gives the empty name,
/// read as the formula's own sheet); false when the workbook has no such sheet.
bool ref_sheet_name(const EvalContext& ctx, std::uint16_t index, std::string_view* name);

/// The area of `ref` when it is one area of this workbook (`kArea`, no book, a sheet the workbook has), with its
/// sheet name (empty = the formula's own sheet); a dynamic one is reported to `ctx` as read. False otherwise.
bool one_area_of(const Value& ref, const EvalContext& ctx, std::string_view* out_sheet, RefArea* out_area);

/// A `kArea` reference over `rect` on the sheet `sheet` names (empty = the
/// formula's own sheet). A name that is not a sheet of the workbook gives
/// `#REF!`, returned as a `Value`.
Value make_rect_ref(std::string_view sheet, const DeclaredRect& rect, RefOrigin origin, Arena& arena,
                    const EvalContext& ctx);

/// A `kArea` reference over the rectangle `[lhs : rhs]` (pass the same
/// reference twice for a single cell or a whole-axis token). A bare side
/// inherits the other side's sheet qualifier. A qualifier that does not name
/// a sheet of the workbook, or two different ones, gives `#REF!`; an endpoint
/// pair that declares no rectangle gives `#VALUE!`. A bare reference gets
/// `RefArea::kHomeSheet`. Returns the error as a `Value`.
Value make_area_ref(const parser::Reference& lhs, const parser::Reference& rhs, RefOrigin origin, Arena& arena,
                    const EvalContext& ctx);

/// A `kSpan3D` reference over the rectangle `[lhs : rhs]` on every sheet from
/// `sheet_begin` to `sheet_end`. A missing end sheet beside a present begin
/// sheet is `#NAME?`; any other missing sheet is `#REF!`. A span whose two
/// sheets coincide is a `kArea`.
Value make_span3d_ref(std::string_view sheet_begin, std::string_view sheet_end, const parser::Reference& lhs,
                      const parser::Reference& rhs, RefOrigin origin, Arena& arena, const EvalContext& ctx);

/// A `kUnion` of `count` own-workbook areas (one area is returned as a
/// `kArea`).
Value make_union_ref(Arena& arena, const RefArea* areas, std::uint32_t count);

/// A `kGrid` of `rows` x `cols` own-workbook elements, row-major. An element
/// is a rectangle on one sheet or an error element.
Value make_grid_ref(Arena& arena, const RefArea* elements, std::uint32_t rows, std::uint32_t cols);

/// Whether `v` is one element: a one-cell reference or a value that is no array. A grid of references is a computed
/// array, one element or more, and so is a 1x1 array.
bool is_one_element(const Value& v);

/// Element `index` of a grid when it is no reference: an error element's error
/// or a value element's value. False for an element that is an area.
bool grid_element_value(const RefView& view, std::size_t index, Value* out);

/// Element `index` of a grid as a value of its own: a one-area `Ref` for an
/// area, the error or value otherwise.
Value grid_element(const RefView& view, std::size_t index, Arena& arena);

/// The grid `grid`, whose elements keep values, with `fn` applied to every
/// element's value slot, including the placeholder a reference element keeps.
template <typename Fn>
Value map_grid_element_values(const Value& grid, const Fn& fn, Arena& arena) {
  assert(grid.is_ref() && grid.ref_form() == RefForm::kGrid && grid.as_ref().element_values != nullptr);
  const RefView view = grid.as_ref();
  std::vector<Value> values(view.element_values, view.element_values + static_cast<std::size_t>(view.rows) * view.cols);
  for (Value& value : values) {
    value = fn(value);
  }
  return make_ref(arena, RefForm::kGrid, view.book, view.areas, view.area_count, view.rows, view.cols,
                  view.element_books, values.data());
}

/// The `rows` x `cols` block of the grid `grid` at (`row_first`, `col_first`),
/// a grid itself even at 1 x 1.
Value grid_slice(const Value& grid, std::uint32_t row_first, std::uint32_t col_first, std::uint32_t rows,
                 std::uint32_t cols, Arena& arena);

/// The rows (`by_col` false) or columns of the grid `grid` named by the
/// 0-based `lanes`, in that order, as a grid.
Value grid_lanes(const Value& grid, const std::vector<std::uint32_t>& lanes, bool by_col, Arena& arena);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_REFERENCE_REF_VALUE_H_
