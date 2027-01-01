//
// The reference operators over `Ref` values. See `ops.h`.

#include "eval/reference/ops.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <optional>
#include <vector>

#include "eval/declared_rect.h"
#include "eval/eval_context.h"
#include "eval/reference/ref_value.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

namespace {

RefOrigin origin_of(const RefArea& a) noexcept {
  return static_cast<RefOrigin>(a.origin);
}

// `RefArea` stores these in bit-fields; the masks state the widths.
RefOrigin merged_origin(const RefArea& a, const RefArea& b) noexcept {
  if (origin_of(a) == RefOrigin::kSpelled || origin_of(b) == RefOrigin::kSpelled) {
    return RefOrigin::kSpelled;
  }
  if (origin_of(a) == RefOrigin::kDerived || origin_of(b) == RefOrigin::kDerived) {
    return RefOrigin::kDerived;
  }
  return RefOrigin::kImplicit;
}

// The index of the formula's own sheet, or `kHomeSheet` when the context does
// not locate it in a workbook.
std::uint16_t home_sheet_index(const EvalContext& ctx) noexcept {
  const Workbook* wb = ctx.workbook();
  const Sheet* current = ctx.current_sheet();
  if (wb == nullptr || current == nullptr) {
    return RefArea::kHomeSheet;
  }
  for (std::size_t i = 0; i < wb->sheet_count() && i < RefArea::kErrorElement; ++i) {
    if (&wb->sheet(i) == current) {
      return static_cast<std::uint16_t>(i);
    }
  }
  return RefArea::kHomeSheet;
}

bool spans_sheets(const Value& v) noexcept {
  return v.is_ref() && v.ref_form() == RefForm::kSpan3D;
}

// Reads both operands as area lists of one book, or gives the error to return. The first error operand, left to right,
// comes before either operand's kind (`5:NA()` is #N/A), as a plain error of its code: Excel saves no detail for it
// (`ROW(A1:INDIRECT(x))`, `(A1,INDIRECT(x))`). A 3-D operand, `span_error`, outranks a grid one on either side.
std::optional<Value> take_operands(const Value& lhs, const Value& rhs, ErrorCode span_error, RefView* a, RefView* b) {
  for (const Value* v : {&lhs, &rhs}) {
    if (v->is_error()) {
      return Value::error(v->as_error());
    }
  }
  if (spans_sheets(lhs) || spans_sheets(rhs)) {
    return Value::error(span_error);
  }
  if (!lhs.is_ref() || !rhs.is_ref() || lhs.ref_form() == RefForm::kGrid || rhs.ref_form() == RefForm::kGrid) {
    return Value::error(ErrorCode::Value);
  }
  *a = lhs.as_ref();
  *b = rhs.as_ref();
  if (a->book != b->book) {
    return Value::error(ErrorCode::Value);
  }
  return std::nullopt;
}

// The sheet a `:` box over `a` and `b` lies on; false when they name two different sheets. Only a spelled left
// qualifier reaches a bare right side (`Sheet2!A1:B2`); a bare left side, and a bare `b` out of a union
// (`Sheet2!A1:(B1,C1)`), stay on the formula's sheet.
bool range_sheet(const RefArea& a, const RefArea& b, bool b_in_union, std::uint16_t book, const EvalContext& ctx,
                 std::uint16_t* out) {
  if (a.sheet_first == b.sheet_first) {
    *out = a.sheet_first;
    return true;
  }
  const bool a_bare = a.sheet_first == RefArea::kHomeSheet;
  const bool b_bare = b.sheet_first == RefArea::kHomeSheet;
  if (a_bare == b_bare) {
    return false;
  }
  const RefArea& qualified = a_bare ? b : a;
  const bool own_sheet = book == 0 && qualified.sheet_first == home_sheet_index(ctx);
  if (!own_sheet && (a_bare || b_in_union || origin_of(qualified) == RefOrigin::kDerived)) {
    return false;
  }
  *out = qualified.sheet_first;
  return true;
}

// The sheet an intersection of `a` and `b` lies on; false when they name two
// different sheets.
bool intersect_sheet(const RefArea& a, const RefArea& b, std::uint16_t* out) {
  if (a.sheet_first == b.sheet_first || b.sheet_first == RefArea::kHomeSheet) {
    *out = a.sheet_first;
    return true;
  }
  if (a.sheet_first == RefArea::kHomeSheet) {
    *out = b.sheet_first;
    return true;
  }
  return false;
}

bool spans_all_rows(const RefArea& a) noexcept {
  return a1::spans_all_rows(a.row_first, a.row_last);
}

bool spans_all_cols(const RefArea& a) noexcept {
  return a1::spans_all_cols(a.col_first, a.col_last);
}

Value finish(Arena& arena, RefForm form, std::uint16_t book, const RefArea* areas, std::uint32_t count, bool dynamic) {
  const Value result = make_ref(arena, form, book, areas, count);
  return dynamic ? result.with_ref_dynamic() : result;
}

}  // namespace

Value ref_range(const Value& lhs, const Value& rhs, Arena& arena, const EvalContext& ctx) {
  RefView a{};
  RefView b{};
  if (const std::optional<Value> err = take_operands(lhs, rhs, ErrorCode::Value, &a, &b)) {
    return *err;
  }
  // The box bounds every area of both operands, a union's areas included: `(A1,B1):C1` is A1:C1.
  RefArea box = a.areas[0];
  bool whole_col = false;
  bool whole_row = false;
  const auto extend = [&](const RefArea& y, bool in_union) {
    std::uint16_t sheet = RefArea::kHomeSheet;
    if (!range_sheet(box, y, in_union, a.book, ctx, &sheet)) {
      return false;
    }
    DeclaredRect bounds;
    bounds.row_first = std::min<std::uint32_t>(box.row_first, y.row_first);
    bounds.row_last = std::max<std::uint32_t>(box.row_last, y.row_last);
    bounds.col_first = std::min<std::uint32_t>(box.col_first, y.col_first);
    bounds.col_last = std::max<std::uint32_t>(box.col_last, y.col_last);
    whole_col = whole_col || box.whole_col || y.whole_col;
    whole_row = whole_row || box.whole_row || y.whole_row;
    box = make_ref_area(bounds, sheet, sheet, merged_origin(box, y));
    return true;
  };
  for (std::uint32_t i = 1; i < a.area_count; ++i) {
    if (!extend(a.areas[i], a.form == RefForm::kUnion)) {
      return Value::error(ErrorCode::Value);
    }
  }
  for (std::uint32_t i = 0; i < b.area_count; ++i) {
    if (!extend(b.areas[i], b.form == RefForm::kUnion)) {
      return Value::error(ErrorCode::Value);
    }
  }
  box.whole_col = static_cast<std::uint16_t>(whole_col && spans_all_rows(box));
  box.whole_row = static_cast<std::uint16_t>(whole_row && spans_all_cols(box));
  return finish(arena, RefForm::kArea, a.book, &box, 1, lhs.ref_is_dynamic() || rhs.ref_is_dynamic());
}

Value ref_intersect(const Value& lhs, const Value& rhs, Arena& arena, const EvalContext& ctx) {
  (void)ctx;
  RefView a{};
  RefView b{};
  if (const std::optional<Value> err = take_operands(lhs, rhs, ErrorCode::Value, &a, &b)) {
    return *err;
  }
  std::vector<RefArea> cells;
  for (std::uint32_t i = 0; i < a.area_count; ++i) {
    for (std::uint32_t j = 0; j < b.area_count; ++j) {
      const RefArea& x = a.areas[i];
      const RefArea& y = b.areas[j];
      std::uint16_t sheet = RefArea::kHomeSheet;
      if (!intersect_sheet(x, y, &sheet)) {
        return Value::error(ErrorCode::Ref);
      }
      const std::uint32_t row_first = std::max<std::uint32_t>(x.row_first, y.row_first);
      const std::uint32_t row_last = std::min<std::uint32_t>(x.row_last, y.row_last);
      const std::uint32_t col_first = std::max<std::uint32_t>(x.col_first, y.col_first);
      const std::uint32_t col_last = std::min<std::uint32_t>(x.col_last, y.col_last);
      if (row_first > row_last || col_first > col_last) {
        continue;
      }
      DeclaredRect rect;
      rect.row_first = row_first;
      rect.row_last = row_last;
      rect.col_first = col_first;
      rect.col_last = col_last;
      RefArea part = make_ref_area(rect, sheet, sheet, merged_origin(x, y));
      part.whole_col = static_cast<std::uint16_t>(x.whole_col && y.whole_col);
      part.whole_row = static_cast<std::uint16_t>(x.whole_row && y.whole_row);
      cells.push_back(part);
    }
  }
  if (cells.empty()) {
    return Value::error(ErrorCode::Null);
  }
  const std::uint32_t count = static_cast<std::uint32_t>(cells.size());
  return finish(arena, count == 1U ? RefForm::kArea : RefForm::kUnion, a.book, cells.data(), count,
                lhs.ref_is_dynamic() || rhs.ref_is_dynamic());
}

Value ref_union(const Value& lhs, const Value& rhs, Arena& arena, const EvalContext& ctx) {
  (void)ctx;
  RefView a{};
  RefView b{};
  if (const std::optional<Value> err = take_operands(lhs, rhs, ErrorCode::Name, &a, &b)) {
    return *err;
  }
  for (std::uint32_t i = 0; i < a.area_count; ++i) {
    for (std::uint32_t j = 0; j < b.area_count; ++j) {
      const RefArea& x = a.areas[i];
      const RefArea& y = b.areas[j];
      const bool spelled = origin_of(x) == RefOrigin::kSpelled && origin_of(y) == RefOrigin::kSpelled;
      if (spelled && x.sheet_first != RefArea::kHomeSheet && y.sheet_first != RefArea::kHomeSheet &&
          x.sheet_first != y.sheet_first) {
        return Value::error(ErrorCode::Value);
      }
    }
  }
  std::vector<RefArea> areas;
  areas.reserve(static_cast<std::size_t>(a.area_count) + b.area_count);
  areas.insert(areas.end(), a.areas, a.areas + a.area_count);
  areas.insert(areas.end(), b.areas, b.areas + b.area_count);
  return finish(arena, RefForm::kUnion, a.book, areas.data(), static_cast<std::uint32_t>(areas.size()),
                lhs.ref_is_dynamic() || rhs.ref_is_dynamic());
}

}  // namespace eval
}  // namespace formulon
