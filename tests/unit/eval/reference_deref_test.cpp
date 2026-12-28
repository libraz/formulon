//
// `Ref` construction, the reference operators and dereference: each read
// agrees with the evaluator's own, every grid class reads as specified, and
// reads are reported once to the right observer.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/declared_rect.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ops.h"
#include "eval/reference/ref_value.h"
#include "eval/tail_array.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "parser/reference.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::uint16_t kHome = RefArea::kHomeSheet;

// One note a dynamic-read observer received.
struct Note {
  std::string sheet;
  DeclaredRect rect;
};

void CollectNote(void* user, std::string_view sheet, const DeclaredRect& rect) {
  static_cast<std::vector<Note>*>(user)->push_back(Note{std::string(sheet), rect});
}

parser::Reference Corner(std::uint32_t row, std::uint32_t col, std::string_view sheet = {}) {
  parser::Reference r{};
  r.row = row;
  r.col = col;
  r.sheet = sheet;
  return r;
}

// Sheet s (0-based), row r, column c (both 0-based) hold s * 100 + (r + 1) * 10 + (c + 1).
double CellValue(std::uint32_t s, std::uint32_t r, std::uint32_t c) {
  return static_cast<double>(s * 100U + (r + 1U) * 10U + (c + 1U));
}

class DerefTest : public ::testing::Test {
 protected:
  DerefTest() : wb_(Workbook::create()) {
    wb_.add_sheet("Sheet2");
    wb_.add_sheet("Sheet3");
    for (std::uint32_t s = 0; s < 3U; ++s) {
      for (std::uint32_t r = 0; r < 5U; ++r) {
        for (std::uint32_t c = 0; c < 5U; ++c) {
          wb_.sheet(s).set_cell_value(r, c, Value::number(CellValue(s, r, c)));
        }
      }
    }
    // D1 holds text and E5 is empty, on Sheet1.
    wb_.sheet(0).set_cell_value(0, 3, Value::text("x"));
    wb_.sheet(0).set_cell_value(4, 4, Value::blank());
  }

  EvalContext Ctx() { return test::workbook_context(wb_, wb_.sheet(0), state_); }

  Value Eval(const char* source) {
    parser::Parser p(source, parse_arena_);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << source;
    if (root == nullptr) {
      return Value::error(ErrorCode::Name);
    }
    return evaluate(*root, arena_, default_registry(), Ctx());
  }

  RefArea Area(std::uint32_t r1, std::uint32_t c1, std::uint32_t r2, std::uint32_t c2, std::uint16_t sheet = kHome,
               RefOrigin origin = RefOrigin::kSpelled) {
    return make_ref_area(DeclaredRect{r1, r2, c1, c2, false}, sheet, sheet, origin);
  }

  Value AreaRef(std::uint32_t r1, std::uint32_t c1, std::uint32_t r2, std::uint32_t c2, std::uint16_t sheet = kHome,
                RefOrigin origin = RefOrigin::kSpelled) {
    const RefArea a = Area(r1, c1, r2, c2, sheet, origin);
    return make_ref(arena_, RefForm::kArea, 0, &a, 1);
  }

  Value Grid(const std::vector<RefArea>& elements, std::uint32_t rows, std::uint32_t cols) {
    return make_grid_ref(arena_, elements.data(), rows, cols);
  }

  // 2 x 2: a one-cell element (A1 = 11), a multi-cell one (A1:B2), an error
  // element (#REF!) and a one-cell element (B2 = 22).
  Value MixedGrid(std::vector<RefArea>* elements) {
    *elements = {Area(0, 0, 0, 0), Area(0, 0, 1, 1), RefArea::error_element(ErrorCode::Ref), Area(1, 1, 1, 1)};
    return Grid(*elements, 2, 2);
  }

  Value Cells(const Value& ref, ReadCount count, std::vector<Value>* out, bool span = true) {
    auto r = deref_cells(ref, span, arena_, default_registry(), Ctx(), count);
    if (!r) {
      return Value::error(r.error());
    }
    *out = r.value().cells;
    return Value::blank();
  }

  static double Sum(const std::vector<Value>& cells) {
    double total = 0.0;
    for (const Value& v : cells) {
      if (v.is_number()) {
        total += v.as_number();
      }
    }
    return total;
  }

  static void ExpectError(const Value& v, ErrorCode code, const char* what) {
    ASSERT_TRUE(v.is_error()) << what << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), code) << what;
  }

  static void ExpectSame(const Value& got, const Value& want, const char* what) {
    if (!want.is_array()) {
      EXPECT_TRUE(got == want) << what << ": " << got.debug_to_string() << " vs " << want.debug_to_string();
      return;
    }
    ASSERT_TRUE(got.is_array()) << what << ": " << got.debug_to_string();
    ASSERT_EQ(got.as_array_rows(), want.as_array_rows()) << what;
    ASSERT_EQ(got.as_array_cols(), want.as_array_cols()) << what;
    for (std::uint32_t i = 0; i < want.as_array_rows() * want.as_array_cols(); ++i) {
      EXPECT_TRUE(got.as_array_cells()[i] == want.as_array_cells()[i]) << what << " cell " << i;
    }
  }

  Workbook wb_;
  EvalState state_;
  Arena parse_arena_;
  Arena arena_;
};

// ---------------------------------------------------------------------------
// Reads agree with the evaluator
// ---------------------------------------------------------------------------

TEST_F(DerefTest, SingleCellReadsAsTheEvaluatorReadsIt) {
  const Value ref = make_area_ref(Corner(1, 1), Corner(1, 1), RefOrigin::kSpelled, arena_, Ctx());
  ASSERT_TRUE(ref.is_ref());
  EXPECT_EQ(ref.ref_form(), RefForm::kArea);
  const Shaped read = deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  EXPECT_EQ(read.tail_array, nullptr);
  ExpectSame(read.value, Eval("B2"), "B2");
  ExpectSame(deref_top_left(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted), Eval("B2"), "top-left");
}

TEST_F(DerefTest, RectangleReadsAsTheEvaluatorReadsIt) {
  const Value ref = make_area_ref(Corner(0, 0), Corner(2, 1), RefOrigin::kSpelled, arena_, Ctx());
  const Shaped read = deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ExpectSame(read.value, Eval("A1:B3"), "A1:B3");
  auto cells = deref_cells(ref, false, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_TRUE(cells);
  EXPECT_EQ(cells.value().rows, 3U);
  EXPECT_EQ(cells.value().cols, 2U);
  ASSERT_EQ(cells.value().cells.size(), 6U);
  for (std::uint32_t i = 0; i < 6U; ++i) {
    EXPECT_TRUE(cells.value().cells[i] == read.value.as_array_cells()[i]) << i;
  }
}

TEST_F(DerefTest, CrossSheetRectangleReadsAsTheEvaluatorReadsIt) {
  const Value ref = make_area_ref(Corner(0, 0, "Sheet2"), Corner(1, 1), RefOrigin::kSpelled, arena_, Ctx());
  ASSERT_TRUE(ref.is_ref());
  EXPECT_EQ(ref.as_ref().areas[0].sheet_first, 1U);
  const Shaped read = deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ExpectSame(read.value, Eval("Sheet2!A1:B2"), "Sheet2!A1:B2");
  ExpectError(make_area_ref(Corner(0, 0, "Nope"), Corner(1, 1), RefOrigin::kSpelled, arena_, Ctx()), ErrorCode::Ref,
              "unknown sheet");
  ExpectError(make_area_ref(Corner(0, 0, "Sheet2"), Corner(1, 1, "Sheet3"), RefOrigin::kSpelled, arena_, Ctx()),
              ErrorCode::Ref, "two sheets");
}

TEST_F(DerefTest, WholeColumnAndRowReadAtDeclaredSize) {
  parser::Reference col = Corner(0, 0);
  col.is_full_col = true;
  const Value col_ref = make_area_ref(col, col, RefOrigin::kSpelled, arena_, Ctx());
  EXPECT_NE(col_ref.as_ref().areas[0].whole_col, 0U);
  const Shaped col_read = deref_shaped(col_ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_NE(col_read.tail_array, nullptr);
  EXPECT_EQ(col_read.tail_array->rows, Sheet::kMaxRows);
  EXPECT_EQ(col_read.tail_array->cols, 1U);
  std::vector<Value> cells;
  ASSERT_TRUE(Cells(col_ref, ReadCount::kCounted, &cells).is_blank());
  const Value want_col = Eval("SUM(A:A)");
  ASSERT_TRUE(want_col.is_number());
  EXPECT_EQ(Sum(cells), want_col.as_number());

  parser::Reference row = Corner(0, 0);
  row.is_full_row = true;
  const Value row_ref = make_area_ref(row, row, RefOrigin::kSpelled, arena_, Ctx());
  EXPECT_NE(row_ref.as_ref().areas[0].whole_row, 0U);
  const Shaped row_read = deref_shaped(row_ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_NE(row_read.tail_array, nullptr);
  EXPECT_EQ(row_read.tail_array->cols, Sheet::kMaxCols);
  ASSERT_TRUE(Cells(row_ref, ReadCount::kCounted, &cells).is_blank());
  const Value want_row = Eval("SUM(1:1)");
  ASSERT_TRUE(want_row.is_number());
  EXPECT_EQ(Sum(cells), want_row.as_number());
}

TEST_F(DerefTest, SpanReadsEverySheetOnlyWhereAccepted) {
  const Value ref = make_span3d_ref("Sheet1", "Sheet3", Corner(0, 0), Corner(1, 1), RefOrigin::kSpelled, arena_, Ctx());
  ASSERT_TRUE(ref.is_ref());
  EXPECT_EQ(ref.ref_form(), RefForm::kSpan3D);
  std::vector<Value> cells;
  ASSERT_TRUE(Cells(ref, ReadCount::kCounted, &cells).is_blank());
  EXPECT_EQ(cells.size(), 12U);
  const Value want = Eval("SUM(Sheet1:Sheet3!A1:B2)");
  ASSERT_TRUE(want.is_number());
  EXPECT_EQ(Sum(cells), want.as_number());
  ExpectError(Cells(ref, ReadCount::kCounted, &cells, /*span=*/false), ErrorCode::Ref, "span refused");
  const Shaped value_read = deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ExpectSame(value_read.value, Eval("Sheet1:Sheet3!A1:B2"), "span as value");
  ExpectError(make_span3d_ref("Sheet1", "Missing", Corner(0, 0), Corner(0, 0), RefOrigin::kSpelled, arena_, Ctx()),
              ErrorCode::Name, "missing end sheet");
  ExpectError(make_span3d_ref("Missing", "Sheet2", Corner(0, 0), Corner(0, 0), RefOrigin::kSpelled, arena_, Ctx()),
              ErrorCode::Ref, "missing begin sheet");
}

TEST_F(DerefTest, UnionReadsEveryArea) {
  const Value ref = ref_union(AreaRef(0, 0, 1, 0), AreaRef(0, 2, 1, 2), arena_, Ctx());
  ASSERT_TRUE(ref.is_ref());
  EXPECT_EQ(ref.ref_form(), RefForm::kUnion);
  std::vector<Value> cells;
  ASSERT_TRUE(Cells(ref, ReadCount::kCounted, &cells).is_blank());
  EXPECT_EQ(cells.size(), 4U);
  const Value want = Eval("SUM((A1:A2,C1:C2))");
  ASSERT_TRUE(want.is_number());
  EXPECT_EQ(Sum(cells), want.as_number());
  ExpectError(deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted).value, ErrorCode::Value,
              "union as value");
}

TEST_F(DerefTest, LetReturnsAUnionAsAReference) {
  const Value sum = Eval("SUM(LET(u,(A1,B1),u))");
  ASSERT_TRUE(sum.is_number());
  EXPECT_EQ(sum.as_number(), 23.0);
  const Value areas = Eval("SUM(LET(u,(A1:A2,C1:C2),u))");
  ASSERT_TRUE(areas.is_number());
  EXPECT_EQ(areas.as_number(), 68.0);
  // A function reading its values in order refuses the returned union as it refuses a written one.
  ExpectError(Eval("GCD(LET(u,(A1,B1),u))"), ErrorCode::Value, "GCD of a LET union");
  ExpectError(Eval("CONCAT(LET(u,(A1,B1),u))"), ErrorCode::Value, "CONCAT of a LET union");
}

TEST_F(DerefTest, AReturnedEmptyColumnIsOneAreaForTheInOrderReaders) {
  for (const char* source : {"CONCAT(Z:Z)", "CONCAT(LET(u,Z:Z,u))", "CONCAT(INDIRECT(\"Z:Z\"))"}) {
    const Value v = Eval(source);
    ASSERT_TRUE(v.is_text()) << source << " " << v.debug_to_string();
    EXPECT_EQ(v.as_text(), "") << source;
  }
}

TEST_F(DerefTest, DynamicMarkLeavesTheFormIntact) {
  const Value plain = AreaRef(0, 0, 1, 1);
  const Value marked = plain.with_ref_dynamic();
  EXPECT_FALSE(plain.ref_is_dynamic());
  EXPECT_TRUE(marked.ref_is_dynamic());
  EXPECT_EQ(marked.ref_form(), RefForm::kArea);
  EXPECT_EQ(marked.as_ref().areas[0].row_last, 1U);
  EXPECT_FALSE(Value::number(1.0).with_ref_dynamic().ref_is_dynamic());
  const Value external = [&] {
    const RefArea a = Area(0, 0, 0, 0, 0);
    return make_ref(arena_, RefForm::kArea, 1, &a, 1).with_ref_dynamic();
  }();
  EXPECT_TRUE(external.ref_is_dynamic());
  EXPECT_EQ(external.ref_form(), RefForm::kArea);
  EXPECT_EQ(external.as_ref().book, 1U);
}

// ---------------------------------------------------------------------------
// Operators
// ---------------------------------------------------------------------------

TEST_F(DerefTest, EmptyIntersectionIsNull) {
  ExpectError(ref_intersect(AreaRef(0, 0, 1, 0), AreaRef(0, 2, 1, 2), arena_, Ctx()), ErrorCode::Null, "disjoint");
}

TEST_F(DerefTest, IntersectionIsTheOverlap) {
  const Value r = ref_intersect(AreaRef(0, 0, 2, 2), AreaRef(1, 1, 3, 3), arena_, Ctx());
  ASSERT_TRUE(r.is_ref());
  ASSERT_EQ(r.ref_form(), RefForm::kArea);
  const RefArea& a = r.as_ref().areas[0];
  EXPECT_EQ(a.row_first, 1U);
  EXPECT_EQ(a.row_last, 2U);
  EXPECT_EQ(a.col_first, 1U);
  EXPECT_EQ(a.col_last, 2U);
}

TEST_F(DerefTest, UnionOperandIntersectsAreaByArea) {
  const Value u = ref_union(AreaRef(0, 0, 4, 0), AreaRef(0, 2, 4, 2), arena_, Ctx());
  const Value r = ref_intersect(u, AreaRef(1, 0, 2, 2), arena_, Ctx());
  ASSERT_TRUE(r.is_ref());
  ASSERT_EQ(r.ref_form(), RefForm::kUnion);
  ASSERT_EQ(r.as_ref().area_count, 2U);
  EXPECT_EQ(r.as_ref().areas[0].col_first, 0U);
  EXPECT_EQ(r.as_ref().areas[1].col_first, 2U);
  EXPECT_EQ(r.as_ref().areas[1].row_first, 1U);
  EXPECT_EQ(r.as_ref().areas[1].row_last, 2U);
}

TEST_F(DerefTest, CrossSheetOperandsFail) {
  ExpectError(ref_intersect(AreaRef(0, 0, 1, 1, 0), AreaRef(0, 0, 1, 1, 1), arena_, Ctx()), ErrorCode::Ref,
              "intersect across sheets");
  ExpectError(ref_range(AreaRef(0, 0, 0, 0, 0), AreaRef(1, 1, 1, 1, 1), arena_, Ctx()), ErrorCode::Value,
              "range across sheets");
}

TEST_F(DerefTest, RangeIsTheBoundingBoxOfAChain) {
  const Value ab = ref_range(AreaRef(0, 0, 0, 0), AreaRef(2, 2, 2, 2), arena_, Ctx());
  const Value abc = ref_range(ab, AreaRef(4, 4, 4, 4), arena_, Ctx());
  ASSERT_TRUE(abc.is_ref());
  const RefArea& a = abc.as_ref().areas[0];
  EXPECT_EQ(a.row_first, 0U);
  EXPECT_EQ(a.row_last, 4U);
  EXPECT_EQ(a.col_first, 0U);
  EXPECT_EQ(a.col_last, 4U);
  const Value reversed = ref_range(AreaRef(4, 4, 4, 4), AreaRef(0, 0, 0, 0), arena_, Ctx());
  EXPECT_EQ(reversed.as_ref().areas[0].row_first, 0U);
  EXPECT_EQ(reversed.as_ref().areas[0].row_last, 4U);
}

TEST_F(DerefTest, RangeOverWholeColumnsKeepsTheAxisMark) {
  parser::Reference a = Corner(0, 0);
  a.is_full_col = true;
  parser::Reference c = Corner(0, 2);
  c.is_full_col = true;
  const Value r = ref_range(make_area_ref(a, a, RefOrigin::kSpelled, arena_, Ctx()),
                            make_area_ref(c, c, RefOrigin::kSpelled, arena_, Ctx()), arena_, Ctx());
  ASSERT_TRUE(r.is_ref());
  const RefArea& box = r.as_ref().areas[0];
  EXPECT_NE(box.whole_col, 0U);
  EXPECT_EQ(box.whole_row, 0U);
  EXPECT_EQ(box.col_first, 0U);
  EXPECT_EQ(box.col_last, 2U);
}

TEST_F(DerefTest, RangeRejectsNonAreas) {
  // A union operand is no rejection: the box bounds every one of its areas.
  const Value u = ref_union(AreaRef(0, 0, 0, 0), AreaRef(2, 2, 2, 2), arena_, Ctx());
  const Value box = ref_range(u, AreaRef(1, 1, 1, 1), arena_, Ctx());
  ASSERT_TRUE(box.is_ref());
  ASSERT_EQ(box.ref_form(), RefForm::kArea);
  EXPECT_EQ(box.as_ref().areas[0].row_first, 0U);
  EXPECT_EQ(box.as_ref().areas[0].row_last, 2U);
  EXPECT_EQ(box.as_ref().areas[0].col_first, 0U);
  EXPECT_EQ(box.as_ref().areas[0].col_last, 2U);
  ExpectError(ref_range(Value::number(1.0), AreaRef(0, 0, 0, 0), arena_, Ctx()), ErrorCode::Value, "number operand");
  ExpectError(ref_range(Value::error(ErrorCode::Div0), AreaRef(0, 0, 0, 0), arena_, Ctx()), ErrorCode::Div0,
              "error operand");
}

TEST_F(DerefTest, OriginMergeFollowsTheQualifier) {
  // A spelled left sheet reaches a bare right operand; a bare left one stays on the own sheet.
  const Value spelled = ref_range(AreaRef(1, 1, 1, 1, 1, RefOrigin::kSpelled),
                                  AreaRef(0, 0, 0, 0, kHome, RefOrigin::kImplicit), arena_, Ctx());
  ASSERT_TRUE(spelled.is_ref());
  EXPECT_EQ(spelled.as_ref().areas[0].sheet_first, 1U);
  EXPECT_EQ(spelled.as_ref().areas[0].origin, static_cast<std::uint16_t>(RefOrigin::kSpelled));
  ExpectError(ref_range(AreaRef(0, 0, 0, 0, kHome, RefOrigin::kImplicit), AreaRef(1, 1, 1, 1, 1, RefOrigin::kSpelled),
                        arena_, Ctx()),
              ErrorCode::Value, "bare left, foreign spelled right");
  // A derived sheet does not reach a bare operand unless it is the own sheet.
  ExpectError(ref_range(AreaRef(0, 0, 0, 0, kHome, RefOrigin::kImplicit), AreaRef(1, 1, 1, 1, 1, RefOrigin::kDerived),
                        arena_, Ctx()),
              ErrorCode::Value, "derived foreign sheet");
  const Value own = ref_range(AreaRef(0, 0, 0, 0, kHome, RefOrigin::kImplicit),
                              AreaRef(1, 1, 1, 1, 0, RefOrigin::kDerived), arena_, Ctx());
  ASSERT_TRUE(own.is_ref());
  EXPECT_EQ(own.as_ref().areas[0].sheet_first, 0U);
  EXPECT_EQ(own.as_ref().areas[0].origin, static_cast<std::uint16_t>(RefOrigin::kDerived));
  // Two bare operands stay bare.
  const Value bare = ref_range(AreaRef(0, 0, 0, 0, kHome, RefOrigin::kImplicit),
                               AreaRef(1, 1, 1, 1, kHome, RefOrigin::kImplicit), arena_, Ctx());
  EXPECT_EQ(bare.as_ref().areas[0].sheet_first, kHome);
  EXPECT_EQ(bare.as_ref().areas[0].origin, static_cast<std::uint16_t>(RefOrigin::kImplicit));
}

TEST_F(DerefTest, UnionRules) {
  const Value ab = ref_union(AreaRef(0, 0, 0, 0), AreaRef(2, 2, 2, 2), arena_, Ctx());
  const Value abc = ref_union(ab, AreaRef(4, 4, 4, 4), arena_, Ctx());
  ASSERT_TRUE(abc.is_ref());
  ASSERT_EQ(abc.ref_form(), RefForm::kUnion);
  ASSERT_EQ(abc.as_ref().area_count, 3U);
  EXPECT_EQ(abc.as_ref().areas[0].row_first, 0U);
  EXPECT_EQ(abc.as_ref().areas[2].row_first, 4U);

  const Value span =
      make_span3d_ref("Sheet1", "Sheet2", Corner(0, 0), Corner(0, 0), RefOrigin::kSpelled, arena_, Ctx());
  ExpectError(ref_union(span, AreaRef(0, 0, 0, 0), arena_, Ctx()), ErrorCode::Name, "3-D operand");
  ExpectError(ref_union(AreaRef(0, 0, 0, 0), span, arena_, Ctx()), ErrorCode::Name, "3-D operand on the right");

  const std::vector<RefArea> elements = {Area(0, 0, 0, 0)};
  const Value grid = Grid(elements, 1, 1);
  ExpectError(ref_union(grid, AreaRef(0, 0, 0, 0), arena_, Ctx()), ErrorCode::Value, "grid operand");

  ExpectError(ref_union(AreaRef(0, 0, 0, 0, 0), AreaRef(0, 0, 0, 0, 1), arena_, Ctx()), ErrorCode::Value,
              "two spelled sheets");
  const Value mixed = ref_union(AreaRef(0, 0, 0, 0, 0), AreaRef(0, 0, 0, 0, 1, RefOrigin::kDerived), arena_, Ctx());
  EXPECT_TRUE(mixed.is_ref());
  const Value bare = ref_union(AreaRef(0, 0, 0, 0, kHome, RefOrigin::kImplicit), AreaRef(0, 0, 0, 0, 1), arena_, Ctx());
  EXPECT_TRUE(bare.is_ref());
}

TEST_F(DerefTest, OperatorsPropagateTheDynamicMark) {
  const Value plain = AreaRef(0, 0, 1, 1);
  const Value other = AreaRef(1, 1, 2, 2);
  const Value marked = AreaRef(1, 1, 2, 2).with_ref_dynamic();
  EXPECT_FALSE(ref_range(plain, other, arena_, Ctx()).ref_is_dynamic());
  EXPECT_FALSE(ref_intersect(plain, other, arena_, Ctx()).ref_is_dynamic());
  EXPECT_FALSE(ref_union(plain, other, arena_, Ctx()).ref_is_dynamic());
  EXPECT_TRUE(ref_range(plain, marked, arena_, Ctx()).ref_is_dynamic());
  EXPECT_TRUE(ref_range(marked, plain, arena_, Ctx()).ref_is_dynamic());
  EXPECT_TRUE(ref_intersect(plain, marked, arena_, Ctx()).ref_is_dynamic());
  EXPECT_TRUE(ref_union(marked, plain, arena_, Ctx()).ref_is_dynamic());
}

// ---------------------------------------------------------------------------
// Grid classes
// ---------------------------------------------------------------------------

TEST_F(DerefTest, ElementErrorClass) {
  std::vector<RefArea> elements;
  const Value grid = MixedGrid(&elements);
  const Value v =
      materialise_grid(grid, GridArg::kElementError, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* c = v.as_array_cells();
  ExpectError(c[0], ErrorCode::Value, "one-cell");
  ExpectError(c[1], ErrorCode::Value, "multi-cell");
  ExpectError(c[2], ErrorCode::Ref, "error element");
  ExpectError(c[3], ErrorCode::Value, "one-cell");
  // A grid read as a value is the same array.
  const Shaped shaped = deref_shaped(grid, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ExpectSame(shaped.value, v, "default dereference");
}

TEST_F(DerefTest, PerValueClass) {
  std::vector<RefArea> elements;
  const Value grid = MixedGrid(&elements);
  const Value v =
      materialise_grid(grid, GridArg::kPerValue, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_TRUE(v.is_array());
  const Value* c = v.as_array_cells();
  ASSERT_TRUE(c[0].is_number());
  EXPECT_EQ(c[0].as_number(), CellValue(0, 0, 0));
  ExpectError(c[1], ErrorCode::Value, "multi-cell");
  ExpectError(c[2], ErrorCode::Ref, "error element");
  ASSERT_TRUE(c[3].is_number());
  EXPECT_EQ(c[3].as_number(), CellValue(0, 1, 1));
}

TEST_F(DerefTest, TopLeftClass) {
  std::vector<RefArea> elements;
  const Value grid = MixedGrid(&elements);
  // Unfiltered: every element's top-left cell, an error element as its error.
  const Value raw =
      materialise_grid(grid, GridArg::kTopLeft, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_TRUE(raw.is_array());
  ASSERT_EQ(raw.as_array_rows(), 4U);
  ASSERT_EQ(raw.as_array_cols(), 1U);
  EXPECT_EQ(raw.as_array_cells()[0].as_number(), CellValue(0, 0, 0));
  EXPECT_EQ(raw.as_array_cells()[1].as_number(), CellValue(0, 0, 0));
  ExpectError(raw.as_array_cells()[2], ErrorCode::Ref, "error element");
  EXPECT_EQ(raw.as_array_cells()[3].as_number(), CellValue(0, 1, 1));

  // Through SUM's range-sourced filter an error element is the whole result.
  const FunctionDef* sum = default_registry().lookup("SUM");
  ASSERT_NE(sum, nullptr);
  ExpectError(materialise_grid(grid, GridArg::kTopLeft, sum, arena_, default_registry(), Ctx(), ReadCount::kCounted),
              ErrorCode::Ref, "filtered error element");

  // Text and blank cells are skipped as for a range.
  const std::vector<RefArea> cells = {Area(0, 0, 0, 0), Area(0, 3, 0, 3), Area(4, 4, 4, 4), Area(1, 1, 1, 1)};
  const Value filtered = materialise_grid(Grid(cells, 1, 4), GridArg::kTopLeft, sum, arena_, default_registry(), Ctx(),
                                          ReadCount::kCounted);
  ASSERT_TRUE(filtered.is_array());
  ASSERT_EQ(filtered.as_array_rows(), 2U);
  EXPECT_EQ(filtered.as_array_cells()[0].as_number(), CellValue(0, 0, 0));
  EXPECT_EQ(filtered.as_array_cells()[1].as_number(), CellValue(0, 1, 1));

  // Nothing kept: a single blank.
  const std::vector<RefArea> only_text = {Area(0, 3, 0, 3)};
  const Value none = materialise_grid(Grid(only_text, 1, 1), GridArg::kTopLeft, sum, arena_, default_registry(), Ctx(),
                                      ReadCount::kCounted);
  ASSERT_TRUE(none.is_array());
  EXPECT_EQ(none.as_array_rows(), 1U);
  EXPECT_TRUE(none.as_array_cells()[0].is_blank());
}

TEST_F(DerefTest, OpaqueClass) {
  std::vector<RefArea> elements;
  const Value grid = MixedGrid(&elements);
  const Value v =
      materialise_grid(grid, GridArg::kOpaque, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_TRUE(v.is_array());
  const Value* c = v.as_array_cells();
  for (const std::size_t i : {0U, 1U, 3U}) {
    EXPECT_TRUE(c[i].is_opaque_element()) << i;
  }
  ExpectError(c[2], ErrorCode::Ref, "error element");
}

TEST_F(DerefTest, WholeResultClasses) {
  std::vector<RefArea> elements;
  const Value grid = MixedGrid(&elements);
  ExpectError(
      materialise_grid(grid, GridArg::kWholeValue, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted),
      ErrorCode::Value, "whole #VALUE!");
  ExpectError(
      materialise_grid(grid, GridArg::kWholeNA, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted),
      ErrorCode::NA, "whole #N/A");
}

TEST_F(DerefTest, DispatcherClassesAndNonGridsPassThrough) {
  std::vector<RefArea> elements;
  const Value grid = MixedGrid(&elements);
  for (const GridArg cls : {GridArg::kPerRef, GridArg::kKeepRef, GridArg::kReshape, GridArg::kLambdaElement}) {
    const Value v = materialise_grid(grid, cls, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted);
    ASSERT_TRUE(v.is_ref());
    EXPECT_EQ(v.ref_form(), RefForm::kGrid);
    EXPECT_EQ(v.as_ref().rows, 2U);
    EXPECT_EQ(v.as_ref().cols, 2U);
  }
  const Value area = AreaRef(0, 0, 1, 1);
  const Value v =
      materialise_grid(area, GridArg::kElementError, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  ASSERT_TRUE(v.is_ref());
  EXPECT_EQ(v.ref_form(), RefForm::kArea);
}

// ---------------------------------------------------------------------------
// Read reporting
// ---------------------------------------------------------------------------

TEST_F(DerefTest, CountedReadsReachTheObserverAndUncountedOnesDoNot) {
  state_.observe_reads_of(&wb_.sheet(0), 0, 0, 7U);
  const Value ref = AreaRef(0, 0, 1, 1);
  std::vector<Value> cells;
  ASSERT_TRUE(Cells(ref, ReadCount::kUncounted, &cells).is_blank());
  EXPECT_TRUE(state_.observed_reads().empty());
  ASSERT_TRUE(Cells(ref, ReadCount::kCounted, &cells).is_blank());
  ASSERT_EQ(state_.observed_reads().size(), 1U);
  EXPECT_EQ(state_.observed_reads()[0], 7U);

  state_.clear_observed_reads();
  deref_top_left(ref, arena_, default_registry(), Ctx(), ReadCount::kUncounted);
  deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kUncounted);
  EXPECT_TRUE(state_.observed_reads().empty());
  deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted);
  EXPECT_EQ(state_.observed_reads().size(), 1U);
}

TEST_F(DerefTest, OnlyDynamicReferencesReportTheirRectangles) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const Value plain = AreaRef(0, 0, 1, 1);
  deref_cells(plain, false, arena_, default_registry(), ctx, ReadCount::kCounted);
  deref_shaped(plain, arena_, default_registry(), ctx, ReadCount::kCounted);
  EXPECT_TRUE(notes.empty());

  const Value dynamic = plain.with_ref_dynamic();
  deref_cells(dynamic, false, arena_, default_registry(), ctx, ReadCount::kCounted);
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].sheet, "");
  EXPECT_EQ(notes[0].rect.row_first, 0U);
  EXPECT_EQ(notes[0].rect.row_last, 1U);
  EXPECT_EQ(notes[0].rect.col_first, 0U);
  EXPECT_EQ(notes[0].rect.col_last, 1U);

  // Uncounted reads are reported to the graph all the same.
  notes.clear();
  deref_cells(dynamic, false, arena_, default_registry(), ctx, ReadCount::kUncounted);
  EXPECT_EQ(notes.size(), 1U);

  // A qualified sheet is reported by name.
  notes.clear();
  deref_cells(AreaRef(0, 0, 0, 0, 1).with_ref_dynamic(), false, arena_, default_registry(), ctx, ReadCount::kCounted);
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].sheet, "Sheet2");
}

TEST_F(DerefTest, ElementReadsAreCoalescedPerRectangle) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  // Two elements on one rectangle, one on another, and a multi-cell element
  // that reads only its top-left cell, which is the first rectangle again.
  const std::vector<RefArea> elements = {Area(0, 0, 0, 0), Area(1, 1, 1, 1), Area(0, 0, 0, 0), Area(0, 0, 1, 1)};
  const Value grid = Grid(elements, 2, 2).with_ref_dynamic();
  const Value v =
      materialise_grid(grid, GridArg::kTopLeft, nullptr, arena_, default_registry(), ctx, ReadCount::kCounted);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(notes.size(), 2U);
  EXPECT_NE(notes[0].rect.row_first, notes[1].rect.row_first);
  for (const Note& n : notes) {
    EXPECT_TRUE(n.rect.single_cell());
  }

  // Classes that read no cell report nothing.
  notes.clear();
  materialise_grid(grid, GridArg::kElementError, nullptr, arena_, default_registry(), ctx, ReadCount::kCounted);
  materialise_grid(grid, GridArg::kOpaque, nullptr, arena_, default_registry(), ctx, ReadCount::kCounted);
  EXPECT_TRUE(notes.empty());

  // PV reads only its one-cell elements: A1 twice and B2 once.
  materialise_grid(grid, GridArg::kPerValue, nullptr, arena_, default_registry(), ctx, ReadCount::kUncounted);
  EXPECT_EQ(notes.size(), 2U);
}

TEST_F(DerefTest, UnionAreasOnOneRectangleAreReportedOnce) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const Value u = ref_union(AreaRef(0, 0, 1, 1), AreaRef(0, 0, 1, 1), arena_, ctx).with_ref_dynamic();
  auto r = deref_cells(u, false, arena_, default_registry(), ctx, ReadCount::kCounted);
  ASSERT_TRUE(r);
  EXPECT_EQ(r.value().cells.size(), 8U);
  EXPECT_EQ(notes.size(), 1U);
}

TEST_F(DerefTest, SpanReportsOneRectanglePerSheet) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const Value span = make_span3d_ref("Sheet1", "Sheet3", Corner(0, 0), Corner(0, 0), RefOrigin::kSpelled, arena_, Ctx())
                         .with_ref_dynamic();
  auto r = deref_cells(span, true, arena_, default_registry(), ctx, ReadCount::kCounted);
  ASSERT_TRUE(r);
  EXPECT_EQ(notes.size(), 3U);
}

// ---------------------------------------------------------------------------
// The walker: references as values, and a `Ref` read in value mode
// ---------------------------------------------------------------------------

class WalkerRefTest : public DerefTest {
 protected:
  const parser::AstNode& Parse(const char* source) {
    parser::Parser p(source, parse_arena_);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << source;
    return *root;
  }

  Value AsRef(const char* source) { return eval_node_ref(Parse(source), arena_, default_registry(), Ctx()); }

  Shaped ValueMode(const parser::AstNode& node) { return eval_node_shaped(node, arena_, default_registry(), Ctx()); }
};

TEST_F(WalkerRefTest, TokensBecomeReferencesThatReadAsTheEvaluatorReads) {
  struct Case {
    const char* source;
    RefForm form;
    bool compare;  // a whole axis is compared by its form only
  };
  const Case cases[] = {
      {"=A1", RefForm::kArea, true},           {"=B2:C3", RefForm::kArea, true},
      {"=Sheet2!A1:B2", RefForm::kArea, true}, {"=B:B", RefForm::kArea, false},
      {"=2:2", RefForm::kArea, false},         {"=Sheet2:Sheet3!A1:B2", RefForm::kSpan3D, false},
  };
  for (const Case& c : cases) {
    const Value ref = AsRef(c.source);
    ASSERT_TRUE(ref.is_ref()) << c.source << ": " << ref.debug_to_string();
    EXPECT_EQ(ref.ref_form(), c.form) << c.source;
    EXPECT_FALSE(ref.ref_is_dynamic()) << c.source;
    if (c.compare) {
      ExpectSame(densify(deref_shaped(ref, arena_, default_registry(), Ctx(), ReadCount::kCounted), arena_),
                 Eval(c.source), c.source);
    }
  }
}

TEST_F(WalkerRefTest, QualifierSetsTheOrigin) {
  EXPECT_EQ(static_cast<RefOrigin>(AsRef("=A1:B2").as_ref().areas[0].origin), RefOrigin::kImplicit);
  EXPECT_EQ(static_cast<RefOrigin>(AsRef("=Sheet2!A1:B2").as_ref().areas[0].origin), RefOrigin::kSpelled);
}

TEST_F(WalkerRefTest, BadQualifierIsTheEvaluatorsError) {
  ExpectError(AsRef("=Nope!A1"), ErrorCode::Ref, "unknown sheet");
}

TEST_F(WalkerRefTest, OtherNodesAreTheirValues) {
  ExpectSame(AsRef("=1+2"), Value::number(3.0), "operator");
  ExpectSame(AsRef("=SUM(A1:B2)"), Eval("=SUM(A1:B2)"), "call returning a value");
  ExpectSame(AsRef("=A1:B2+0"), Eval("=A1:B2+0"), "array");
  ExpectSame(AsRef("=\"t\""), Value::text("t"), "text literal");
}

TEST_F(WalkerRefTest, LiteralReferenceIsDereferencedInValueMode) {
  const parser::AstNode* area = parser::make_literal(parse_arena_, AreaRef(0, 0, 1, 1));
  ASSERT_NE(area, nullptr);
  ExpectSame(densify(ValueMode(*area), arena_), Eval("=A1:B2"), "rectangle");
  const Value kept = eval_node_ref(*area, arena_, default_registry(), Ctx());
  ASSERT_TRUE(kept.is_ref());
  EXPECT_EQ(kept.ref_form(), RefForm::kArea);

  const parser::AstNode* cell = parser::make_literal(parse_arena_, AreaRef(1, 1, 1, 1));
  ExpectSame(ValueMode(*cell).value, Value::number(CellValue(0, 1, 1)), "one cell");
}

TEST_F(WalkerRefTest, LiteralGridAndUnionFollowTheDefaultRule) {
  std::vector<RefArea> elements;
  const parser::AstNode* grid = parser::make_literal(parse_arena_, MixedGrid(&elements));
  const Value g = densify(ValueMode(*grid), arena_);
  ASSERT_TRUE(g.is_array()) << g.debug_to_string();
  ASSERT_EQ(g.as_array_rows(), 2U);
  ASSERT_EQ(g.as_array_cols(), 2U);
  ExpectError(g.as_array_cells()[0], ErrorCode::Value, "one-cell element");
  ExpectError(g.as_array_cells()[1], ErrorCode::Value, "multi-cell element");
  ExpectError(g.as_array_cells()[2], ErrorCode::Ref, "error element");
  ExpectError(g.as_array_cells()[3], ErrorCode::Value, "one-cell element");

  const RefArea areas[] = {Area(0, 0, 0, 0), Area(2, 2, 2, 2)};
  const parser::AstNode* uni = parser::make_literal(parse_arena_, make_union_ref(arena_, areas, 2));
  ExpectError(ValueMode(*uni).value, ErrorCode::Value, "union");
}

TEST_F(WalkerRefTest, DereferencedLiteralCountsItsReads) {
  std::vector<Note> notes;
  const parser::AstNode* dyn = parser::make_literal(parse_arena_, AreaRef(0, 0, 1, 1).with_ref_dynamic());
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  (void)eval_node_shaped(*dyn, arena_, default_registry(), ctx);
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].rect.row_last, 1U);
  notes.clear();
  (void)eval_node_ref(*dyn, arena_, default_registry(), ctx);
  EXPECT_TRUE(notes.empty());
}

// OFFSET and INDIRECT build their reference: a `kDerived` area marked dynamic.
class BuiltRefTest : public WalkerRefTest {
 protected:
  void ExpectBuilt(const char* source, std::uint32_t r1, std::uint32_t c1, std::uint32_t r2, std::uint32_t c2,
                   std::uint16_t sheet = kHome) {
    const Value ref = AsRef(source);
    ASSERT_TRUE(ref.is_ref()) << source << ": " << ref.debug_to_string();
    EXPECT_EQ(ref.ref_form(), RefForm::kArea) << source;
    EXPECT_TRUE(ref.ref_is_dynamic()) << source;
    const RefArea& a = ref.as_ref().areas[0];
    EXPECT_EQ(static_cast<RefOrigin>(a.origin), RefOrigin::kDerived) << source;
    EXPECT_EQ(a.sheet_first, sheet) << source;
    EXPECT_EQ(a.row_first, r1) << source;
    EXPECT_EQ(a.col_first, c1) << source;
    EXPECT_EQ(a.row_last, r2) << source;
    EXPECT_EQ(a.col_last, c2) << source;
  }
};

TEST_F(BuiltRefTest, OffsetAndIndirectReturnDynamicReferences) {
  ExpectBuilt("=OFFSET(A1,1,1,2,2)", 1, 1, 2, 2);
  ExpectBuilt("=OFFSET(B2:C3,-1,-1)", 0, 0, 1, 1);
  ExpectBuilt("=OFFSET(Sheet2!A1,0,0)", 0, 0, 0, 0, 1);
  ExpectBuilt("=OFFSET(OFFSET(A1,1,0),1,0)", 2, 0, 2, 0);
  ExpectBuilt("=INDIRECT(\"B2:C3\")", 1, 1, 2, 2);
  ExpectBuilt("=INDIRECT(\"Sheet3!C4\")", 3, 2, 3, 2, 2);
  ExpectBuilt("=INDIRECT(\"R2C2\",FALSE)", 1, 1, 1, 1);
}

TEST_F(BuiltRefTest, WholeAxisResultsKeepTheAxisMark) {
  const Value col = AsRef("=INDIRECT(\"B:B\")");
  ASSERT_TRUE(col.is_ref());
  EXPECT_EQ(col.as_ref().areas[0].whole_col, 1U);
  const Value row = AsRef("=INDIRECT(\"2:3\")");
  ASSERT_TRUE(row.is_ref());
  EXPECT_EQ(row.as_ref().areas[0].whole_row, 1U);
  const Value shifted = AsRef("=OFFSET(A:A,0,1)");
  ASSERT_TRUE(shifted.is_ref());
  EXPECT_EQ(shifted.as_ref().areas[0].whole_col, 1U);
  EXPECT_EQ(shifted.as_ref().areas[0].col_first, 1U);
}

TEST_F(BuiltRefTest, FailuresAreErrors) {
  ExpectError(AsRef("=INDIRECT(\"Nope!A1\")"), ErrorCode::Ref, "unknown sheet");
  ExpectError(AsRef("=INDIRECT(\"\")"), ErrorCode::Ref, "empty text");
  ExpectError(AsRef("=OFFSET(A1,-1,0)"), ErrorCode::Ref, "off the grid");
  ExpectError(AsRef("=OFFSET(A1,0,0,0)"), ErrorCode::Ref, "zero height");
  ExpectError(AsRef("=OFFSET(A1,1/0,0)"), ErrorCode::Div0, "argument error");
}

TEST_F(BuiltRefTest, ValueModeReadsTheReference) {
  ExpectSame(Eval("=OFFSET(A1,1,1,2,2)"), Eval("=B2:C3"), "rectangle");
  ExpectSame(Eval("=OFFSET(A1,1,1)"), Eval("=B2"), "one cell");
  ExpectSame(Eval("=INDIRECT(\"Sheet2!A1:B2\")"), Eval("=Sheet2!A1:B2"), "qualified rectangle");
  ExpectSame(Eval("=INDIRECT(\"C3\")"), Eval("=C3"), "one cell by text");
  ExpectSame(Eval("=SUM(OFFSET(A1,0,0,2,2))"), Eval("=SUM(A1:B2)"), "range argument");
}

TEST_F(BuiltRefTest, TheReadRecordsTheRectangleAndTheProducerDoesNot) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const parser::AstNode& offset = Parse("=OFFSET(A1,1,1,2,2)");
  (void)eval_node_ref(offset, arena_, default_registry(), ctx);
  EXPECT_TRUE(notes.empty());
  (void)eval_node_shaped(offset, arena_, default_registry(), ctx);
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].rect.row_first, 1U);
  EXPECT_EQ(notes[0].rect.row_last, 2U);
  EXPECT_EQ(notes[0].rect.col_first, 1U);
  EXPECT_EQ(notes[0].rect.col_last, 2U);
}

TEST_F(BuiltRefTest, TheAreaReaderRecordsOnTheCallersContext) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const parser::AstNode& indirect = Parse("=INDIRECT(\"Sheet2!B2:C3\")");
  std::string_view sheet;
  RefArea area{};
  Value err = Value::blank();
  ASSERT_TRUE(eval_reference_area(indirect, arena_, default_registry(), ctx, &sheet, &area, &err));
  EXPECT_EQ(sheet, "Sheet2");
  EXPECT_EQ(area.row_first, 1U);
  EXPECT_EQ(area.col_first, 1U);
  EXPECT_EQ(area.row_last, 2U);
  EXPECT_EQ(area.col_last, 2U);
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].sheet, "Sheet2");

  // A caller reading only the position strips the callback and records nothing.
  notes.clear();
  ASSERT_TRUE(eval_reference_area(indirect, arena_, default_registry(), ctx.without_dynamic_read_callback(), &sheet,
                                  &area, &err));
  EXPECT_TRUE(notes.empty());

  ASSERT_FALSE(
      eval_reference_area(Parse("=INDIRECT(\"Nope!A1\")"), arena_, default_registry(), ctx, &sheet, &area, &err));
  EXPECT_EQ(err.as_error(), ErrorCode::Ref);
}

// IF / CHOOSE / IFS / SWITCH with a scalar selector return the selected argument as it is.
class SelectedRefTest : public WalkerRefTest {
 protected:
  void ExpectSelected(const char* source, std::uint32_t r1, std::uint32_t c1, std::uint32_t r2, std::uint32_t c2,
                      std::uint16_t sheet = kHome, bool dynamic = false) {
    const Value ref = AsRef(source);
    ASSERT_TRUE(ref.is_ref()) << source << ": " << ref.debug_to_string();
    EXPECT_EQ(ref.ref_form(), RefForm::kArea) << source;
    EXPECT_EQ(ref.ref_is_dynamic(), dynamic) << source;
    const RefArea& a = ref.as_ref().areas[0];
    EXPECT_EQ(a.sheet_first, sheet) << source;
    EXPECT_EQ(a.row_first, r1) << source;
    EXPECT_EQ(a.col_first, c1) << source;
    EXPECT_EQ(a.row_last, r2) << source;
    EXPECT_EQ(a.col_last, c2) << source;
  }
};

TEST_F(SelectedRefTest, AScalarSelectorReturnsTheSelectedReference) {
  ExpectSelected("=IF(TRUE,B2:C3,A1)", 1, 1, 2, 2);
  ExpectSelected("=IF(FALSE,A1,OFFSET(A1,1,1,2,2))", 1, 1, 2, 2, kHome, /*dynamic=*/true);
  ExpectSelected("=CHOOSE(2,A1,Sheet2!B2)", 1, 1, 1, 1, 1);
  ExpectSelected("=IFS(FALSE,A1,TRUE,C3)", 2, 2, 2, 2);
  ExpectSelected("=SWITCH(2,1,A1,2,B2:B3)", 1, 1, 2, 1);
  ExpectSelected("=SWITCH(9,1,A1,D4)", 3, 3, 3, 3);
  ExpectSelected("=IF(TRUE,IF(FALSE,A1,INDIRECT(\"C3\")))", 2, 2, 2, 2, kHome, /*dynamic=*/true);
}

TEST_F(SelectedRefTest, OtherSelectionsAreValues) {
  const Value number = AsRef("=IF(TRUE,5)");
  ASSERT_TRUE(number.is_number());
  EXPECT_EQ(number.as_number(), 5.0);
  const Value missing_else = AsRef("=IF(FALSE,A1)");
  ASSERT_TRUE(missing_else.is_boolean());
  EXPECT_FALSE(missing_else.as_boolean());
  EXPECT_TRUE(AsRef("=IF({TRUE,FALSE},A1,B1)").is_array());
  EXPECT_TRUE(AsRef("=CHOOSE({1,2},A1,B1)").is_array());
  ExpectError(AsRef("=IFS(FALSE,A1)"), ErrorCode::NA, "no condition holds");
  ExpectError(AsRef("=CHOOSE(3,A1,B1)"), ErrorCode::Value, "index out of range");
}

TEST_F(SelectedRefTest, ThreeDimensionalArmsKeepTheirErrors) {
  EXPECT_EQ(AsRef("=IF(TRUE,Sheet2:Sheet3!A1)").ref_form(), RefForm::kSpan3D) << "IF passes a 3-D arm through";
  EXPECT_EQ(AsRef("=CHOOSE(1,Sheet2:Sheet3!A1)").ref_form(), RefForm::kSpan3D) << "CHOOSE passes a 3-D arm through";
  ExpectError(AsRef("=IFS(TRUE,Sheet2:Sheet3!A1)"), ErrorCode::Value, "IFS over a 3-D arm");
  ExpectError(AsRef("=SWITCH(1,1,Sheet2:Sheet3!A1)"), ErrorCode::Value, "SWITCH over a 3-D arm");
  ExpectError(Eval("=SWITCH(1,1,(Sheet2:Sheet3!A1))"), ErrorCode::Name, "grouped 3-D arm");
  ExpectError(AsRef("=(Sheet2:Sheet3!A1)"), ErrorCode::Name, "grouped 3-D span");
}

// A 3-D reference selected by IF or CHOOSE reaches its consumer as that reference; one selected by IFS or
// SWITCH is the error value #VALUE!. Values are Excel's (Mac Excel 365, ja-JP).
class SelectedThreeDArmTest : public ::testing::Test {
 protected:
  SelectedThreeDArmTest() : wb_(Workbook::create()) {
    wb_.add_sheet("Sa");
    wb_.add_sheet("Sb");
    wb_.add_sheet("Sc");
    wb_.sheet(1).set_cell_value(0, 0, Value::number(3));
    wb_.sheet(2).set_cell_value(0, 0, Value::number(4));
    wb_.sheet(3).set_cell_value(0, 0, Value::number(5));
    wb_.sheet(1).set_cell_value(1, 1, Value::number(10));
    wb_.sheet(2).set_cell_value(1, 1, Value::number(20));
  }

  Value Eval(const char* source) {
    parser::Parser p(source, parse_arena_);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << source;
    if (root == nullptr) {
      return Value::error(ErrorCode::Name);
    }
    return evaluate(*root, arena_, default_registry(), test::workbook_context(wb_, wb_.sheet(0), state_));
  }

  void ExpectCases(const std::vector<std::pair<const char*, Value>>& cases) {
    for (const auto& [source, want] : cases) {
      const Value got = Eval(source);
      EXPECT_TRUE(got.kind() == want.kind() && got.debug_to_string() == want.debug_to_string())
          << source << ": got " << got.debug_to_string() << ", want " << want.debug_to_string();
    }
  }

  Workbook wb_;
  EvalState state_;
  Arena arena_;
  Arena parse_arena_;
};

TEST_F(SelectedThreeDArmTest, IfAndChooseHandTheReferenceToTheirConsumer) {
  const Value value_error = Value::error(ErrorCode::Value);
  ExpectCases({
      {"=IF(TRUE,Sa:Sb!A1)", value_error},
      {"=CHOOSE(1,Sa:Sb!A1)", value_error},
      {"=CHOOSE(2,0,Sa:Sb!A1)", value_error},
      {"=SUM(IF(TRUE,Sa:Sb!A1))", Value::number(7)},
      {"=SUM(CHOOSE(1,Sa:Sb!A1))", Value::number(7)},
      {"=SUM(IF(FALSE,0,Sa:Sb!A1))", Value::number(7)},
      {"=SUM(IF(TRUE,IF(TRUE,Sa:Sb!A1)))", Value::number(7)},
      {"=SUM(IF(TRUE,CHOOSE(1,Sa:Sb!A1)))", Value::number(7)},
      {"=SUM(CHOOSE(2,0,Sa:Sb!A1))", Value::number(7)},
      {"=SUM(IF(TRUE,Sa:Sc!A1))", Value::number(12)},
      {"=SUM(IF(TRUE,Sa:Sb!A1:B2))", Value::number(37)},
      {"=COUNT(IF(TRUE,Sa:Sb!A1))", Value::number(2)},
      {"=AVERAGE(CHOOSE(1,Sa:Sb!A1))", Value::number(3.5)},
      {"=COUNTA(IF(TRUE,Sa:Sb!A1))", Value::number(2)},
      {"=SUMPRODUCT(IF(TRUE,Sa:Sb!A1))", value_error},
      {"=ROWS(IF(TRUE,Sa:Sb!A1))", value_error},
      {"=COLUMNS(CHOOSE(1,Sa:Sb!A1))", value_error},
      {"=INDEX(IF(TRUE,Sa:Sb!A1),1)", value_error},
      {"=ISREF(IF(TRUE,Sa:Sb!A1))", Value::boolean(false)},
      {"=ISERROR(CHOOSE(1,Sa:Sb!A1))", Value::boolean(true)},
      {"=ERROR.TYPE(IF(TRUE,Sa:Sb!A1))", Value::number(3)},
      {"=TYPE(IF(TRUE,Sa:Sb!A1))", Value::number(16)},
      {"=TYPE(CHOOSE(1,Sa:Sb!A1))", Value::number(16)},
      {"=LET(x,IF(TRUE,Sa:Sb!A1),SUM(x))", Value::number(7)},
      {"=LAMBDA(r,SUM(r))(CHOOSE(1,Sa:Sb!A1))", Value::number(7)},
      {"=IF(TRUE,(Sa:Sb!A1))", Value::error(ErrorCode::Name)},
  });
}

TEST_F(SelectedThreeDArmTest, IfsAndSwitchGiveTheErrorValue) {
  const Value value_error = Value::error(ErrorCode::Value);
  ExpectCases({
      {"=IFS(TRUE,Sa:Sb!A1)", value_error},
      {"=SWITCH(1,1,Sa:Sb!A1)", value_error},
      {"=SWITCH(2,1,0,Sa:Sb!A1)", value_error},
      {"=SUM(IFS(TRUE,Sa:Sb!A1))", value_error},
      {"=SUM(SWITCH(1,1,Sa:Sb!A1))", value_error},
      {"=SUM(SWITCH(2,1,0,Sa:Sb!A1))", value_error},
      {"=SUM(IFS(FALSE,0,TRUE,Sa:Sb!A1))", value_error},
      {"=SUM(SWITCH(3,1,0,2,0,3,Sa:Sb!A1))", value_error},
      {"=SUM(IFS(TRUE,Sa:Sb!A1:B2))", value_error},
      {"=COUNT(IFS(TRUE,Sa:Sb!A1))", Value::number(0)},
      {"=COUNTA(IFS(TRUE,Sa:Sb!A1))", Value::number(1)},
      {"=ISERROR(SWITCH(1,1,Sa:Sb!A1))", Value::boolean(true)},
      {"=ISREF(SWITCH(1,1,Sa:Sb!A1))", Value::boolean(false)},
      {"=TYPE(IFS(TRUE,Sa:Sb!A1))", Value::number(16)},
      {"=TYPE(SWITCH(1,1,Sa:Sb!A1))", Value::number(16)},
      {"=TYPE(SWITCH(2,1,0,Sa:Sb!A1))", Value::number(16)},
      {"=IFS(TRUE,(Sa:Sb!A1))", Value::error(ErrorCode::Name)},
  });
}

TEST_F(SelectedThreeDArmTest, CellwiseIfsAndSwitchGiveTheErrorValue) {
  const Value value_error = Value::error(ErrorCode::Value);
  ExpectCases({
      {"=INDEX(IF({TRUE,FALSE},Sa:Sb!A1,0),1)", value_error},
      {"=INDEX(IFS({TRUE,FALSE},Sa:Sb!A1,TRUE,0),1)", value_error},
      {"=INDEX(IFS({FALSE,TRUE},0,TRUE,Sa:Sb!A1),1)", value_error},
      {"=INDEX(SWITCH({1,2},1,Sa:Sb!A1,0),1)", value_error},
      {"=INDEX(SWITCH({1,2},2,0,Sa:Sb!A1),1)", value_error},
      {"=INDEX(SWITCH(1,{1,2},Sa:Sb!A1,0),1)", value_error},
  });
}

TEST_F(SelectedThreeDArmTest, TheReferenceItselfReadsAsBefore) {
  const Value ref_error = Value::error(ErrorCode::Ref);
  const Value value_error = Value::error(ErrorCode::Value);
  ExpectCases({
      {"=Sa:Sb!A1", ref_error},
      {"=Sa:Sb!A1:B2", ref_error},
      {"=-Sa:Sb!A1", ref_error},
      {"=ABS(Sa:Sb!A1)", ref_error},
      {"=SUMPRODUCT(Sa:Sb!A1)", ref_error},
      {"=SUM(Sa:Sb!A1)", Value::number(7)},
      {"=SUM(Sa:Sb!A1:B2)", Value::number(37)},
      {"=SUM(Sa:Sc!A1)", Value::number(12)},
      {"=TYPE(Sa:Sb!A1)", Value::number(16)},
      {"=COUNT(Sa:Sb!A1)", Value::number(2)},
      {"=AVERAGE(Sa:Sb!A1)", Value::number(3.5)},
      {"=COUNTA(Sa:Sb!A1)", Value::number(2)},
      {"=ROWS(Sa:Sb!A1)", value_error},
      {"=COLUMNS(Sa:Sb!A1)", value_error},
      {"=INDEX(Sa:Sb!A1,1)", value_error},
      {"=ISREF(Sa:Sb!A1)", Value::boolean(false)},
      {"=ISERROR(Sa:Sb!A1)", Value::boolean(true)},
      {"=LET(x,Sa:Sb!A1,SUM(x))", Value::number(7)},
      {"=LAMBDA(r,SUM(r))(Sa:Sb!A1)", Value::number(7)},
  });
}

TEST_F(SelectedRefTest, ValueModeReadsTheSelectedReference) {
  ExpectSame(Eval("=IF(TRUE,B2:C3)"), Eval("=B2:C3"), "IF rectangle");
  ExpectSame(Eval("=CHOOSE(1,C3)"), Eval("=C3"), "CHOOSE one cell");
  ExpectSame(Eval("=SUM(IFS(TRUE,A1:B2))"), Eval("=SUM(A1:B2)"), "IFS range argument");
  ExpectSame(Eval("=SWITCH(1,1,Sheet2!A1:B2)"), Eval("=Sheet2!A1:B2"), "SWITCH qualified rectangle");
}

TEST_F(SelectedRefTest, ASelectedDynamicReferenceIsRecordedByItsRead) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const parser::AstNode& node = Parse("=IF(TRUE,OFFSET(A1,1,1,2,2))");
  (void)eval_node_ref(node, arena_, default_registry(), ctx);
  EXPECT_TRUE(notes.empty());
  (void)eval_node_shaped(node, arena_, default_registry(), ctx);
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].rect.row_first, 1U);
  EXPECT_EQ(notes[0].rect.col_last, 2U);
}

// INDEX over a reference with scalar indices returns the picked part as a reference.
TEST_F(SelectedRefTest, IndexPicksAReference) {
  ExpectSelected("=INDEX(A1:C3,2,3)", 1, 2, 1, 2);
  ExpectSelected("=INDEX(A1:C3,2,0)", 1, 0, 1, 2);
  ExpectSelected("=INDEX(A1:C3,0,2)", 0, 1, 2, 1);
  ExpectSelected("=INDEX(A1:C3,0,0)", 0, 0, 2, 2);
  ExpectSelected("=INDEX(B2:B9,3)", 3, 1, 3, 1);
  ExpectSelected("=INDEX(B2:E2,3)", 1, 3, 1, 3);
  ExpectSelected("=INDEX(Sheet2!A1:B4,4,2)", 3, 1, 3, 1, 1);
  ExpectSelected("=INDEX((A1:B2,C3:D4),2,1,2)", 3, 2, 3, 2);
  ExpectSelected("=INDEX(INDEX(A1:C3,0,2),3)", 2, 1, 2, 1);
  ExpectSelected("=INDEX(IF(TRUE,B2:C3),1,2)", 1, 2, 1, 2);
  ExpectSelected("=INDEX(OFFSET(A1,1,1,3,3),2,2)", 2, 2, 2, 2, kHome, /*dynamic=*/true);
  const Value col = AsRef("=INDEX(A:B,0,2)");
  ASSERT_TRUE(col.is_ref());
  EXPECT_EQ(col.as_ref().areas[0].whole_col, 1U);
  EXPECT_EQ(col.as_ref().areas[0].col_first, 1U);
  const Value cell = AsRef("=INDEX(A:A,5)");
  ASSERT_TRUE(cell.is_ref());
  EXPECT_EQ(cell.as_ref().areas[0].whole_col, 0U);
  EXPECT_EQ(cell.as_ref().areas[0].row_first, 4U);
}

TEST_F(SelectedRefTest, IndexOverValuesOrArrayIndicesGivesValues) {
  EXPECT_TRUE(AsRef("=INDEX({1,2;3,4},2,1)").is_number());
  EXPECT_TRUE(AsRef("=INDEX(A1:C3,{1;2},1)").is_array());
  EXPECT_TRUE(AsRef("=INDEX(IF(TRUE,{5,6}),2)").is_number());
  ExpectError(AsRef("=INDEX(A1:C3,4,1)"), ErrorCode::Ref, "row past the end");
  ExpectError(AsRef("=INDEX(A1:C3,2)"), ErrorCode::Ref, "2-D reference with a row alone");
  ExpectError(AsRef("=INDEX(OFFSET(A1,-1,0),1)"), ErrorCode::Ref, "source error");
}

TEST_F(SelectedRefTest, ValueModeReadsTheIndexedReference) {
  ExpectSame(Eval("=INDEX(A1:C3,2,3)"), Eval("=C2"), "cell");
  ExpectSame(Eval("=INDEX(A1:C3,0,2)"), Eval("=B1:B3"), "column");
  ExpectSame(Eval("=SUM(INDEX(A1:C3,2,0))"), Eval("=SUM(A2:C2)"), "row in an aggregate");
  ExpectSame(Eval("=INDEX(OFFSET(A1,0,0,3,3),{1;2},2)"), Eval("=B1:B2"), "array indices over a built reference");
  ExpectSame(Eval("=INDEX(IF(TRUE,{5,6}),2)"), Eval("=6"), "value source");
}

// XLOOKUP over a written return_array returns the matched slice as a reference; a scalar
// lookup's fallback is returned as it is.
TEST_F(SelectedRefTest, XlookupReturnsTheMatchedSlice) {
  // A3 holds 31 and B1 holds 12.
  ExpectSelected("=XLOOKUP(31,A1:A5,B1:C5)", 2, 1, 2, 2);
  ExpectSelected("=XLOOKUP(12,A1:C1,A3:C4)", 2, 1, 3, 1);
  ExpectSelected("=XLOOKUP(-1,A1:A5,B1:B5,D4)", 3, 3, 3, 3);
  ExpectSelected("=XLOOKUP(-1,A1:A5,B1:B5,OFFSET(A1,1,1))", 1, 1, 1, 1, kHome, /*dynamic=*/true);
  ExpectSelected("=INDEX(XLOOKUP(31,A1:A5,B1:C5),2)", 2, 2, 2, 2);
}

TEST_F(SelectedRefTest, XlookupOverValuesOrArrayLookupsGivesValues) {
  EXPECT_TRUE(AsRef("=XLOOKUP(2,{1;2},{5;6})").is_number());
  EXPECT_TRUE(AsRef("=XLOOKUP(-1,A1:A5,B1:B5,7)").is_number());
  EXPECT_TRUE(AsRef("=XLOOKUP({1;2},A1:A5,B1:B5)").is_array());
  ExpectError(AsRef("=XLOOKUP(-1,A1:A5,B1:B5)"), ErrorCode::NA, "a miss with no fallback");
}

TEST_F(SelectedRefTest, ValueModeReadsTheMatchedSlice) {
  ExpectSame(Eval("=XLOOKUP(31,A1:A5,B1:C5)"), Eval("=B3:C3"), "matched row");
  ExpectSame(Eval("=XLOOKUP(-1,A1:A5,B1:B5,D4)"), Eval("=D4"), "fallback reference");
}

// TAKE / DROP over a bounded reference and TRIMRANGE over a reference return the kept rectangle.
TEST_F(SelectedRefTest, TakeDropAndTrimReturnTheKeptRectangle) {
  ExpectSelected("=TAKE(A1:C5,2)", 0, 0, 1, 2);
  ExpectSelected("=TAKE(A1:C5,-1,-2)", 4, 1, 4, 2);
  ExpectSelected("=DROP(A1:C5,3,1)", 3, 1, 4, 2);
  ExpectSelected("=DROP(Sheet2!A1:B4,-1)", 0, 0, 2, 1, 1);
  ExpectSelected("=TAKE(OFFSET(A1,0,0,4,4),1,1)", 0, 0, 0, 0, kHome, /*dynamic=*/true);
  ExpectSelected("=INDEX(DROP(A1:C5,1),1,1)", 1, 0, 1, 0);
  // Row 5 and column E hold values but E5 is empty, so A1:E5 trims to itself and D4:F9 to D4:E5.
  ExpectSelected("=TRIMRANGE(A1:E5)", 0, 0, 4, 4);
  ExpectSelected("=TRIMRANGE(D4:F9)", 3, 3, 4, 4);
}

TEST_F(SelectedRefTest, TakeDropOverValuesGiveValues) {
  EXPECT_TRUE(AsRef("=TAKE({1,2;3,4},1)").is_array());
  EXPECT_TRUE(AsRef("=DROP(IF(TRUE,{1,2;3,4}),1)").is_array());
  ExpectError(AsRef("=TAKE(A1:C5,0)"), ErrorCode::Calc, "zero rows");
  ExpectError(AsRef("=DROP(A1:C5,5)"), ErrorCode::Calc, "every row dropped");
  ExpectError(AsRef("=TAKE(OFFSET(A1,-1,0),1)"), ErrorCode::Ref, "source error");
}

TEST_F(SelectedRefTest, ValueModeReadsTheKeptRectangle) {
  ExpectSame(Eval("=TAKE(A1:C5,2)"), Eval("=A1:C2"), "taken rows");
  ExpectSame(Eval("=DROP(A1:C5,3,1)"), Eval("=B4:C5"), "dropped rows and column");
  ExpectSame(Eval("=TAKE(A1:C5,1,1)"), Eval("=A1"), "one cell");
  ExpectSame(Eval("=SUM(DROP(A1:C5,4))"), Eval("=SUM(A5:C5)"), "aggregate");
  ExpectSame(Eval("=TRIMRANGE(D4:F9)"), Eval("=D4:E5"), "trimmed");
}

// TAKE / DROP over a whole column name the kept rows of the whole column, as a reference argument and as
// values: TAKE(A:A,-1) is A1048576, which reads 0 (Excel-measured).
TEST_F(SelectedRefTest, WholeAxisTakeAndDropKnownReads) {
  struct Case {
    const char* source;
    double value;
  };
  const Case cases[] = {
      {"=ROWS(OFFSET(DROP(A:A,1),0,0))", 1048575.0},
      {"=ROWS(OFFSET(TAKE(A:A,-1),0,0))", 1.0},
      {"=ROW(INDEX(DROP(A:A,1),1))", 2.0},
      {"=ROW(INDEX(TAKE(A:A,-1),1))", 1048576.0},
      {"=ROWS(A1:TAKE(A:A,-1))", 1048576.0},
      {"=ROWS(DROP(A:A,1):B2)", 1048575.0},
      {"=ROWS(TAKE(A:A,-2))", 2.0},
      {"=ROWS(DROP(A:A,1))", 1048575.0},
      {"=SUM(DROP(A:A,1))", 144.0},
      {"=TAKE(A:A,-1)", 0.0},
  };
  for (const Case& c : cases) {
    const Value v = Eval(c.source);
    ASSERT_TRUE(v.is_number()) << c.source << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.value) << c.source;
  }
}

// A LAMBDA call returns its body's result as it is.
TEST_F(SelectedRefTest, LambdaCallsReturnTheBodysReference) {
  ExpectSelected("=LAMBDA(x,B2:C3)(1)", 1, 1, 2, 2);
  ExpectSelected("=LAMBDA(x,OFFSET(A1,x,0))(2)", 2, 0, 2, 0, kHome, /*dynamic=*/true);
  ExpectSame(Eval("=LET(f,LAMBDA(r,INDEX(A1:C3,r,1)),f(2))"), Eval("=A2"), "named LAMBDA call");
  EXPECT_TRUE(AsRef("=LAMBDA(x,x+1)(1)").is_number());
  ExpectSame(Eval("=LAMBDA(x,B2:C3)(1)"), Eval("=B2:C3"), "value mode");
  ExpectSame(Eval("=SUM(LAMBDA(n,TAKE(A1:C5,n))(2))"), Eval("=SUM(A1:C2)"), "aggregate");
}

TEST_F(SelectedRefTest, TrimmedOneCellIsAReferenceToThatCell) {
  const Value type = Eval("=TYPE(TRIMRANGE(D4:F9))");
  ASSERT_TRUE(type.is_number()) << type.debug_to_string();
  EXPECT_EQ(type.as_number(), 64.0);
  const Value one = Eval("=TYPE(TRIMRANGE(E4:E9))");
  ASSERT_TRUE(one.is_number()) << one.debug_to_string();
  EXPECT_EQ(one.as_number(), 1.0);
}

TEST_F(SelectedRefTest, WholeAxisTakeAndDropReturnReferences) {
  ExpectSelected("=TAKE(A:A,-1)", 1048575, 0, 1048575, 0);
  ExpectSelected("=TAKE(A:A,3)", 0, 0, 2, 0);
  ExpectSelected("=DROP(A:A,1)", 1, 0, 1048575, 0);
  ExpectSelected("=DROP(1:1,0,2)", 0, 2, 0, 16383);
  const Value whole = AsRef("=TAKE(A:B,,1)");
  ASSERT_TRUE(whole.is_ref());
  EXPECT_EQ(whole.as_ref().areas[0].whole_col, 1U);
}

// A rectangle running to the grid's last row reads as a whole column does: its populated head, then blanks.
TEST_F(SelectedRefTest, EdgeReachingRectanglesReadTheirPopulatedHead) {
  const Shaped dropped = ValueMode(Parse("=DROP(A:A,1)"));
  ASSERT_NE(dropped.tail_array, nullptr) << dropped.value.debug_to_string();
  EXPECT_EQ(dropped.tail_array->rows, 1048575U);
  ExpectSame(Eval("=SUM(DROP(A:A,2))"), Eval("=SUM(A3:A5)"), "aggregate over the head");
  ExpectSame(Eval("=COUNT(DROP(B:B,1))"), Eval("=COUNT(B2:B5)"), "count over the head");
  ExpectSame(Eval("=ROWS(DROP(A:A,1))"), Eval("=1048575"), "declared height");
  ExpectSame(Eval("=INDEX(DROP(A:A,1),2)"), Eval("=A3"), "pick inside the head");
  ExpectSame(Eval("=INDEX(DROP(A:A,1),100)"), Eval("=A101"), "pick past the head");
}

// The reference operators over operands that are references build the operator's `Ref`.
TEST_F(SelectedRefTest, ReferenceOperatorsOverReferencesAreReferences) {
  ExpectSelected("=IF(TRUE,A1:B2 B1:C3)", 0, 1, 1, 1);
  ExpectSelected("=IF(TRUE,A1:B2:C3)", 0, 0, 2, 2);
  ExpectSelected("=IF(TRUE,A1:OFFSET(A1,2,2))", 0, 0, 2, 2, kHome, /*dynamic=*/true);
  ExpectSelected("=INDEX(A1:INDEX(A1:E5,3,3),2,2)", 1, 1, 1, 1);
  const Value united = AsRef("=CHOOSE(1,(A1,C3))");
  ASSERT_TRUE(united.is_ref()) << united.debug_to_string();
  EXPECT_EQ(united.ref_form(), RefForm::kUnion);
  ExpectError(AsRef("=IF(TRUE,A1:B2 D4:E5)"), ErrorCode::Null, "disjoint intersection");
  ExpectSame(Eval("=SUM(IF(TRUE,A1:B2 B1:C3))"), Eval("=SUM(B1:B2)"), "value mode of an intersection");
  ExpectSame(Eval("=IF(TRUE,(A1,C3))"), Eval("=(A1,C3)"), "a union read as a value");
}

// A range argument that is a call returning a reference takes the reference's cells, under the range filters.
TEST_F(SelectedRefTest, RangeArgumentsReadReferenceCallsAsTheirCells) {
  ExpectSame(Eval("=SUM(INDEX(A1:E1,4),1)"), Eval("=SUM(D1,1)"), "text in a picked cell is skipped");
  ExpectSame(Eval("=SUM(TAKE(A1:D1,1))"), Eval("=SUM(A1:D1)"), "taken rectangle");
  ExpectSame(Eval("=SUM(XLOOKUP(11,A1:A5,D1:D5),1)"), Eval("=SUM(D1,1)"), "looked-up cell");
  ExpectSame(Eval("=COUNTIF(INDEX(A1:E5,0,4),\"x\")"), Eval("=COUNTIF(D1:D5,\"x\")"), "indexed column");
  ExpectSame(Eval("=MATCH(\"x\",IF(TRUE,D1:D5),0)"), Eval("=1"), "selected column");
  ExpectSame(Eval("=SUM(IF(TRUE,\"\",1),2)"), Eval("=SUM(\"\",2)"), "a selected value is a direct argument");
  ExpectSame(Eval("=SUM(ROW(A1:A3))"), Eval("=6"), "a computed array");
}

// A lone value where a function reads a reference or an array answers the lazy table's policy; a reference or an
// array of any origin is read.
TEST_F(SelectedRefTest, LoneValuesAnswerTheirPolicy) {
  ExpectError(Eval("=MATCH(11,11,0)"), ErrorCode::NA, "literal number");
  ExpectError(Eval("=MATCH(11,A1+0,0)"), ErrorCode::NA, "computed number");
  ExpectError(Eval("=MATCH(11,\"x\",0)"), ErrorCode::Value, "text");
  ExpectError(Eval("=MATCH(1/0,11,0)"), ErrorCode::Div0, "the lookup value's error comes first");
  ExpectSame(Eval("=MATCH(11,@A1:A5,0)"), Eval("=1"), "an intersected reference");
  ExpectSame(Eval("=MATCH(11,{11},0)"), Eval("=1"), "an array constant");
  ExpectSame(Eval("=MATCH(31,OFFSET(A1,0,0,5),0)"), Eval("=3"), "a built reference");
  ExpectSame(Eval("=MATCH(41,A1:A5*1,0)"), Eval("=4"), "a computed array");
  ExpectError(Eval("=IRR(5)"), ErrorCode::Num, "IRR");
  ExpectError(Eval("=IRR(A1+1)"), ErrorCode::Num, "IRR over a computed value");
  ExpectError(Eval("=MIRR(A1+1,0.1,0.1)"), ErrorCode::Div0, "MIRR over a computed value");
  ExpectSame(Eval("=XNPV(0.1,A1+1,A1)"), Eval("=12"), "XNPV reads a computed value as one flow");
  ExpectError(Eval("=RANK(11,IF(TRUE,5))"), ErrorCode::Value, "RANK");
  ExpectError(Eval("=T.TEST(1,A1:A5,2,1)"), ErrorCode::NA, "T.TEST");
  ExpectError(Eval("=Z.TEST(1,2)"), ErrorCode::Div0, "Z.TEST reads a lone number as a one-element sample");
}

// ROWS / COLUMNS / ROW / COLUMN measure a reference-returning call as the reference it returns; a call that
// returns a value is read as that value.
TEST_F(SelectedRefTest, ShapeFunctionsMeasureReturnedReferences) {
  ExpectSame(Eval("=ROWS(INDIRECT(\"A1:B3\"))"), Eval("=3"), "ROWS over INDIRECT");
  ExpectSame(Eval("=COLUMNS(OFFSET(A1,1,1,2,4))"), Eval("=4"), "COLUMNS over OFFSET");
  ExpectSame(Eval("=ROWS(A1:INDEX(A1:A5,3))"), Eval("=3"), "ROWS over a range to a call");
  ExpectSame(Eval("=SUM(ROW(INDIRECT(\"1:3\")))"), Eval("=6"), "ROW over whole rows");
  ExpectSame(Eval("=SUM(ROW(A2:INDEX(A1:A5,4)))"), Eval("=9"), "ROW over a range to a call");
  ExpectSame(Eval("=SUM(COLUMN(IF(TRUE,C2:D3)))"), Eval("=7"), "COLUMN over a selected range");
  ExpectSame(Eval("=ROWS(IF(TRUE,{1;2;3}))"), Eval("=3"), "ROWS over a selected array");
  ExpectSame(Eval("=LET(r,A2:A4,ROW(IF(TRUE,r)))"), Eval("=ROW(A2:A4)"), "ROW over a selected name");
  ExpectError(Eval("=ROW(IF(TRUE,5))"), ErrorCode::Value, "ROW over a selected value");
  ExpectError(Eval("=ROWS(INDIRECT(\"nope\"))"), ErrorCode::Ref, "ROWS over a failed INDIRECT");
}

// N / T / ISREF / CELL / AREAS / ISFORMULA / FORMULATEXT read a reference-returning call as the reference it
// returns; a call that returns a value is read as that value.
TEST_F(SelectedRefTest, InfoFunctionsReadReturnedReferences) {
  ExpectSame(Eval("=N(OFFSET(A1,1,1,2,2))"), Eval("=22"), "N over OFFSET");
  ExpectSame(Eval("=T(INDEX(A1:D1,4))"), Eval("=\"x\""), "T over INDEX");
  ExpectSame(Eval("=N(IF(TRUE,5))"), Eval("=5"), "N over a selected value");
  ExpectSame(Eval("=ISREF(TAKE(A1:B3,1))"), Eval("=TRUE"), "ISREF over TAKE");
  ExpectSame(Eval("=ISREF(INDIRECT(\"nope\"))"), Eval("=FALSE"), "ISREF over a failed INDIRECT");
  ExpectSame(Eval("=CELL(\"col\",CHOOSE(2,A1,Sheet2!B2))"), Eval("=2"), "CELL over CHOOSE");
  ExpectSame(Eval("=CELL(\"contents\",OFFSET(A1,2,2))"), Eval("=33"), "CELL contents over OFFSET");
  ExpectError(Eval("=CELL(\"row\",IF(TRUE,5))"), ErrorCode::Value, "CELL over a selected value");
  ExpectSame(Eval("=AREAS(DROP(A1:C3,1))"), Eval("=1"), "AREAS over DROP");
  ExpectError(Eval("=AREAS(OFFSET(A1,-1,0))"), ErrorCode::Ref, "AREAS over an OFFSET off the grid");
  ExpectSame(Eval("=ISFORMULA(OFFSET(A1,0,0))"), Eval("=FALSE"), "ISFORMULA over OFFSET");
  ExpectError(Eval("=FORMULATEXT(INDEX(A1:A5,2))"), ErrorCode::NA, "FORMULATEXT over a value cell");
}

// FORMULATEXT reads the formula of the cell an OFFSET names, which orders nothing: no dynamic read is reported.
TEST_F(SelectedRefTest, FormulaTextReportsNoDynamicRead) {
  std::vector<Note> notes;
  const EvalContext ctx = Ctx().with_dynamic_read_callback(&CollectNote, &notes);
  const Value v = evaluate(Parse("=FORMULATEXT(OFFSET(A1,2,1))"), arena_, default_registry(), ctx);
  ExpectError(v, ErrorCode::NA, "FORMULATEXT over a value cell");
  EXPECT_TRUE(notes.empty());
}

// A two-argument IF whose condition fails selects the value FALSE, which a range argument reads as a direct value;
// a selected reference stays one.
TEST_F(SelectedRefTest, MissingElseArmIsTheValueFalse) {
  ExpectError(Eval("=MATCH(1,IF(FALSE,A1:A3),0)"), ErrorCode::NA, "MATCH over FALSE");
  ExpectError(Eval("=MATCH(FALSE,IF(FALSE,A1:A3),0)"), ErrorCode::NA, "MATCH for FALSE over FALSE");
  ExpectSame(Eval("=SUM(IF(FALSE,A1:A3))"), Eval("=0"), "SUM");
  ExpectSame(Eval("=SUM(IF(FALSE,A1:A3),1)"), Eval("=1"), "SUM with a second argument");
  ExpectSame(Eval("=COUNT(IF(FALSE,A1:A3))"), Eval("=1"), "COUNT");
  ExpectSame(Eval("=COUNTA(IF(FALSE,A1:A3))"), Eval("=1"), "COUNTA");
  ExpectSame(Eval("=AVERAGE(IF(FALSE,A1:A3))"), Eval("=0"), "AVERAGE");
  ExpectSame(Eval("=SUM(IF(TRUE,D1:D3))"), Eval("=SUM(D1:D3)"), "selected reference skips text");
  ExpectError(Eval("=LOOKUP(1,IF(FALSE,A1:A3))"), ErrorCode::NA, "LOOKUP");
  ExpectSame(Eval("=INDEX(IF(FALSE,A1:A3),1)"), Eval("=FALSE"), "INDEX");
}

// ---------------------------------------------------------------------------
// The lift: a grid in a kPerRef position or an array in a lift position runs
// the call once per element
// ---------------------------------------------------------------------------

int g_lifted_calls = 0;

// Its first argument as a reference.
Value EchoRef(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  ++g_lifted_calls;
  return eval_node_ref(call.as_call_arg(0), arena, registry, ctx);
}

// The top-left cell of its first argument plus its second.
Value TopLeftPlus(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  ++g_lifted_calls;
  const Value ref = eval_node_ref(call.as_call_arg(0), arena, registry, ctx);
  const Value cell = deref_top_left(ref, arena, registry, ctx, ReadCount::kCounted);
  const Value n = eval_node(call.as_call_arg(1), arena, registry, ctx);
  if (!cell.is_number() || !n.is_number()) {
    return Value::error(ErrorCode::Value);
  }
  return Value::number(cell.as_number() + n.as_number());
}

// The rows of its first argument read as a value.
Value RowsOf(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const Value v = eval_node(call.as_call_arg(0), arena, registry, ctx);
  return Value::number(v.is_array() ? v.as_array_rows() : 1.0);
}

class LiftTest : public DerefTest {
 protected:
  Value Run(const LazyEntry& entry, std::vector<Value> args) {
    std::vector<const parser::AstNode*> nodes;
    for (const Value& v : args) {
      nodes.push_back(parser::make_literal(arena_, v));
    }
    const parser::AstNode* call =
        parser::make_call(arena_, entry.name, nodes.data(), static_cast<std::uint32_t>(nodes.size()));
    g_lifted_calls = 0;
    LazyCallReads reads;
    return run_lazy_call(*call, entry, arena_, default_registry(), Ctx(), &reads);
  }

  Value Array(std::uint32_t rows, std::uint32_t cols, std::vector<Value> cells) {
    Value* out = nullptr;
    ArrayValue* a = allocate_derived_array_value(rows, cols, arena_, out);
    for (std::size_t i = 0; i < cells.size(); ++i) {
      out[i] = cells[i];
    }
    return Value::array(a);
  }
};

TEST_F(LiftTest, PerRefGridCollectsReferenceResultsIntoAGrid) {
  const LazyEntry echo{"ECHO",          &EchoRef,         LazyResultShape::kArray, 1U, 1U, RefResult::kNone,
                       ParamSet::kNone, ParamSet::kFirst, GridArg::kPerRef};
  std::vector<RefArea> elements;
  const Value out = Run(echo, {MixedGrid(&elements)});
  ASSERT_TRUE(out.is_ref() && out.ref_form() == RefForm::kGrid) << out.debug_to_string();
  const RefView view = out.as_ref();
  ASSERT_EQ(view.rows, 2U);
  ASSERT_EQ(view.cols, 2U);
  for (std::size_t i = 0; i < 4U; ++i) {
    EXPECT_EQ(view.areas[i].is_error_element(), elements[i].is_error_element()) << i;
    EXPECT_EQ(view.areas[i].row_first, elements[i].row_first) << i;
    EXPECT_EQ(view.areas[i].col_last, elements[i].col_last) << i;
  }
  // The error element takes no call.
  EXPECT_EQ(g_lifted_calls, 3);
}

TEST_F(LiftTest, GridAndLiftArrayBroadcastTogether) {
  const LazyEntry plus{"TLPLUS",
                       &TopLeftPlus,
                       LazyResultShape::kArray,
                       2U,
                       2U,
                       RefResult::kNone,
                       ParamSet::kNone,
                       ParamSet::kFirst,
                       GridArg::kPerRef,
                       ParamSet::kNone,
                       ScalarArg::kAccept,
                       ParamSet::kSecond};
  // A 2 x 1 grid (A1 = 11, B2 = 22) against a 1 x 2 array: 2 x 2.
  const Value grid = Grid({Area(0, 0, 0, 0), Area(1, 1, 1, 1)}, 2, 1);
  ExpectSame(Run(plus, {grid, Array(1, 2, {Value::number(1), Value::number(2)})}),
             Array(2, 2, {Value::number(12), Value::number(13), Value::number(23), Value::number(24)}),
             "2 x 1 grid by 1 x 2 array");
  EXPECT_EQ(g_lifted_calls, 4);
  // Mismatched lengths on one axis pad with #N/A.
  ExpectSame(Run(plus, {grid, Array(3, 1, {Value::number(1), Value::number(2), Value::number(3)})}),
             Array(3, 1, {Value::number(12), Value::number(24), Value::error(ErrorCode::NA)}), "padded");
  // An array alone in the lift position lifts too.
  ExpectSame(Run(plus, {AreaRef(0, 0, 0, 0), Array(1, 2, {Value::number(1), Value::number(2)})}),
             Array(1, 2, {Value::number(12), Value::number(13)}), "lift array only");
  // Neither: one call.
  ExpectSame(Run(plus, {AreaRef(0, 0, 0, 0), Value::number(1)}), Value::number(12), "no lift");
  EXPECT_EQ(g_lifted_calls, 1);
}

TEST_F(LiftTest, ClassedPositionReadsTheGridByItsClass) {
  std::vector<RefArea> elements;
  const LazyEntry per_value{"ROWSOF",        &RowsOf,          LazyResultShape::kArray, 1U, 1U, RefResult::kNone,
                            ParamSet::kNone, ParamSet::kFirst, GridArg::kPerValue};
  EXPECT_EQ(Run(per_value, {MixedGrid(&elements)}), Value::number(2));
  const LazyEntry top_left{"ROWSOF",        &RowsOf,          LazyResultShape::kArray, 1U, 1U, RefResult::kNone,
                           ParamSet::kNone, ParamSet::kFirst, GridArg::kTopLeft};
  // Top-left reads give one column of the elements.
  EXPECT_EQ(Run(top_left, {MixedGrid(&elements)}), Value::number(4));
}

TEST_F(LiftTest, FormDependentPositionsResolveAgainstTheFirstArgument) {
  // Positions 3+ read per reference only when the first argument is a function number 1-19.
  const LazyEntry form{"FORM",
                       [](const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) { return EchoRef(call, arena, registry, ctx); },
                       LazyResultShape::kArray,
                       1U,
                       kLazyVariadic,
                       RefResult::kNone,
                       ParamSet::kNone,
                       ParamSet::kFourthOnByForm,
                       GridArg::kPerRef};
  const Value grid = Grid({Area(0, 0, 0, 0), Area(1, 1, 1, 1)}, 2, 1);
  const Value per_ref = Run(form, {Value::number(9), Value::number(0), Value::number(0), grid});
  EXPECT_TRUE(per_ref.is_array() || per_ref.is_ref()) << per_ref.debug_to_string();
  EXPECT_EQ(g_lifted_calls, 2);
  Run(form, {Value::number(20), Value::number(0), Value::number(0), grid});
  EXPECT_EQ(g_lifted_calls, 1);
}

// ---------------------------------------------------------------------------
// Reshaping a grid, binding its elements and slicing it
// ---------------------------------------------------------------------------

class GridShapeTest : public LiftTest {
 protected:
  // `name`'s lazy entry with every position reading a grid as `cls`.
  LazyEntry Classed(const char* name, GridArg cls) {
    const LazyEntry* real = find_lazy_entry(name);
    EXPECT_NE(real, nullptr) << name;
    LazyEntry entry = *real;
    entry.grid_params = ParamSet::kAll;
    entry.grid_sel = cls;
    return entry;
  }

  // A1 (11), B2 (22) and C3 (33) as a 3 x 1 grid.
  Value Diagonal() { return Grid({Area(0, 0, 0, 0), Area(1, 1, 1, 1), Area(2, 2, 2, 2)}, 3, 1); }

  // The grid `v`'s elements as text: "r,c" for an area's top-left, the value otherwise.
  static std::vector<std::string> Elements(const Value& v) {
    std::vector<std::string> out;
    if (!v.is_ref() || v.ref_form() != RefForm::kGrid) {
      out.push_back("not a grid: " + v.debug_to_string());
      return out;
    }
    const RefView view = v.as_ref();
    for (std::size_t i = 0; i < static_cast<std::size_t>(view.rows) * view.cols; ++i) {
      Value own = Value::blank();
      out.push_back(grid_element_value(view, i, &own)
                        ? own.debug_to_string()
                        : std::to_string(view.areas[i].row_first) + "," + std::to_string(view.areas[i].col_first));
    }
    return out;
  }

  const parser::AstNode* Parsed(const char* source) {
    parser::Parser p(source, parse_arena_);
    return p.parse();
  }
};

TEST_F(GridShapeTest, ReshapingKeepsTheElementsAsReferences) {
  using Texts = std::vector<std::string>;
  const Value transposed = Run(Classed("TRANSPOSE", GridArg::kReshape), {Diagonal()});
  EXPECT_EQ(Elements(transposed), (Texts{"0,0", "1,1", "2,2"}));
  EXPECT_EQ(transposed.as_ref().rows, 1U);
  EXPECT_EQ(Elements(Run(Classed("TAKE", GridArg::kReshape), {Diagonal(), Value::number(-2)})), (Texts{"1,1", "2,2"}));
  // A cell that is no input element is a value element; a 1 x 1 result stays a grid.
  EXPECT_EQ(Elements(Run(Classed("EXPAND", GridArg::kReshape),
                         {Diagonal(), Value::number(4), Value::number(1), Value::number(5)})),
            (Texts{"0,0", "1,1", "2,2", Value::number(5).debug_to_string()}));
  EXPECT_EQ(Elements(Run(Classed("TAKE", GridArg::kReshape), {Diagonal(), Value::number(1)})), (Texts{"0,0"}));
  EXPECT_EQ(Elements(Run(Classed("VSTACK", GridArg::kReshape), {Diagonal(), Diagonal()})),
            (Texts{"0,0", "1,1", "2,2", "0,0", "1,1", "2,2"}));
  // A value element read as a value is its value.
  const Value expanded =
      Run(Classed("EXPAND", GridArg::kReshape), {Diagonal(), Value::number(4), Value::number(1), Value::number(5)});
  ExpectSame(
      materialise_grid(expanded, GridArg::kPerValue, nullptr, arena_, default_registry(), Ctx(), ReadCount::kCounted),
      Array(4, 1, {Value::number(11), Value::number(22), Value::number(33), Value::number(5)}), "per value");
}

TEST_F(GridShapeTest, LambdaHelpersBindElementsAsReferencesAndRowsAsSlices) {
  // MAP binds each element as its own reference.
  const parser::AstNode* lambda = Parsed("=LAMBDA(e,ROW(e)*ISREF(e))");
  ASSERT_NE(lambda, nullptr);
  const parser::AstNode* map_args[2] = {parser::make_literal(arena_, Diagonal()), lambda};
  const parser::AstNode* map = parser::make_call(arena_, "MAP", map_args, 2U);
  LazyCallReads reads;
  ExpectSame(run_lazy_call(*map, *find_lazy_entry("MAP"), arena_, default_registry(), Ctx(), &reads),
             Array(3, 1, {Value::number(1), Value::number(2), Value::number(3)}), "MAP");
  // REDUCE folds over the same bindings.
  const parser::AstNode* fold = Parsed("=LAMBDA(a,e,a+COLUMN(e))");
  const parser::AstNode* reduce_args[3] = {parser::make_literal(arena_, Value::number(0)),
                                           parser::make_literal(arena_, Diagonal()), fold};
  const parser::AstNode* reduce = parser::make_call(arena_, "REDUCE", reduce_args, 3U);
  EXPECT_EQ(run_lazy_call(*reduce, *find_lazy_entry("REDUCE"), arena_, default_registry(), Ctx(), &reads),
            Value::number(6));
  // A slice keeps the elements as a grid.
  const Value two_by_two = Grid({Area(0, 0, 0, 0), Area(1, 1, 1, 1), Area(2, 2, 2, 2), Area(3, 3, 3, 3)}, 2, 2);
  EXPECT_EQ(Elements(grid_slice(two_by_two, 1, 0, 1, 2, arena_)), (std::vector<std::string>{"2,2", "3,3"}));
  EXPECT_EQ(Elements(grid_slice(two_by_two, 0, 1, 2, 1, arena_)), (std::vector<std::string>{"1,1", "3,3"}));
}

TEST_F(GridShapeTest, AnEvaluatedBlankCellIsNotAnOmittedArgument) {
  // The impl answers whether its second argument reads as an omitted slot.
  const LazyEntry probe{"PROBE",
                        [](const parser::AstNode& call, Arena&, const FunctionRegistry&, const EvalContext&) {
                          return Value::boolean(is_omitted_arg(call.as_call_arg(1)));
                        },
                        LazyResultShape::kArray,
                        2U,
                        2U,
                        RefResult::kNone,
                        ParamSet::kNone,
                        ParamSet::kNone,
                        GridArg::kElementError,
                        ParamSet::kNone,
                        ScalarArg::kAccept,
                        ParamSet::kSecond};
  // E5 is empty: as a lone value and as the elements of a lifted range.
  LazyCallReads reads;
  EXPECT_EQ(run_lazy_call(*Parsed("=PROBE(1,E5)"), probe, arena_, default_registry(), Ctx(), &reads),
            Value::boolean(false));
  ExpectSame(run_lazy_call(*Parsed("=PROBE(1,E5:E6)"), probe, arena_, default_registry(), Ctx(), &reads),
             Array(2, 1, {Value::boolean(false), Value::boolean(false)}), "lifted");
  // A syntactically omitted slot stays omitted.
  EXPECT_EQ(run_lazy_call(*Parsed("=PROBE(1,)"), probe, arena_, default_registry(), Ctx(), &reads),
            Value::boolean(true));
}

// ---------------------------------------------------------------------------
// Consumers that read a grid's shape or pick from it
// ---------------------------------------------------------------------------

TEST_F(GridShapeTest, ShapeAndReferenceTestsReadTheGridItself) {
  const LazyEntry rows = *find_lazy_entry("ROWS");
  const LazyEntry cols = *find_lazy_entry("COLUMNS");
  const LazyEntry isref = *find_lazy_entry("ISREF");
  EXPECT_EQ(Run(rows, {Diagonal()}), Value::number(3));
  EXPECT_EQ(Run(cols, {Diagonal()}), Value::number(1));
  EXPECT_EQ(Run(isref, {Diagonal()}), Value::boolean(false));
  EXPECT_EQ(Run(isref, {Grid({Area(0, 0, 0, 0)}, 1, 1)}), Value::boolean(false));
  EXPECT_EQ(Run(isref, {AreaRef(0, 0, 1, 1)}), Value::boolean(true));
  EXPECT_EQ(Run(rows, {AreaRef(0, 0, 1, 2)}), Value::number(2));
  const RefArea two[2] = {Area(0, 0, 0, 0), Area(2, 2, 2, 2)};
  ExpectError(Run(rows, {make_union_ref(arena_, two, 2U)}), ErrorCode::Ref, "ROWS of a union");
}

TEST_F(GridShapeTest, IndexPicksAnElementOrKeepsASlice) {
  using Texts = std::vector<std::string>;
  const LazyEntry index = *find_lazy_entry("INDEX");
  const Value row = Grid({Area(0, 0, 0, 0), Area(1, 1, 1, 1), Area(2, 2, 2, 2)}, 1, 3);
  // One index into a one-row grid is its column: the element itself.
  const Value third = Run(index, {row, Value::number(3)});
  ASSERT_TRUE(third.is_ref() && third.ref_form() == RefForm::kArea) << third.debug_to_string();
  EXPECT_EQ(third.as_ref().areas[0].row_first, 2U);
  // One index into a column is its row: a 1 x 1 slice that stays a grid.
  EXPECT_EQ(Elements(Run(index, {Diagonal(), Value::number(2)})), (Texts{"1,1"}));
  const Value picked = Run(index, {Diagonal(), Value::number(3), Value::number(1)});
  ASSERT_TRUE(picked.is_ref() && picked.ref_form() == RefForm::kArea) << picked.debug_to_string();
  EXPECT_EQ(Elements(Run(index, {row, Value::number(0), Value::number(3)})), (Texts{"2,2"}));
  EXPECT_EQ(Elements(Run(index, {Diagonal(), Value::number(0), Value::number(1)})), (Texts{"0,0", "1,1", "2,2"}));
  ExpectError(Run(index, {Diagonal(), Value::number(4)}), ErrorCode::Ref, "past the grid");
  ExpectSame(Run(index, {Diagonal(), Array(2, 1, {Value::number(1), Value::number(2)})}),
             Array(2, 1, {Value::error(ErrorCode::Value), Value::error(ErrorCode::Value)}), "array index");
}

// The grid path decodes its indices as INDEX over an area does: a value within 2^-22 of an integer snaps to it, and
// `area_num` is the one `select_index_area` already checked, so a near-integer area 1 picks as area 1 and an empty
// slot is area 0.
TEST_F(GridShapeTest, IndexDecodesItsIndicesAsTheAreaPathDoes) {
  using Texts = std::vector<std::string>;
  const LazyEntry index = *find_lazy_entry("INDEX");
  const Value row = Grid({Area(0, 0, 0, 0), Area(1, 1, 1, 1), Area(2, 2, 2, 2)}, 1, 3);
  const double at_width = 3.0 - 0x1p-22;
  const double past_width = std::nextafter(at_width, 0.0);
  const auto top_row = [](const Value& v) { return v.is_ref() ? static_cast<int>(v.as_ref().areas[0].row_first) : -1; };
  EXPECT_EQ(top_row(Run(index, {row, Value::number(at_width)})), 2) << "snaps to 3";
  EXPECT_EQ(top_row(Run(index, {row, Value::number(past_width)})), 1) << "truncates to 2";
  EXPECT_EQ(top_row(Run(index, {Diagonal(), Value::number(at_width), Value::number(1)})), 2);
  ExpectError(Run(index, {Diagonal(), Value::number(2), Value::number(1), Value::blank()}), ErrorCode::Value,
              "empty area_num slot");
  EXPECT_EQ(top_row(Run(index, {Diagonal(), Value::number(2), Value::number(1), Value::number(1.0 - 0x1p-23)})), 1)
      << "near-integer area_num";
  // A blank index is 0: the whole column.
  EXPECT_EQ(Elements(Run(index, {Diagonal(), Value::blank(), Value::number(1)})), (Texts{"0,0", "1,1", "2,2"}));
  // Errors: the row's before the column's, a negative index #VALUE!, an index past the grid #REF!, area 2 #REF!.
  ExpectError(Run(index, {Diagonal(), Value::text("x"), Value::error(ErrorCode::Div0)}), ErrorCode::Value, "row first");
  ExpectError(Run(index, {Diagonal(), Value::number(5), Value::number(-1)}), ErrorCode::Value, "negative column");
  ExpectError(Run(index, {Diagonal(), Value::number(-1), Value::number(1), Value::number(2)}), ErrorCode::Ref,
              "area 2 before the row");
  ExpectError(Run(index, {Diagonal(), Value::number(4), Value::number(1)}), ErrorCode::Ref, "past the grid");
}

TEST_F(GridShapeTest, IntersectionTakesTheFirstElementWhole) {
  // `@` over a grid whose first element is A1:A2 reads A1:A2.
  auto* literal = parser::make_literal(arena_, Grid({Area(0, 0, 1, 0), Area(2, 2, 2, 2)}, 2, 1));
  const parser::AstNode* at = parser::make_implicit_intersection(arena_, literal);
  const EvalContext ctx = Ctx().with_formula_cell(9, 9);
  ExpectSame(evaluate(*at, arena_, default_registry(), ctx), Array(2, 1, {Value::number(11), Value::number(21)}),
             "@ grid");
}

}  // namespace
}  // namespace eval
}  // namespace formulon
