//
// Tests for the lazy `SORT(array, [sort_index], [sort_order], [by_col])`
// builtin. Shares its TU with FILTER / UNIQUE; uses the same array-context
// seam (`eval_node_as_array`) to keep range-shaped args 2D, then performs
// a stable permutation sort by the chosen key column / row using an
// Excel-canonical cell ordering: Number < Text < Bool < Error < Blank,
// with text compared ASCII case-insensitively. Blanks always sink to the
// end regardless of `sort_order`.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <string_view>

#include "eval/collation.h"
#include "eval/dynamic_array/common.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

Value EvalUnder(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, *eval_arena, default_registry(), ctx);
}

// ---------------------------------------------------------------------------
// Single-column ascending / descending
// ---------------------------------------------------------------------------

TEST(BuiltinsSort, AscendingNumbers) {
  // A1:A4 = {3, 1, 4, 2}. Default ascending -> {1, 2, 3, 4}.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(3));
  sheet.set_cell_value(1, 0, Value::number(1));
  sheet.set_cell_value(2, 0, Value::number(4));
  sheet.set_cell_value(3, 0, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A4)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 3.0);
  EXPECT_EQ(v.as_array_cells()[3].as_number(), 4.0);
}

TEST(BuiltinsSort, DescendingNumbers) {
  // sort_order = -1 reverses ascending. {3,1,4,2} -> {4,3,2,1}.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(3));
  sheet.set_cell_value(1, 0, Value::number(1));
  sheet.set_cell_value(2, 0, Value::number(4));
  sheet.set_cell_value(3, 0, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A4, 1, -1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 4.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 3.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[3].as_number(), 1.0);
}

TEST(BuiltinsSort, OmittedSortIndexUsesDefaultForDescendingOrder) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(3));
  sheet.set_cell_value(1, 0, Value::number(1));
  sheet.set_cell_value(2, 0, Value::number(2));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A3,,-1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 3.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 1.0);
}

TEST(BuiltinsSort, OmittedSortOrderUsesDefaultWithByColumn) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  // Sorting columns by the first row ascending swaps the two columns.
  sheet.set_cell_value(0, 0, Value::number(2));
  sheet.set_cell_value(0, 1, Value::number(1));
  sheet.set_cell_value(1, 0, Value::number(1));
  sheet.set_cell_value(1, 1, Value::number(2));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:B2,1,,TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[3].as_number(), 1.0);
}

TEST(BuiltinsSort, TextCaseInsensitiveLex) {
  // {"banana","Apple","cherry","apple"} ascending -> Apple/apple stable
  // (input order preserved for equal keys), then banana, then cherry.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("banana"));
  sheet.set_cell_value(1, 0, Value::text("Apple"));
  sheet.set_cell_value(2, 0, Value::text("cherry"));
  sheet.set_cell_value(3, 0, Value::text("apple"));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A4)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  // Apple was at row 1, apple at row 3. Stable sort preserves this order
  // since both compare equal under case-insensitive compare.
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "Apple");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "apple");
  EXPECT_EQ(v.as_array_cells()[2].as_text(), "banana");
  EXPECT_EQ(v.as_array_cells()[3].as_text(), "cherry");
}

TEST(BuiltinsSort, MixedKindExcelOrder) {
  // A column mixing Number, Text, and Bool must sort in Excel's ascending
  // value order: numbers, then text, then logical (FALSE before TRUE). The
  // GROUPBY / SORT comparator and the pivot comparator now share one kind
  // rank, so this ordering is identical in both subsystems.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::boolean(true));
  sheet.set_cell_value(1, 0, Value::text("apple"));
  sheet.set_cell_value(2, 0, Value::number(5));
  sheet.set_cell_value(3, 0, Value::boolean(false));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A4)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  // Number first.
  EXPECT_TRUE(cells[0].is_number());
  EXPECT_EQ(cells[0].as_number(), 5.0);
  // Then Text.
  EXPECT_TRUE(cells[1].is_text());
  EXPECT_EQ(cells[1].as_text(), "apple");
  // Then Bool, FALSE before TRUE.
  EXPECT_TRUE(cells[2].is_boolean());
  EXPECT_FALSE(cells[2].as_boolean());
  EXPECT_TRUE(cells[3].is_boolean());
  EXPECT_TRUE(cells[3].as_boolean());
}

// ---------------------------------------------------------------------------
// Multi-column with sort_index
// ---------------------------------------------------------------------------

TEST(BuiltinsSort, MultiColumnSortByIndex2) {
  // A1:B4 = {{"a",3},{"b",1},{"c",4},{"d",2}}. SORT by column 2 ascending:
  // expected row order = {"b",1},{"d",2},{"a",3},{"c",4}.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("a"));
  sheet.set_cell_value(0, 1, Value::number(3));
  sheet.set_cell_value(1, 0, Value::text("b"));
  sheet.set_cell_value(1, 1, Value::number(1));
  sheet.set_cell_value(2, 0, Value::text("c"));
  sheet.set_cell_value(2, 1, Value::number(4));
  sheet.set_cell_value(3, 0, Value::text("d"));
  sheet.set_cell_value(3, 1, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:B4, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_text(), "b");
  EXPECT_EQ(cells[1].as_number(), 1.0);
  EXPECT_EQ(cells[2].as_text(), "d");
  EXPECT_EQ(cells[3].as_number(), 2.0);
  EXPECT_EQ(cells[4].as_text(), "a");
  EXPECT_EQ(cells[5].as_number(), 3.0);
  EXPECT_EQ(cells[6].as_text(), "c");
  EXPECT_EQ(cells[7].as_number(), 4.0);
}

// A fractional sort_index or sort_order truncates toward zero before its check: 2.5 over a two-column array is column
// 2, 0.5 is 0 and out of range.
TEST(BuiltinsSort, FractionalSortIndexTruncatesBeforeTheBoundsCheck) {
  Workbook wb = Workbook::create();
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  Arena parse_arena;
  Arena eval_arena;
  struct Case {
    const char* formula;
    double first;
  };
  for (const Case& c :
       {Case{"=SORT({1,2;3,4},2.5)", 1.0}, Case{"=SORT({1,2;3,4},1.5,-1)", 3.0}, Case{"=SORT({2,1;1,2},2.5)", 2.0},
        Case{"=SORT({3,4;1,2},1,1.5)", 1.0}, Case{"=SORTBY({1;2;3},{3;1;2},1.5)", 2.0}}) {
    const Value v = EvalUnder(c.formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << c.formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_array_cells()[0].as_number(), c.first) << c.formula;
  }
  for (const char* src : {"=SORT({1,2;3,4},0.5)", "=SORT({1,2;3,4},1,-1.5)"}) {
    const Value low = EvalUnder(src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(low.is_error()) << src;
    EXPECT_EQ(low.as_error(), ErrorCode::Value) << src;
  }
}

// ---------------------------------------------------------------------------
// by_col = TRUE -- sort columns by a row key
// ---------------------------------------------------------------------------

TEST(BuiltinsSort, ByColTrueSortsColumnsByRowKey) {
  // A1:D2 = {{4,1,3,2},{40,10,30,20}}. Sort columns by row 1 ascending:
  // permutation = (B,D,C,A) -> {{1,2,3,4},{10,20,30,40}}.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(4));
  sheet.set_cell_value(0, 1, Value::number(1));
  sheet.set_cell_value(0, 2, Value::number(3));
  sheet.set_cell_value(0, 3, Value::number(2));
  sheet.set_cell_value(1, 0, Value::number(40));
  sheet.set_cell_value(1, 1, Value::number(10));
  sheet.set_cell_value(1, 2, Value::number(30));
  sheet.set_cell_value(1, 3, Value::number(20));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:D2, 1, 1, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 4U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 2.0);
  EXPECT_EQ(cells[2].as_number(), 3.0);
  EXPECT_EQ(cells[3].as_number(), 4.0);
  EXPECT_EQ(cells[4].as_number(), 10.0);
  EXPECT_EQ(cells[5].as_number(), 20.0);
  EXPECT_EQ(cells[6].as_number(), 30.0);
  EXPECT_EQ(cells[7].as_number(), 40.0);
}

// ---------------------------------------------------------------------------
// Cross-kind ordering: Number < Text < Bool < Error < Blank
// ---------------------------------------------------------------------------

TEST(BuiltinsSort, CrossKindOrderingFollowsExcelRanks) {
  // Mixed-kind column: blank, error, TRUE, FALSE, "z", "a", 2, 1.
  // Ascending expected order: 1, 2, "a", "z", FALSE, TRUE, #N/A, blank.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::blank());
  sheet.set_cell_value(1, 0, Value::error(ErrorCode::NA));
  sheet.set_cell_value(2, 0, Value::boolean(true));
  sheet.set_cell_value(3, 0, Value::boolean(false));
  sheet.set_cell_value(4, 0, Value::text("z"));
  sheet.set_cell_value(5, 0, Value::text("a"));
  sheet.set_cell_value(6, 0, Value::number(2));
  sheet.set_cell_value(7, 0, Value::number(1));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A8)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 8U);
  const Value* cells = v.as_array_cells();
  EXPECT_TRUE(cells[0].is_number());
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_TRUE(cells[1].is_number());
  EXPECT_EQ(cells[1].as_number(), 2.0);
  EXPECT_TRUE(cells[2].is_text());
  EXPECT_EQ(cells[2].as_text(), "a");
  EXPECT_TRUE(cells[3].is_text());
  EXPECT_EQ(cells[3].as_text(), "z");
  EXPECT_TRUE(cells[4].is_boolean());
  EXPECT_FALSE(cells[4].as_boolean());
  EXPECT_TRUE(cells[5].is_boolean());
  EXPECT_TRUE(cells[5].as_boolean());
  EXPECT_TRUE(cells[6].is_error());
  EXPECT_EQ(cells[6].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[7].is_number());
  EXPECT_EQ(cells[7].as_number(), 0.0);
}

TEST(BuiltinsSort, BlanksStayLastInDescending) {
  // Descending {3, blank, 1, 2} -> {3, 2, 1, blank}. Blanks must sink to
  // the end regardless of `sort_order`.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(3));
  sheet.set_cell_value(1, 0, Value::blank());
  sheet.set_cell_value(2, 0, Value::number(1));
  sheet.set_cell_value(3, 0, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A4, 1, -1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 3.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 1.0);
  ASSERT_TRUE(v.as_array_cells()[3].is_number());
  EXPECT_EQ(v.as_array_cells()[3].as_number(), 0.0);
}

TEST(BuiltinsSort, RawRangeBlankProjectsAfterSortAndCountsAsValueArrayNested) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(2.0));
  // A2 intentionally remains blank; A3 is the second sortable number.
  sheet.set_cell_value(2, 0, Value::number(1.0));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value direct = EvalUnder("=SORT(A1:A3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(direct.is_array());
  ASSERT_EQ(direct.as_array_rows(), 3U);
  ASSERT_EQ(direct.as_array_cols(), 1U);
  EXPECT_EQ(direct.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(direct.as_array_cells()[1].as_number(), 2.0);
  ASSERT_TRUE(direct.as_array_cells()[2].is_number());
  EXPECT_EQ(direct.as_array_cells()[2].as_number(), 0.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value count = EvalUnder("=COUNT(SORT(A1:A3))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 2.0);
  parse_arena.reset();
  eval_arena.reset();
  const Value counta = EvalUnder("=COUNTA(SORT(A1:A3))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 3.0);
}

TEST(BuiltinsSort, SortTrimRangePreservesRawBlankProjection) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(1.0));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value direct = EvalUnder("=SORT(TRIMRANGE(A1:A3))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(direct.is_array());
  ASSERT_EQ(direct.as_array_rows(), 3U);
  ASSERT_EQ(direct.as_array_cols(), 1U);
  EXPECT_EQ(direct.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(direct.as_array_cells()[1].as_number(), 2.0);
  ASSERT_TRUE(direct.as_array_cells()[2].is_number());
  EXPECT_EQ(direct.as_array_cells()[2].as_number(), 0.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value raw_counta = EvalUnder("=COUNTA(TRIMRANGE(A1:A3))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(raw_counta.is_number());
  EXPECT_EQ(raw_counta.as_number(), 2.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value count = EvalUnder("=COUNT(SORT(TRIMRANGE(A1:A3)))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 2.0);
  parse_arena.reset();
  eval_arena.reset();
  const Value counta = EvalUnder("=COUNTA(SORT(TRIMRANGE(A1:A3)))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 3.0);
}

// ---------------------------------------------------------------------------
// Errors in `array` are preserved in the output (not call-level)
// ---------------------------------------------------------------------------

TEST(BuiltinsSort, ErrorCellsParticipateInOrdering) {
  // {1, #N/A, 2} ascending -> {1, 2, #N/A}. Errors sit between Bool and
  // Blank in the ranking and are kept in the output verbatim.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(1, 0, Value::error(ErrorCode::NA));
  sheet.set_cell_value(2, 0, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  EXPECT_TRUE(v.as_array_cells()[0].is_number());
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_TRUE(v.as_array_cells()[1].is_number());
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
  EXPECT_TRUE(v.as_array_cells()[2].is_error());
  EXPECT_EQ(v.as_array_cells()[2].as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// Argument validation
// ---------------------------------------------------------------------------

TEST(BuiltinsSort, SortIndexOutOfRangeReturnsValue) {
  // 1-column array: only sort_index = 1 is valid. Index 2 -> #VALUE!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(1, 0, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A2, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, HugeSortIndexReturnsValueBeforeUnsignedConversion) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(1, 0, Value::number(2));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A2,1E300)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, SortIndexZeroReturnsValue) {
  // 1-based index, so 0 is invalid.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A1, 0)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, InvalidSortOrderReturnsValue) {
  // sort_order must be 1 or -1; 2 is rejected.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A1, 1, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, ZeroArgsRejected) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT()", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, FiveArgsRejected) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:A1, 1, 1, FALSE, FALSE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, StableSortPreservesEqualKeyOrder) {
  // Two-column input where column 1 is the key and column 2 is a marker.
  // Two rows have key=5; their markers must appear in input order after
  // sort. {5,"a"},{3,"b"},{5,"c"},{1,"d"} sorted asc -> {1,"d"},{3,"b"},
  // {5,"a"},{5,"c"}.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(5));
  sheet.set_cell_value(0, 1, Value::text("a"));
  sheet.set_cell_value(1, 0, Value::number(3));
  sheet.set_cell_value(1, 1, Value::text("b"));
  sheet.set_cell_value(2, 0, Value::number(5));
  sheet.set_cell_value(2, 1, Value::text("c"));
  sheet.set_cell_value(3, 0, Value::number(1));
  sheet.set_cell_value(3, 1, Value::text("d"));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:B4)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_text(), "d");
  EXPECT_EQ(cells[2].as_number(), 3.0);
  EXPECT_EQ(cells[3].as_text(), "b");
  EXPECT_EQ(cells[4].as_number(), 5.0);
  EXPECT_EQ(cells[5].as_text(), "a");
  EXPECT_EQ(cells[6].as_number(), 5.0);
  EXPECT_EQ(cells[7].as_text(), "c");
}

TEST(BuiltinsSort, AdmitsResultPastTheConjuredArrayCeiling) {
  // SORT permutes rows of an input the range reader already admitted under
  // `kMaxRangeExpansionCells`, so the permuted copy is bounded by
  // `kMaxDerivedArrayCells`, not by the narrower ceiling for arrays a
  // formula conjures from its arguments. 2 x 550,000 sits just past that
  // narrower ceiling (2^20 cells). FILTER / SORTBY / UNIQUE reach the same
  // materialiser, so this pins the shared seam.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(2.0));
  sheet.set_cell_value(1, 0, Value::number(1.0));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SORT(A1:B550000)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array()) << "a derived permutation must not be capped at the conjured-array ceiling";
  EXPECT_EQ(v.as_array_rows(), 550000U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  // Blanks sink to the end, so the two populated rows lead in sorted order.
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 2.0);
}

// ---------------------------------------------------------------------------
// Locale collation (dynamic-array strength)
// ---------------------------------------------------------------------------

struct CollationPair {
  const char* a;
  const char* b;
  bool sort_first_is_b;        // SORT({a;b}) puts b first
  std::uint32_t sortby_first;  // SORTBY({1;2}, {a;b}) first element
  std::uint32_t unique_rows;   // ROWS(UNIQUE({a;b}))
};

const CollationPair kMacJa[] = {
    {"ß", "ss", false, 1U, 1U},      {"ｶﾞ", "ガ", false, 1U, 1U}, {"ア", "あ", false, 1U, 1U},
    {"Ａ", "A", false, 1U, 1U},      {"①", "1", false, 1U, 1U},   {"ä", "a", true, 2U, 2U},
    {"かー", "かあ", false, 1U, 1U}, {"เก", "กา", true, 2U, 2U},
};

const CollationPair kMacEn[] = {
    {"ß", "ss", false, 1U, 1U},      {"ｶﾞ", "ガ", false, 1U, 1U}, {"ア", "あ", false, 1U, 1U},
    {"Ａ", "A", false, 1U, 1U},      {"①", "1", false, 1U, 1U},   {"ä", "a", true, 2U, 2U},
    {"かー", "かあ", false, 1U, 2U}, {"เก", "กา", true, 2U, 2U},
};

const CollationPair kMacZh[] = {
    {"ß", "ss", false, 1U, 1U},     {"ｶﾞ", "ガ", false, 1U, 1U}, {"ア", "あ", false, 1U, 2U},
    {"Ａ", "A", false, 1U, 1U},     {"①", "1", false, 1U, 1U},   {"ä", "a", true, 2U, 2U},
    {"かー", "かあ", true, 2U, 2U}, {"เก", "กา", false, 1U, 2U},
};

const CollationPair kWinJa[] = {
    {"ß", "ss", false, 1U, 1U},     {"ｶﾞ", "ガ", false, 1U, 1U}, {"ア", "あ", false, 1U, 2U},
    {"Ａ", "A", false, 1U, 1U},     {"①", "1", false, 1U, 1U},   {"ä", "a", true, 2U, 2U},
    {"かー", "かあ", true, 2U, 2U}, {"เก", "กา", false, 1U, 2U},
};

struct CollationCase {
  ExcelProfile profile;
  const CollationPair* pairs;
  std::size_t count;
};

const CollationCase kCollationCases[] = {
    {mac_365_ja_jp_profile(), kMacJa, sizeof(kMacJa) / sizeof(kMacJa[0])},
    {mac_365_en_us_profile(), kMacEn, sizeof(kMacEn) / sizeof(kMacEn[0])},
    {ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN}, kMacZh, sizeof(kMacZh) / sizeof(kMacZh[0])},
    {win_365_ja_jp_profile(), kWinJa, sizeof(kWinJa) / sizeof(kWinJa[0])},
};

// Owns what an EvalPair result points into; it lives until the next call.
struct PairEval {
  Workbook wb = Workbook::create();
  EvalState state;
  Arena parse_arena;
  Arena eval_arena;
};

Value EvalPair(const std::string& formula, ExcelProfile profile) {
  static std::unique_ptr<PairEval> last;
  last = std::make_unique<PairEval>();
  const EvalContext ctx = test::mac_context(last->wb, last->wb.sheet(0), last->state).with_excel_profile(profile);
  return EvalUnder(formula, &last->parse_arena, &last->eval_arena, ctx);
}

std::string PairArray(const CollationPair& p) {
  return std::string("{\"") + p.a + "\";\"" + p.b + "\"}";
}

TEST(BuiltinsSortCollation, FirstOfPairFollowsExcelOrder) {
  for (const CollationCase& c : kCollationCases) {
    ScopedEvalProfile scope(c.profile);
    for (std::size_t i = 0; i < c.count; ++i) {
      const CollationPair& p = c.pairs[i];
      SCOPED_TRACE(std::string(p.a) + " / " + p.b);
      const Value v = EvalPair("=SORT(" + PairArray(p) + ")", c.profile);
      ASSERT_TRUE(v.is_array());
      EXPECT_EQ(v.as_array_cells()[0].as_text(), p.sort_first_is_b ? p.b : p.a);
    }
  }
}

// Lane order with the text collated directly rather than from a precomputed key.
bool sort_lane_less(const Value& a, const Value& b, bool descending) {
  return dynamic_array::sort_lane_compare_keyed(a, nullptr, b, nullptr, descending) < 0;
}

bool sort_cell_less_asc(const Value& a, const Value& b) {
  return sort_lane_less(a, b, /*descending=*/false);
}

TEST(BuiltinsSortCollation, KeyedAndDirectComparatorsAgree) {
  for (const CollationCase& c : kCollationCases) {
    ScopedEvalProfile scope(c.profile);
    for (std::size_t i = 0; i < c.count; ++i) {
      const CollationPair& p = c.pairs[i];
      SCOPED_TRACE(std::string(p.a) + " / " + p.b);
      const Value a = Value::text(p.a);
      const Value b = Value::text(p.b);
      const std::string ka = dynamic_array::sort_text_key(a);
      const std::string kb = dynamic_array::sort_text_key(b);
      for (const bool desc : {false, true}) {
        EXPECT_EQ(sort_lane_less(a, b, desc), dynamic_array::sort_lane_compare_keyed(a, &ka, b, &kb, desc) < 0);
        EXPECT_EQ(sort_lane_less(b, a, desc), dynamic_array::sort_lane_compare_keyed(b, &kb, a, &ka, desc) < 0);
      }
      EXPECT_EQ(sort_cell_less_asc(b, a), p.sort_first_is_b);
    }
  }
}

TEST(BuiltinsSortCollation, EqualKeysStayStable) {
  ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const Value v = EvalPair("=SORT({\"ア\";\"あ\";\"ア\"})", mac_365_ja_jp_profile());
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "ア");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "あ");
  EXPECT_EQ(v.as_array_cells()[2].as_text(), "ア");
}

TEST(BuiltinsSort, ArrayIndexSortsByEveryKeyInTurn) {
  Workbook wb = Workbook::create();
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  Arena parse_arena;
  Arena eval_arena;
  struct Case {
    const char* formula;
    std::vector<double> expected;
  };
  const Case cases[] = {
      {"=SORT({1,5;2,4;1,3;2,9},{1,2},{1,-1})", {1, 5, 1, 3, 2, 9, 2, 4}},
      {"=SORT({1,5;2,4;1,3;2,9},{1;2})", {1, 3, 1, 5, 2, 4, 2, 9}},
      {"=SORT({1,5;2,4;1,3;2,9},{1,2},-1)", {2, 9, 2, 4, 1, 5, 1, 3}},
      {"=SORT({1,1,0;3,2,5},{1;2},1,TRUE)", {0, 1, 1, 5, 2, 3}},
  };
  for (const Case& c : cases) {
    const Value v = EvalUnder(c.formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << c.formula << " " << v.debug_to_string();
    ASSERT_EQ(static_cast<std::size_t>(v.as_array_rows()) * v.as_array_cols(), c.expected.size()) << c.formula;
    for (std::size_t i = 0; i < c.expected.size(); ++i) {
      EXPECT_EQ(v.as_array_cells()[i].as_number(), c.expected[i]) << c.formula << " " << i;
    }
  }
  for (const char* formula : {"=SORT({1,5;2,4},{1,2},{1,-1,1})", "=SORT({1,5;2,4},{1,3})", "=SORT({1,5;2,4},1,{1,-1})",
                              "=SORT({1,5;2,4},{1,2;2,1})", "=SORT({1,5;2,4},{1,2},{1,2})", "=SORT({3;1;2},{1;#N/A})",
                              "=SORT({1,5;2,4},{1,#N/A})", "=SORT({1,5;2,4},{1,2},{1,#N/A})"}) {
    const Value v = EvalUnder(formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

// A by_col of several elements answers its first position; the rest are #VALUE!, so the array joins to #VALUE!.
TEST(SortEval, ArrayByColAnswersItsFirstPositionOnly) {
  const std::string pair = "=SORT({1,2,3;4,5,6;7,8,9},1,-1,{TRUE,FALSE})";
  const Value v = formulon::test::EvalSource(pair);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  ASSERT_TRUE(v.as_array_cells()[0].is_number());
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 3.0);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Value);
  const std::string joined = "=TEXTJOIN(\"|\",FALSE,SORT({1,2,3;4,5,6;7,8,9},1,-1,{TRUE,FALSE}))";
  const Value j = formulon::test::EvalSource(joined);
  ASSERT_TRUE(j.is_error());
  EXPECT_EQ(j.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSort, MoreKeysThanColumnsIsAValueError) {
  using formulon::test::EvalSource;
  for (const char* src : {"=SORT({1,2;2,5;1,1;2,3},{1,1,2})", "=SORT({1,2;2,5;1,1;2,3},{1,2,1},{1,-1,1})",
                          "=SORT({3;1;2},{1,1})", "=ROWS(SORT({3;1;2},SEQUENCE(100,1,1,0)))"}) {
    EXPECT_EQ(EvalSource(src), Value::error(ErrorCode::Value)) << src;
  }
}

TEST(BuiltinsSort, AColumnNamedAgainIsIgnored) {
  const struct {
    const char* formula;
    const char* expected;
  } kCases[] = {
      {"=TEXTJOIN(\",\",,SORT({1,2;2,5;1,1;2,3},{1,1},{-1,1}))", "2,5,2,3,1,2,1,1"},
      {"=TEXTJOIN(\",\",,SORT({1,2,9;2,5,8;1,1,7;2,3,6},{1,1,2},{1,1,-1}))", "1,2,9,1,1,7,2,5,8,2,3,6"},
      {"=TEXTJOIN(\",\",,SORT({1,2;2,5;1,1;2,3},{1,1,2},{1,1,-1},TRUE))", "1,2,2,5,1,1,2,3"},
  };
  for (const auto& c : kCases) {
    EXPECT_EQ(formulon::test::EvalSource(c.formula), Value::text(c.expected)) << c.formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
