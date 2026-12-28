//
// End-to-end tests for the lazy-dispatched XLOOKUP and XMATCH functions.
// Both share the `xlookup_scan` helper in `tree_walker.cpp` that linearly
// (FirstToLast / LastToFirst) or binary-searches (BinaryAsc / BinaryDesc) a
// 1-D lookup_array using one of four match modes (Exact / Smaller / Larger
// / Wildcard).

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "eval/collation.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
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

// Parses `src` and evaluates it through the default function registry with
// no bound workbook.
Value EvalSource(std::string_view src) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, eval_arena, default_registry(), test::mac_context());
}

// Parses `src` and evaluates it against a bound workbook + current sheet.
Value EvalSourceIn(std::string_view src, const Workbook& wb, const Sheet& current) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, current, state);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// Populates column A with `keys` and column B with `values` on sheet 0.
void SeedColumnPair(Workbook& wb, std::initializer_list<Value> keys, std::initializer_list<Value> values) {
  std::uint32_t row = 0;
  auto kit = keys.begin();
  auto vit = values.begin();
  for (; kit != keys.end() && vit != values.end(); ++kit, ++vit, ++row) {
    wb.sheet(0).set_cell_value(row, 0, *kit);
    wb.sheet(0).set_cell_value(row, 1, *vit);
  }
}

TEST(BuiltinsXLookup, ArrayLiteralLookupAndReturnArrays) {
  const Value v = EvalSource("=XLOOKUP(2,{1,2,3},{10,20,30})");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 20.0);
}

// Both hosts fold full-width digits for an exact XLOOKUP (Mac and Windows ja-JP).
TEST(BuiltinsXLookup, ExactFullwidthDigitsFoldOnEveryHost) {
  const ExcelProfile profiles[] = {
      mac_365_ja_jp_profile(),
      mac_365_en_us_profile(),
      win_365_ja_jp_profile(),
      win_365_en_us_profile(),
  };

  for (const ExcelProfile& profile : profiles) {
    SCOPED_TRACE(excel_profile_id(profile));
    Workbook wb = Workbook::create();
    wb.set_excel_profile(profile);
    const Value v =
        formulon::test::EvalSourceIn("=XLOOKUP(\"１２３\",{\"123\";\"456\"},{\"hit\";\"miss\"})", wb, wb.sheet(0));
    ASSERT_TRUE(v.is_text());
    EXPECT_EQ(v.as_text(), "hit");
  }
}

TEST(BuiltinsXLookup, ArrayLookupValuePreservesVerticalAndHorizontalRangeShape) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::number(100.0), Value::number(200.0), Value::number(300.0)});
  wb.sheet(0).set_cell_value(0, 3, Value::number(20.0));  // D1
  wb.sheet(0).set_cell_value(1, 3, Value::number(10.0));  // D2
  wb.sheet(0).set_cell_value(2, 3, Value::number(99.0));  // D3
  const Value vertical = EvalSourceIn("=XLOOKUP(D1:D3,A1:A3,B1:B3,\"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(vertical.is_array()) << vertical.debug_to_string();
  EXPECT_EQ(vertical.as_array_rows(), 3U);
  EXPECT_EQ(vertical.as_array_cols(), 1U);
  EXPECT_EQ(vertical.as_array_cells()[0].as_number(), 200.0);
  EXPECT_EQ(vertical.as_array_cells()[1].as_number(), 100.0);
  ASSERT_TRUE(vertical.as_array_cells()[2].is_text());
  EXPECT_EQ(vertical.as_array_cells()[2].as_text(), "missing");

  wb.sheet(0).set_cell_value(3, 3, Value::number(30.0));  // D4
  wb.sheet(0).set_cell_value(3, 4, Value::number(10.0));  // E4
  wb.sheet(0).set_cell_value(3, 5, Value::number(20.0));  // F4
  const Value horizontal = EvalSourceIn("=XLOOKUP(D4:F4,A1:A3,B1:B3,\"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(horizontal.is_array()) << horizontal.debug_to_string();
  EXPECT_EQ(horizontal.as_array_rows(), 1U);
  EXPECT_EQ(horizontal.as_array_cols(), 3U);
  EXPECT_EQ(horizontal.as_array_cells()[0].as_number(), 300.0);
  EXPECT_EQ(horizontal.as_array_cells()[1].as_number(), 100.0);
  EXPECT_EQ(horizontal.as_array_cells()[2].as_number(), 200.0);
}

TEST(BuiltinsXLookup, TwoDimensionalArrayLookupValuePreservesRowMajorLanes) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::number(100.0), Value::number(200.0), Value::number(300.0)});

  const Value xlookup = EvalSourceIn("=XLOOKUP({30,10;99,20},A1:A3,B1:B3,\"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(xlookup.is_array()) << xlookup.debug_to_string();
  ASSERT_EQ(xlookup.as_array_rows(), 2U);
  ASSERT_EQ(xlookup.as_array_cols(), 2U);
  EXPECT_EQ(xlookup.as_array_cells()[0].as_number(), 300.0);
  EXPECT_EQ(xlookup.as_array_cells()[1].as_number(), 100.0);
  ASSERT_TRUE(xlookup.as_array_cells()[2].is_text());
  EXPECT_EQ(xlookup.as_array_cells()[2].as_text(), "missing");
  EXPECT_EQ(xlookup.as_array_cells()[3].as_number(), 200.0);

  const Value xmatch = EvalSourceIn("=XMATCH({30,10;99,20},A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(xmatch.is_array()) << xmatch.debug_to_string();
  ASSERT_EQ(xmatch.as_array_rows(), 2U);
  ASSERT_EQ(xmatch.as_array_cols(), 2U);
  EXPECT_EQ(xmatch.as_array_cells()[0].as_number(), 3.0);
  EXPECT_EQ(xmatch.as_array_cells()[1].as_number(), 1.0);
  ASSERT_TRUE(xmatch.as_array_cells()[2].is_error());
  EXPECT_EQ(xmatch.as_array_cells()[2].as_error(), ErrorCode::NA);
  EXPECT_EQ(xmatch.as_array_cells()[3].as_number(), 2.0);
}

TEST(BuiltinsXLookup, ArrayLookupValueUsesFirstCellOfMultiCellReturnSlice) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(101.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(1001.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(202.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(2002.0));
  wb.sheet(0).set_cell_value(2, 1, Value::number(303.0));
  wb.sheet(0).set_cell_value(2, 2, Value::number(3003.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(30.0));  // D1
  wb.sheet(0).set_cell_value(1, 3, Value::number(10.0));  // D2
  const Value vertical = EvalSourceIn("=XLOOKUP(D1:D2,A1:A3,B1:C3,\"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(vertical.is_array()) << vertical.debug_to_string();
  EXPECT_EQ(vertical.as_array_rows(), 2U);
  EXPECT_EQ(vertical.as_array_cols(), 1U);
  EXPECT_EQ(vertical.as_array_cells()[0].as_number(), 303.0);
  EXPECT_EQ(vertical.as_array_cells()[1].as_number(), 101.0);

  wb.sheet(0).set_cell_value(4, 0, Value::number(10.0));  // A5
  wb.sheet(0).set_cell_value(4, 1, Value::number(20.0));  // B5
  wb.sheet(0).set_cell_value(4, 2, Value::number(30.0));  // C5
  wb.sheet(0).set_cell_value(5, 0, Value::number(101.0));
  wb.sheet(0).set_cell_value(5, 1, Value::number(202.0));
  wb.sheet(0).set_cell_value(5, 2, Value::number(303.0));
  wb.sheet(0).set_cell_value(6, 0, Value::number(1001.0));
  wb.sheet(0).set_cell_value(6, 1, Value::number(2002.0));
  wb.sheet(0).set_cell_value(6, 2, Value::number(3003.0));
  wb.sheet(0).set_cell_value(3, 3, Value::number(20.0));  // D4
  wb.sheet(0).set_cell_value(3, 4, Value::number(10.0));  // E4
  const Value horizontal = EvalSourceIn("=XLOOKUP(D4:E4,A5:C5,A6:C7,\"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(horizontal.is_array()) << horizontal.debug_to_string();
  EXPECT_EQ(horizontal.as_array_rows(), 1U);
  EXPECT_EQ(horizontal.as_array_cols(), 2U);
  EXPECT_EQ(horizontal.as_array_cells()[0].as_number(), 202.0);
  EXPECT_EQ(horizontal.as_array_cells()[1].as_number(), 101.0);
}

TEST(BuiltinsXLookup, ArrayLookupReferenceBlankPromotionAndScalarControls) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));  // A1
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));  // A2
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));  // A3
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));  // B1
  // B2 intentionally remains blank.
  wb.sheet(0).set_cell_value(2, 1, Value::number(1.0));  // B3
  const Value counta = EvalSourceIn("=COUNTA(XLOOKUP(SEQUENCE(3),A1:A3,B1:B3))", wb, wb.sheet(0));
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 3.0);
  const Value count = EvalSourceIn("=COUNT(XLOOKUP(SEQUENCE(3),A1:A3,B1:B3))", wb, wb.sheet(0));
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 2.0);
  const Value nested_blank = EvalSourceIn("=ISBLANK(INDEX(XLOOKUP(SEQUENCE(3),A1:A3,B1:B3),2,1))", wb, wb.sheet(0));
  ASSERT_TRUE(nested_blank.is_boolean());
  EXPECT_TRUE(nested_blank.as_boolean());

  const Value scalar_counta = EvalSourceIn("=COUNTA(XLOOKUP(2,A1:A3,B1:B3))", wb, wb.sheet(0));
  ASSERT_TRUE(scalar_counta.is_number());
  EXPECT_EQ(scalar_counta.as_number(), 0.0);

  wb.sheet(0).set_cell_value(0, 3, Value::number(1.0));   // D1
  wb.sheet(0).set_cell_value(0, 4, Value::number(2.0));   // E1
  wb.sheet(0).set_cell_value(0, 5, Value::number(3.0));   // F1
  wb.sheet(0).set_cell_value(1, 3, Value::number(10.0));  // D2
  // E2 intentionally remains blank.
  wb.sheet(0).set_cell_value(1, 5, Value::number(30.0));   // F2
  wb.sheet(0).set_cell_value(2, 3, Value::number(100.0));  // D3
  // E3 intentionally remains blank.
  wb.sheet(0).set_cell_value(2, 5, Value::number(300.0));  // F3

  const Value multi = EvalSourceIn("=XLOOKUP(D1:F1,D1:F1,D2:F3)", wb, wb.sheet(0));
  ASSERT_TRUE(multi.is_array()) << multi.debug_to_string();
  EXPECT_EQ(multi.as_array_rows(), 1U);
  EXPECT_EQ(multi.as_array_cols(), 3U);
  EXPECT_EQ(multi.as_array_cells()[0].as_number(), 10.0);
  EXPECT_EQ(multi.as_array_cells()[2].as_number(), 30.0);
  const Value multi_nested_blank = EvalSourceIn("=ISBLANK(INDEX(XLOOKUP(D1:F1,D1:F1,D2:F3),1,2))", wb, wb.sheet(0));
  ASSERT_TRUE(multi_nested_blank.is_boolean());
  EXPECT_TRUE(multi_nested_blank.as_boolean());
  const Value scalar_slice_counta = EvalSourceIn("=COUNTA(XLOOKUP(2,D1:F1,D2:F3))", wb, wb.sheet(0));
  ASSERT_TRUE(scalar_slice_counta.is_number());
  EXPECT_EQ(scalar_slice_counta.as_number(), 0.0);

  // An array lookup's missing lane takes if_not_found only as a value: a reference of any kind (a blank
  // cell, INDEX(G1:G1,1)) is #VALUE! there, which COUNTA counts. A scalar lookup returns the reference,
  // whose blank COUNTA skips.
  const Value array_fallback_counta =
      EvalSourceIn("=COUNTA(XLOOKUP({1;2;99},A1:A3,B1:B3,INDEX(G1:G1,1)))", wb, wb.sheet(0));
  ASSERT_TRUE(array_fallback_counta.is_number());
  EXPECT_EQ(array_fallback_counta.as_number(), 3.0);
  const Value scalar_fallback_counta = EvalSourceIn("=COUNTA(XLOOKUP(99,A1:A3,B1:B3,INDEX(G1:G1,1)))", wb, wb.sheet(0));
  ASSERT_TRUE(scalar_fallback_counta.is_number());
  EXPECT_EQ(scalar_fallback_counta.as_number(), 0.0);
  const Value bare_array_fallback = EvalSourceIn("=COUNTA(XLOOKUP({1;2;99},A1:A3,B1:B3,G1))", wb, wb.sheet(0));
  ASSERT_TRUE(bare_array_fallback.is_number());
  EXPECT_EQ(bare_array_fallback.as_number(), 3.0);
  const Value bare_scalar_fallback = EvalSourceIn("=COUNTA(XLOOKUP(99,A1:A3,B1:B3,G1))", wb, wb.sheet(0));
  ASSERT_TRUE(bare_scalar_fallback.is_number());
  EXPECT_EQ(bare_scalar_fallback.as_number(), 0.0);
}

// The missing lane of an array lookup: a reference fallback (blank, number, text, INDEX) is #VALUE!, a
// value fallback (a literal, a computed result) fills the lane; a scalar lookup returns the referenced value.
TEST(BuiltinsXLookup, ArrayLaneFallbackIsAValueOnly) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));  // A1:A3 = 1,2,3
    wb.sheet(0).set_cell_value(r, 1, Value::number(static_cast<double>(r + 5)));  // B1:B3 = 5,6,7
  }
  wb.sheet(0).set_cell_value(1, 6, Value::number(9.0));  // G2
  wb.sheet(0).set_cell_value(2, 6, Value::text("t"));    // G3
  const auto lane3 = [&](const char* fallback) {
    const std::string source = std::string("=XLOOKUP({1;2;99},A1:A3,B1:B3,") + fallback + ")";
    const Value v = EvalSourceIn(source, wb, wb.sheet(0));
    EXPECT_TRUE(v.is_array()) << source;
    return v.is_array() && v.as_array_rows() == 3U ? v.as_array_cells()[2] : Value::error(ErrorCode::Name);
  };
  for (const char* reference : {"G1", "G2", "G3", "INDEX(G1:G2,2)"}) {
    const Value v = lane3(reference);
    ASSERT_TRUE(v.is_error()) << reference << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << reference;
  }
  EXPECT_EQ(lane3("9").as_number(), 9.0);
  EXPECT_EQ(lane3("G1+0").as_number(), 0.0);
  const Value scalar = EvalSourceIn("=XLOOKUP(99,A1:A3,B1:B3,G2)", wb, wb.sheet(0));
  ASSERT_TRUE(scalar.is_number());
  EXPECT_EQ(scalar.as_number(), 9.0);
}

TEST(BuiltinsXLookup, ArrayLookupValueErrorsAndTrueMissesAreIndependent) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::number(100.0), Value::number(200.0)});
  wb.sheet(0).set_cell_value(0, 3, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 3, Value::error(ErrorCode::Div0));
  wb.sheet(0).set_cell_value(2, 3, Value::number(99.0));
  const Value v = EvalSourceIn("=XLOOKUP(D1:D3,A1:A2,B1:B2,\"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 100.0);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Div0);
  ASSERT_TRUE(v.as_array_cells()[2].is_text());
  EXPECT_EQ(v.as_array_cells()[2].as_text(), "missing");
}

TEST(BuiltinsXLookup, ArrayLookupValueAllHitsDoNotEvaluateFallback) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::number(100.0), Value::number(200.0)});
  wb.sheet(0).set_cell_value(0, 3, Value::number(20.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(10.0));
  const Value v = EvalSourceIn("=XLOOKUP(D1:D2,A1:A2,B1:B2,1/0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 200.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 100.0);
}

TEST(BuiltinsXLookup, ArrayFallbackIsValueErrorOnlyInMissLanes) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::number(100.0), Value::number(200.0)});
  wb.sheet(0).set_cell_value(0, 2, Value::number(900.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(901.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(99.0));
  const Value v = EvalSourceIn("=XLOOKUP(D1:D2,A1:A2,B1:B2,C1:C2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 100.0);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, ScalarLookupArrayFallbackPreservesArrayResult) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::number(100.0), Value::number(200.0)});
  wb.sheet(0).set_cell_value(0, 2, Value::number(900.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(901.0));
  const Value v = EvalSourceIn("=XLOOKUP(99,A1:A2,B1:B2,C1:C2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 900.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 901.0);
}

// ---------------------------------------------------------------------------
// XLOOKUP
// ---------------------------------------------------------------------------

TEST(BuiltinsXLookup, ExactNumericHit) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("ten"), Value::text("twenty"), Value::text("thirty")});
  const Value v = EvalSourceIn("=XLOOKUP(20, A1:A3, B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "twenty");
}

TEST(BuiltinsXLookup, ExactTextCaseInsensitive) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::text("Apple"), Value::text("Banana"), Value::text("CHERRY")},
                 {Value::number(1.0), Value::number(2.0), Value::number(3.0)});
  const Value v = EvalSourceIn("=XLOOKUP(\"banana\", A1:A3, B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXLookup, MatchModeSmallerExactHit) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c")});
  const Value v = EvalSourceIn("=XLOOKUP(20, A1:A3, B1:B3, \"nf\", -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsXLookup, MatchModeSmallerBetweenPicksBelow) {
  // Lookup 25 against {10, 20, 30} with match_mode=-1 returns the row for 20.
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c")});
  const Value v = EvalSourceIn("=XLOOKUP(25, A1:A3, B1:B3, \"nf\", -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsXLookup, MatchModeSmallerBelowFirstReturnsIfNotFound) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c")});
  const Value v = EvalSourceIn("=XLOOKUP(5, A1:A3, B1:B3, \"nf\", -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "nf");
}

TEST(BuiltinsXLookup, MatchModeLargerExactHit) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c")});
  const Value v = EvalSourceIn("=XLOOKUP(20, A1:A3, B1:B3, \"nf\", 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsXLookup, MatchModeLargerBetweenPicksAbove) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c")});
  const Value v = EvalSourceIn("=XLOOKUP(25, A1:A3, B1:B3, \"nf\", 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "c");
}

TEST(BuiltinsXLookup, MatchModeLargerAboveLastReturnsIfNotFound) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c")});
  const Value v = EvalSourceIn("=XLOOKUP(99, A1:A3, B1:B3, \"nf\", 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "nf");
}

TEST(BuiltinsXLookup, WildcardStar) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::text("Banana"), Value::text("Apple"), Value::text("Apricot")},
                 {Value::number(100.0), Value::number(200.0), Value::number(300.0)});
  // "A*" matches "Apple" first.
  const Value v = EvalSourceIn("=XLOOKUP(\"A*\", A1:A3, B1:B3, \"nf\", 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 200.0);
}

TEST(BuiltinsXLookup, WildcardQuestion) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::text("cab"), Value::text("ab"), Value::text("abc")},
                 {Value::number(1.0), Value::number(2.0), Value::number(3.0)});
  // "?b" matches the first 2-char string whose 2nd char is 'b' -> "ab".
  const Value v = EvalSourceIn("=XLOOKUP(\"?b\", A1:A3, B1:B3, \"nf\", 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXLookup, WildcardEscapeLiteralStar) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::text("x"), Value::text("*"), Value::text("y")},
                 {Value::number(1.0), Value::number(2.0), Value::number(3.0)});
  // "~*" should match the literal "*" only.
  const Value v = EvalSourceIn("=XLOOKUP(\"~*\", A1:A3, B1:B3, \"nf\", 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXLookup, WildcardEscapeLiteralMissesNonLiteralText) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::text("x"), Value::text("**"), Value::text("star")},
                 {Value::number(1.0), Value::number(2.0), Value::number(3.0)});
  const Value v = EvalSourceIn("=XLOOKUP(\"~*\", A1:A3, B1:B3, \"nf\", 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text()) << v.debug_to_string();
  EXPECT_EQ(v.as_text(), "nf");
}

TEST(BuiltinsXLookup, WildcardEscapeLiteralQuestionReverseSearch) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::text("?"), Value::text("x"), Value::text("?")},
                 {Value::number(1.0), Value::number(2.0), Value::number(3.0)});
  const Value v = EvalSourceIn("=XLOOKUP(\"~?\", A1:A3, B1:B3, \"nf\", 2, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsXLookup, SearchModeReverseDuplicates) {
  // {10, 20, 20, 30} — forward scan hits row 2, reverse scan hits row 3.
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("a"), Value::text("b1"), Value::text("b2"), Value::text("c")});
  const Value fwd = EvalSourceIn("=XLOOKUP(20, A1:A4, B1:B4, \"nf\", 0, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(fwd.is_text());
  EXPECT_EQ(fwd.as_text(), "b1");
  const Value rev = EvalSourceIn("=XLOOKUP(20, A1:A4, B1:B4, \"nf\", 0, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(rev.is_text());
  EXPECT_EQ(rev.as_text(), "b2");
}

TEST(BuiltinsXLookup, OmittedModesUseDefaultAndExplicitReverseFindsLastDuplicate) {
  // With all optional slots omitted, the default forward search finds the
  // first duplicate. Supplying only search_mode=-1 finds the last duplicate.
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(20.0), Value::number(20.0), Value::number(30.0)},
                 {Value::text("first"), Value::text("last"), Value::text("other")});
  const Value default_search = EvalSourceIn("=XLOOKUP(20, A1:A3, B1:B3,,,)", wb, wb.sheet(0));
  ASSERT_TRUE(default_search.is_text()) << default_search.debug_to_string();
  EXPECT_EQ(default_search.as_text(), "first");
  const Value reverse_search = EvalSourceIn("=XLOOKUP(20, A1:A3, B1:B3,,,-1)", wb, wb.sheet(0));
  ASSERT_TRUE(reverse_search.is_text()) << reverse_search.debug_to_string();
  EXPECT_EQ(reverse_search.as_text(), "last");
}

TEST(BuiltinsXLookup, SearchModeBinaryAscExactHit) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0), Value::number(40.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c"), Value::text("d")});
  const Value v = EvalSourceIn("=XLOOKUP(30, A1:A4, B1:B4, \"nf\", 0, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "c");
}

TEST(BuiltinsXLookup, SearchModeBinaryAscSmaller) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0), Value::number(40.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c"), Value::text("d")});
  // Lookup 25 with match_mode=-1, binary ascending -> "b" (for key 20).
  const Value v = EvalSourceIn("=XLOOKUP(25, A1:A4, B1:B4, \"nf\", -1, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsXLookup, SearchModeBinaryAscLarger) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0), Value::number(30.0), Value::number(40.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c"), Value::text("d")});
  // Lookup 25 with match_mode=1, binary ascending -> "c" (for key 30).
  const Value v = EvalSourceIn("=XLOOKUP(25, A1:A4, B1:B4, \"nf\", 1, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "c");
}

TEST(BuiltinsXLookup, SearchModeBinaryDescExactHit) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(40.0), Value::number(30.0), Value::number(20.0), Value::number(10.0)},
                 {Value::text("a"), Value::text("b"), Value::text("c"), Value::text("d")});
  const Value v = EvalSourceIn("=XLOOKUP(30, A1:A4, B1:B4, \"nf\", 0, -2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsXLookup, IfNotFoundDefaultIsNa) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::text("a"), Value::text("b")});
  const Value v = EvalSourceIn("=XLOOKUP(99, A1:A2, B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsXLookup, IfNotFoundCustomScalar) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::text("a"), Value::text("b")});
  const Value v = EvalSourceIn("=XLOOKUP(99, A1:A2, B1:B2, \"missing\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "missing");
}

TEST(BuiltinsXLookup, IfNotFoundNotEvaluatedOnHit) {
  // 1/0 lives in the if_not_found slot; on a hit it must NOT be evaluated,
  // so no #DIV/0! should leak through.
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0), Value::number(20.0)}, {Value::text("a"), Value::text("b")});
  const Value v = EvalSourceIn("=XLOOKUP(10, A1:A2, B1:B2, 1/0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_EQ(v.as_text(), "a");
}

TEST(BuiltinsXLookup, InvalidMatchModeIsValueError) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0)}, {Value::text("a")});
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(10, A1:A1, B1:B1, \"nf\", 5)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, InvalidSearchModeIsValueError) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0)}, {Value::text("a")});
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(10, A1:A1, B1:B1, \"nf\", 0, 0)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, TwoDimensionalLookupArrayIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(4.0));
  wb.sheet(0).set_cell_value(0, 2, Value::text("r1"));
  wb.sheet(0).set_cell_value(1, 2, Value::text("r2"));
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(1, A1:B2, C1:C2)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, MultiColumnReturnSpillsMatchedRow) {
  // Vertical lookup on A1:A3, multi-column return B1:D3 -> matched row
  // spills across all three return columns.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  for (std::uint32_t r = 0; r < 3; ++r) {
    wb.sheet(0).set_cell_value(r, 1, Value::number(static_cast<double>(r * 10 + 1)));  // B
    wb.sheet(0).set_cell_value(r, 2, Value::number(static_cast<double>(r * 10 + 2)));  // C
    wb.sheet(0).set_cell_value(r, 3, Value::number(static_cast<double>(r * 10 + 3)));  // D
  }
  const Value v = EvalSourceIn("=XLOOKUP(20, A1:A3, B1:D3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 11.0);  // B2
  EXPECT_EQ(cells[1].as_number(), 12.0);  // C2
  EXPECT_EQ(cells[2].as_number(), 13.0);  // D2
}

TEST(BuiltinsXLookup, MultiRowReturnSpillsMatchedColumn) {
  // Horizontal lookup on A1:C1, multi-row return A2:C4 -> matched column
  // spills across all three return rows.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(20.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(30.0));
  for (std::uint32_t r = 1; r < 4; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(static_cast<double>(r * 100 + 1)));
    wb.sheet(0).set_cell_value(r, 1, Value::number(static_cast<double>(r * 100 + 2)));
    wb.sheet(0).set_cell_value(r, 2, Value::number(static_cast<double>(r * 100 + 3)));
  }
  const Value v = EvalSourceIn("=XLOOKUP(20, A1:C1, A2:C4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 102.0);  // row2 col B (match col=1)
  EXPECT_EQ(cells[1].as_number(), 202.0);  // row3 col B
  EXPECT_EQ(cells[2].as_number(), 302.0);  // row4 col B
}

TEST(BuiltinsXLookup, MultiColumnReturnAxisMismatchIsValueError) {
  // Vertical lookup length 3 but return_array has 2 rows -> #VALUE!.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(4.0));
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(20, A1:A3, B1:C2)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, RowLookupWithRowReturn) {
  // Both arrays are rows of length 3; lookup column orientation is flipped
  // but flat-index translation still picks the right cell.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(20.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(30.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("a"));
  wb.sheet(0).set_cell_value(1, 1, Value::text("b"));
  wb.sheet(0).set_cell_value(1, 2, Value::text("c"));
  const Value v = EvalSourceIn("=XLOOKUP(20, A1:C1, A2:C2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsXLookup, ReturnArraySizeMismatchIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("a"));
  wb.sheet(0).set_cell_value(1, 1, Value::text("b"));
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(10, A1:A3, B1:B2)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, CrossSheetRanges) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  wb.sheet(1).set_cell_value(0, 0, Value::text("alpha"));
  wb.sheet(1).set_cell_value(1, 0, Value::text("beta"));
  wb.sheet(1).set_cell_value(2, 0, Value::text("gamma"));
  wb.sheet(1).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(1).set_cell_value(2, 1, Value::number(3.0));
  const Value v = EvalSourceIn("=XLOOKUP(\"beta\", Data!A1:A3, Data!B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXLookup, LookupValueErrorPropagates) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0)}, {Value::text("a")});
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(#DIV/0!, A1:A1, B1:B1)", wb, wb.sheet(0)).as_error(), ErrorCode::Div0);
}

TEST(BuiltinsXLookup, ReturnCellErrorIsForwarded) {
  // The return cell contains #DIV/0!; XLOOKUP must propagate it unchanged.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(0, 1, Value::error(ErrorCode::Div0));
  const Value v = EvalSourceIn("=XLOOKUP(10, A1:A1, B1:B1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsXLookup, ArityTooFewIsValueError) {
  EXPECT_EQ(EvalSource("=XLOOKUP(1)").as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSource("=XLOOKUP(1, 2)").as_error(), ErrorCode::Value);
}

TEST(BuiltinsXLookup, ArityTooManyIsValueError) {
  Workbook wb = Workbook::create();
  SeedColumnPair(wb, {Value::number(10.0)}, {Value::text("a")});
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(10, A1:A1, B1:B1, \"nf\", 0, 1, 99)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// XMATCH
// ---------------------------------------------------------------------------

TEST(BuiltinsXMatch, ExactNumeric) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  const Value v = EvalSourceIn("=XMATCH(20, A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXMatch, ArrayLookupValuePreservesShapeAndErrors) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(20.0));
  wb.sheet(0).set_cell_value(1, 3, Value::error(ErrorCode::Div0));
  wb.sheet(0).set_cell_value(2, 3, Value::number(99.0));
  const Value vertical = EvalSourceIn("=XMATCH(D1:D3,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(vertical.is_array()) << vertical.debug_to_string();
  EXPECT_EQ(vertical.as_array_rows(), 3U);
  EXPECT_EQ(vertical.as_array_cols(), 1U);
  EXPECT_EQ(vertical.as_array_cells()[0].as_number(), 2.0);
  ASSERT_TRUE(vertical.as_array_cells()[1].is_error());
  EXPECT_EQ(vertical.as_array_cells()[1].as_error(), ErrorCode::Div0);
  ASSERT_TRUE(vertical.as_array_cells()[2].is_error());
  EXPECT_EQ(vertical.as_array_cells()[2].as_error(), ErrorCode::NA);

  const Value literal = EvalSourceIn("=XMATCH({30;10},A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(literal.is_array()) << literal.debug_to_string();
  EXPECT_EQ(literal.as_array_rows(), 2U);
  EXPECT_EQ(literal.as_array_cols(), 1U);
  EXPECT_EQ(literal.as_array_cells()[0].as_number(), 3.0);
  EXPECT_EQ(literal.as_array_cells()[1].as_number(), 1.0);
}

TEST(BuiltinsXMatch, ExactTextCaseInsensitive) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Apple"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("Banana"));
  const Value v = EvalSourceIn("=XMATCH(\"APPLE\", A1:A2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsXMatch, SmallerBetweenPicksBelow) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  const Value v = EvalSourceIn("=XMATCH(25, A1:A3, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXMatch, LargerBetweenPicksAbove) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  const Value v = EvalSourceIn("=XMATCH(25, A1:A3, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsXMatch, WildcardMode) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("banana"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("apple"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("apricot"));
  const Value v = EvalSourceIn("=XMATCH(\"ap*\", A1:A3, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXMatch, ReverseSearchDuplicates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(30.0));
  const Value fwd = EvalSourceIn("=XMATCH(20, A1:A4, 0, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(fwd.is_number());
  EXPECT_EQ(fwd.as_number(), 2.0);
  const Value rev = EvalSourceIn("=XMATCH(20, A1:A4, 0, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(rev.is_number());
  EXPECT_EQ(rev.as_number(), 3.0);
}

TEST(BuiltinsXMatch, OmittedModesUseDefaultAndExplicitReverseFindsLastDuplicate) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  const Value default_search = EvalSourceIn("=XMATCH(20, A1:A3,,)", wb, wb.sheet(0));
  ASSERT_TRUE(default_search.is_number()) << default_search.debug_to_string();
  EXPECT_EQ(default_search.as_number(), 1.0);
  const Value reverse_search = EvalSourceIn("=XMATCH(20, A1:A3,,-1)", wb, wb.sheet(0));
  ASSERT_TRUE(reverse_search.is_number()) << reverse_search.debug_to_string();
  EXPECT_EQ(reverse_search.as_number(), 2.0);
}

TEST(BuiltinsXMatch, BinaryAscExactHit) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(40.0));
  const Value v = EvalSourceIn("=XMATCH(30, A1:A4, 0, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsXMatch, BinaryDescExactHit) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(40.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=XMATCH(30, A1:A4, 0, -2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXMatch, NoMatchIsNa) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  const Value v = EvalSourceIn("=XMATCH(99, A1:A2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsXMatch, InvalidMatchModeIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  EXPECT_EQ(EvalSourceIn("=XMATCH(10, A1:A1, 7)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXMatch, InvalidSearchModeIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  EXPECT_EQ(EvalSourceIn("=XMATCH(10, A1:A1, 0, 3)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXMatch, TwoDimensionalArrayIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(4.0));
  EXPECT_EQ(EvalSourceIn("=XMATCH(1, A1:B2)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXMatch, CrossSheet) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  wb.sheet(1).set_cell_value(0, 0, Value::text("alpha"));
  wb.sheet(1).set_cell_value(1, 0, Value::text("beta"));
  wb.sheet(1).set_cell_value(2, 0, Value::text("gamma"));
  const Value v = EvalSourceIn("=XMATCH(\"gamma\", Data!A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsXMatch, ArityTooFewIsValueError) {
  EXPECT_EQ(EvalSource("=XMATCH(1)").as_error(), ErrorCode::Value);
}

TEST(BuiltinsXMatch, LookupValueErrorPropagates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  EXPECT_EQ(EvalSourceIn("=XMATCH(#DIV/0!, A1:A1)", wb, wb.sheet(0)).as_error(), ErrorCode::Div0);
}

// match_mode 3 searches each cell's text for the lookup value as a
// case-sensitive regular expression.
TEST(BuiltinsXMatch, RegexModeSearchesCellText) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("xabcx"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("abc"));
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"a.c\",A1:A2,3)", wb, wb.sheet(0)).as_number(), 1.0);
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"^a.c$\",A1:A2,3)", wb, wb.sheet(0)).as_number(), 2.0);
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"b\",A1:A2,3,-1)", wb, wb.sheet(0)).as_number(), 2.0);
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"\",A1:A2,3)", wb, wb.sheet(0)).as_number(), 1.0);
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"z\",A1:A2,3)", wb, wb.sheet(0)).as_error(), ErrorCode::NA);
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"(\",A1:A2,3)", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
}

TEST(BuiltinsXMatch, RegexModeIsCaseSensitive) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("ABC"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("abc"));
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"abc\",A1:A2,3)", wb, wb.sheet(0)).as_number(), 2.0);
}

TEST(BuiltinsXMatch, RegexModeMatchesNumbersAndBooleansByText) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(123.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("x123"));
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"12\",A1:A2,3)", wb, wb.sheet(0)).as_number(), 1.0);
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("42"));
  EXPECT_EQ(EvalSourceIn("=XMATCH(42,A1:A2,3)", wb, wb.sheet(0)).as_number(), 2.0);
  wb.sheet(0).set_cell_value(0, 0, Value::boolean(true));
  wb.sheet(0).set_cell_value(1, 0, Value::text("TRUE"));
  EXPECT_EQ(EvalSourceIn("=XMATCH(\"TRUE\",A1:A2,3)", wb, wb.sheet(0)).as_number(), 1.0);
}

TEST(BuiltinsXLookup, RegexModeReturnsTheMatchedRow) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("xabcx"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("abc"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(\"a.c\",A1:A2,B1:B2,\"none\",3)", wb, wb.sheet(0)).as_number(), 1.0);
  EXPECT_EQ(EvalSourceIn("=XLOOKUP(\"z\",A1:A2,B1:B2,,3)", wb, wb.sheet(0)).as_error(), ErrorCode::NA);
}

// The regex scan stops at the first cell, in search order, that either matches
// or exhausts the match limit; exhaustion is REGEXTEST's #VALUE!, which
// if_not_found does not mask. "aa" matches `^(a+)+$`; 30 a's plus "!" exhausts.
constexpr const char* kExhausting = "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaa!";  // 30 a's

Value RegexScan(const std::string& formula) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text(kExhausting));
  wb.sheet(0).set_cell_value(1, 0, Value::text("aa"));
  wb.sheet(0).set_cell_value(0, 1, Value::text("bb"));
  wb.sheet(0).set_cell_value(1, 1, Value::text(kExhausting));
  wb.sheet(0).set_cell_value(0, 2, Value::text("aa"));
  wb.sheet(0).set_cell_value(1, 2, Value::text(kExhausting));
  wb.sheet(0).set_cell_value(0, 3, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(20.0));
  return EvalSourceIn(formula, wb, wb.sheet(0));
}

void ExpectValueError(const std::string& formula) {
  const Value v = RegexScan(formula);
  ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
}

void ExpectNumber(const std::string& formula, double want) {
  const Value v = RegexScan(formula);
  ASSERT_TRUE(v.is_number()) << formula << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_number(), want) << formula;
}

TEST(BuiltinsXMatch, RegexExhaustionBeforeTheMatchIsValueError) {
  ExpectValueError("=XMATCH(\"^(a+)+$\",A1,3)");
  ExpectValueError("=XMATCH(\"^(a+)+$\",A1:A2,3)");
  ExpectValueError("=XLOOKUP(\"^(a+)+$\",A1:A2,D1:D2,,3)");
  ExpectValueError("=XLOOKUP(\"^(a+)+$\",A1:A2,D1:D2,\"nf\",3)");
}

TEST(BuiltinsXMatch, RegexNonMatchBeforeExhaustionIsValueError) {
  ExpectValueError("=XMATCH(\"^(a+)+$\",B1:B2,3)");
}

TEST(BuiltinsXMatch, RegexMatchBeforeExhaustionReturnsTheMatch) {
  ExpectNumber("=XMATCH(\"^(a+)+$\",C1:C2,3)", 1.0);
  ExpectNumber("=XLOOKUP(\"^(a+)+$\",C1:C2,D1:D2,,3)", 10.0);
}

TEST(BuiltinsXMatch, RegexReverseSearchReachesTheMatchFirst) {
  ExpectNumber("=XMATCH(\"^(a+)+$\",A1:A2,3,-1)", 2.0);
  ExpectNumber("=XLOOKUP(\"^(a+)+$\",A1:A2,D1:D2,,3,-1)", 20.0);
}

// ---- text collation ----

Value EvalWithProfile(const std::string& formula, ExcelProfile profile) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(formula, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << formula;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  EvalState state;
  const EvalContext ctx = test::context_with_profile(wb, wb.sheet(0), state, profile);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// `want` is the 1-based hit (2) or 0 for #N/A.
::testing::AssertionResult ExpectHit(const Value& v, int want) {
  if (want == 0) {
    if (v.is_error() && v.as_error() == ErrorCode::NA) {
      return ::testing::AssertionSuccess();
    }
    return ::testing::AssertionFailure() << "expected #N/A, got " << v.debug_to_string();
  }
  if (v.is_number() && v.as_number() == static_cast<double>(want)) {
    return ::testing::AssertionSuccess();
  }
  return ::testing::AssertionFailure() << "expected " << want << ", got " << v.debug_to_string();
}

struct XLookupRow {
  const char* a;
  const char* b;
  int want;
};

const XLookupRow kXLookupMacJa[] = {
    {"ß", "ss", 2},      {"ĳ", "ij", 2},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 2}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 2}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 2},      {"เก", "กา", 0},
    {"かゝ", "かか", 2}, {"ガ", "ｶﾞ", 2},
};

const XLookupRow kXLookupMacEn[] = {
    {"ß", "ss", 2},      {"ĳ", "ij", 2},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 0}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 2}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 0},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 2},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 2},
};

const XLookupRow kXLookupMacZhCn[] = {
    {"ß", "ss", 2},      {"ĳ", "ij", 2},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 0}, {"ア", "あ", 0}, {"ヴ", "ゔ", 0}, {"かー", "かあ", 0}, {"Ⅰ", "i", 0},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 2}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 2},  {"ss", "ß", 2},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 2},
};

TEST(BuiltinsXLookupCollation, MacJaFixture) {
  const ExcelProfile profile = mac_365_ja_jp_profile();
  ScopedEvalProfile scope(profile);
  for (const XLookupRow& r : kXLookupMacJa) {
    const Value v = EvalWithProfile(
        std::string("=XLOOKUP(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"},{1;2})"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsXLookupCollation, MacEnFixture) {
  const ExcelProfile profile = mac_365_en_us_profile();
  ScopedEvalProfile scope(profile);
  for (const XLookupRow& r : kXLookupMacEn) {
    const Value v = EvalWithProfile(
        std::string("=XLOOKUP(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"},{1;2})"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsXLookupCollation, MacZhCnFixture) {
  const ExcelProfile profile = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
  ScopedEvalProfile scope(profile);
  for (const XLookupRow& r : kXLookupMacZhCn) {
    const Value v = EvalWithProfile(
        std::string("=XLOOKUP(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"},{1;2})"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

struct XMatchRow {
  const char* a;
  const char* b;
  int want;
};

const XMatchRow kXMatchMacJa[] = {
    {"ß", "ss", 2},      {"ĳ", "ij", 2},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 2}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 2}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 2},      {"เก", "กา", 0},
    {"かゝ", "かか", 2}, {"ガ", "ｶﾞ", 2},
};

const XMatchRow kXMatchMacEn[] = {
    {"ß", "ss", 2},      {"ĳ", "ij", 2},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 0}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 2}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 0},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 2},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 2},
};

const XMatchRow kXMatchMacZhCn[] = {
    {"ß", "ss", 2},      {"ĳ", "ij", 2},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 0}, {"ア", "あ", 0}, {"ヴ", "ゔ", 0}, {"かー", "かあ", 0}, {"Ⅰ", "i", 0},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 2}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 2},  {"ss", "ß", 2},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 2},
};

TEST(BuiltinsXMatchCollation, MacJaFixture) {
  const ExcelProfile profile = mac_365_ja_jp_profile();
  ScopedEvalProfile scope(profile);
  for (const XMatchRow& r : kXMatchMacJa) {
    const Value v = EvalWithProfile(
        std::string("=XMATCH(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"})"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsXMatchCollation, MacEnFixture) {
  const ExcelProfile profile = mac_365_en_us_profile();
  ScopedEvalProfile scope(profile);
  for (const XMatchRow& r : kXMatchMacEn) {
    const Value v = EvalWithProfile(
        std::string("=XMATCH(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"})"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsXMatchCollation, MacZhCnFixture) {
  const ExcelProfile profile = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
  ScopedEvalProfile scope(profile);
  for (const XMatchRow& r : kXMatchMacZhCn) {
    const Value v = EvalWithProfile(
        std::string("=XMATCH(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"})"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsXLookupCollation, WindowsJaFixture) {
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("ｶﾞ",{"zz";"ガ"},{1;2}))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XLOOKUP("ｶﾞ",{"zz";"ガ"},{1;2}))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("Ａ",{"zz";"A"},{1;2}))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XLOOKUP("Ａ",{"zz";"A"},{1;2}))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("ア",{"zz";"あ"},{1;2}))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=XLOOKUP("ア",{"zz";"あ"},{1;2}))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("ae",{"zz";"æ"},{1;2}))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XLOOKUP("ae",{"zz";"æ"},{1;2}))";
  }
}

TEST(BuiltinsXLookupCollation, WildcardMode) {
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("a*",{"zz";"ABC"},{1;2},0,2))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XLOOKUP("a*",{"zz";"ABC"},{1;2},0,2))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("a~*",{"zz";"A*"},{1;2},0,2))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XLOOKUP("a~*",{"zz";"A*"},{1;2},0,2))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("Ａ",{"zz";"A"},{1;2},0,2))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XLOOKUP("Ａ",{"zz";"A"},{1;2},0,2))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XLOOKUP("a*",{"zz";"ABC"},{1;2}))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=XLOOKUP("a*",{"zz";"ABC"},{1;2}))";
  }
}

TEST(BuiltinsXLookupCollation, WildcardModePreservesProfileFolding) {
  const ExcelProfile profiles[] = {
      mac_365_ja_jp_profile(),
      mac_365_en_us_profile(),
      win_365_ja_jp_profile(),
      win_365_en_us_profile(),
  };
  for (const ExcelProfile& profile : profiles) {
    SCOPED_TRACE(excel_profile_id(profile));
    const Value v = EvalWithProfile(R"(=XLOOKUP("a*",{"zz";"ABC"},{1;2},0,2))", profile);
    EXPECT_TRUE(ExpectHit(v, 2));
  }

  // Mac lookup folding turns full-width ASCII into ASCII before wildcard
  // matching; the Windows profile intentionally preserves that distinction.
  const Value mac_fullwidth = EvalWithProfile(R"(=XLOOKUP("Ａ*",{"zz";"ABC"},{1;2},,2))", mac_365_ja_jp_profile());
  EXPECT_TRUE(ExpectHit(mac_fullwidth, 2));
  const Value win_fullwidth = EvalWithProfile(R"(=XLOOKUP("Ａ*",{"zz";"ABC"},{1;2},,2))", win_365_ja_jp_profile());
  EXPECT_TRUE(ExpectHit(win_fullwidth, 0));

  // A wildcard pattern folds one code point at a time, so a half-width
  // voicing mark is never composed onto its base: `ｶﾞ*` misses `ガラス`.
  for (const ExcelProfile& profile : profiles) {
    SCOPED_TRACE(excel_profile_id(profile));
    const Value kana = EvalWithProfile(R"(=XLOOKUP("ｶﾞ*",{"zz";"ガラス"},{1;2},,2))", profile);
    EXPECT_TRUE(ExpectHit(kana, 0));
  }
}

TEST(BuiltinsXMatchCollation, BinarySearchUsesDynamicOrder) {
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XMATCH("b",{"a";"b";"c"},0,2))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XMATCH("b",{"a";"b";"c"},0,2))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XMATCH("B",{"a";"b";"c"},0,2))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=XMATCH("B",{"a";"b";"c"},0,2))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=XMATCH("Ａ",{"A";"b";"c"},0,2))", p);
    EXPECT_TRUE(ExpectHit(v, 1)) << R"(=XMATCH("Ａ",{"A";"b";"c"},0,2))";
  }
}

TEST(BuiltinsXMatch, WildcardEscapeLiteralMissAndReverseHit) {
  const Value miss = EvalSource(R"(=XMATCH("~*",{"x";"**"},2))");
  EXPECT_EQ(miss.as_error(), ErrorCode::NA) << miss.debug_to_string();

  const Value hit = EvalSource(R"(=XMATCH("~?",{"?";"x";"?"},2,-1))");
  ASSERT_TRUE(hit.is_number()) << hit.debug_to_string();
  EXPECT_EQ(hit.as_number(), 3.0);
}

TEST(BuiltinsXMatch, WildcardModeKeepsNonTextLookupKinds) {
  const Value number = EvalSource(R"(=XMATCH(0,{"text";0;FALSE},2))");
  ASSERT_TRUE(number.is_number());
  EXPECT_EQ(number.as_number(), 2.0);
  const Value boolean = EvalSource(R"(=XMATCH(TRUE,{1;FALSE;TRUE},2,-1))");
  ASSERT_TRUE(boolean.is_number());
  EXPECT_EQ(boolean.as_number(), 3.0);
}

TEST(BuiltinsXLookup, BinarySearchOnDuplicateRunLandsOnProbedEqual) {
  const Value v = EvalSource("=XMATCH(1,{5,5,5,1,1,1,9,9,9},0,2)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsXLookup, BinarySearchOrdersNumberTextBoolean) {
  const Value v = EvalSource("=XMATCH(\"b\",{1,\"a\",\"b\",\"c\",TRUE},0,2)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsXLookup, BinarySearchUnsortedNextSmallerTakesLowerBound) {
  const Value v = EvalSource("=XMATCH(6,{5,3,9,1,7},-1,2)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsXLookup, ErrorCellsRankAboveBooleansByErrorType) {
  const Value next = EvalSource("=XMATCH(95,{10,#VALUE!,30,#DIV/0!,50,#N/A,60,70},1,1)");
  ASSERT_TRUE(next.is_number()) << next.debug_to_string();
  EXPECT_EQ(next.as_number(), 4.0);
  const Value order = EvalSource("=XMATCH(80,{#N/A,#NUM!,#NAME?,#REF!,#VALUE!,#DIV/0!,#NULL!,10},1,1)");
  ASSERT_TRUE(order.is_number()) << order.debug_to_string();
  EXPECT_EQ(order.as_number(), 7.0);
}

TEST(BuiltinsXLookup, NextLargerResultCanBeAnErrorCell) {
  const Value v = EvalSource("=XLOOKUP(95,{#N/A,20,30,40,50,60,70,80},{#N/A,20,30,40,50,60,70,80},\"nf\",1,1)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// The return_array is read only at the hit, yet every one of its cells stays a
// dependency: a change to a cell the lookup did not hit still recalcs it, and
// a later hit there reads the new value.
TEST(XlookupRecalc, NonHitReturnCellChangeRecalcsTheLookup) {
  Workbook wb = Workbook::create();
  const char* const keys[] = {"a", "b", "c"};
  for (std::uint32_t r = 0; r < 3U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 0U, Value::text(keys[r]))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(r + 1.0))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=XLOOKUP(\"b\",A1:A3,B1:B3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const auto d1 = [&wb]() {
    const Cell* cell = wb.sheet(0U).cell_at(0U, 3U);
    return cell == nullptr ? Value::blank() : cell->cached_value;
  };
  ASSERT_TRUE(d1().is_number());
  EXPECT_EQ(d1().as_number(), 2.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 1U, Value::number(30.0))));
  const auto non_hit = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(non_hit));
  EXPECT_EQ(non_hit.value().cells_evaluated, 1U);
  EXPECT_EQ(d1().as_number(), 2.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::text("x"))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 0U, Value::text("b"))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(d1().is_number());
  EXPECT_EQ(d1().as_number(), 30.0);
}

// A missed lane of an array lookup takes the top-left element of an array if_not_found; a scalar lookup returns the
// array whole.
TEST(BuiltinsXLookup, ArrayLaneTakesTheTopLeftOfAnArrayFallback) {
  struct Row {
    const char* lookup;
    std::uint32_t rows;
    std::uint32_t cols;
    double first;
    double second;
  };
  for (const Row& row :
       {Row{"{3;7}", 2U, 1U, 20.0, 70.0}, Row{"{3,7}", 1U, 2U, 20.0, 70.0}, Row{"{7,3}", 1U, 2U, 70.0, 20.0},
        Row{"{7,9}", 1U, 2U, 70.0, 70.0}, Row{"7", 1U, 2U, 70.0, 80.0}}) {
    const std::string formula = std::string("=XLOOKUP(") + row.lookup + ",{1;3;5},{10;20;30},{70,80})";
    const Value v = formulon::test::EvalSource(formula);
    ASSERT_TRUE(v.is_array()) << formula;
    ASSERT_EQ(v.as_array_rows(), row.rows) << formula;
    ASSERT_EQ(v.as_array_cols(), row.cols) << formula;
    ASSERT_TRUE(v.as_array_cells()[0].is_number() && v.as_array_cells()[1].is_number()) << formula;
    EXPECT_EQ(v.as_array_cells()[0].as_number(), row.first) << formula;
    EXPECT_EQ(v.as_array_cells()[1].as_number(), row.second) << formula;
  }
}

// An array lookup_value broadcasts with an array match_mode or search_mode; each pair is its own lookup.
TEST(BuiltinsXLookup, ArrayLookupBroadcastsWithArrayModes) {
  struct Row {
    const char* formula;
    std::vector<double> cells;
  };
  for (const Row& row : {Row{"=XLOOKUP({4;2},{1;3;5},{10;20;30},0,{-1,1})", {20.0, 30.0, 10.0, 20.0}},
                         Row{"=XMATCH({4;2},{1;3;5},{-1,1})", {2.0, 3.0, 1.0, 2.0}},
                         Row{"=XLOOKUP({3,9},{3;1;3},{10;20;30},{70,80},0,{1;-1})", {10.0, 70.0, 30.0, 70.0}}}) {
    const std::string formula = row.formula;
    const Value v = formulon::test::EvalSource(formula);
    ASSERT_TRUE(v.is_array()) << formula;
    ASSERT_EQ(v.as_array_rows(), 2U) << formula;
    ASSERT_EQ(v.as_array_cols(), 2U) << formula;
    for (std::size_t i = 0; i < row.cells.size(); ++i) {
      ASSERT_TRUE(v.as_array_cells()[i].is_number()) << formula << " " << i;
      EXPECT_EQ(v.as_array_cells()[i].as_number(), row.cells[i]) << formula << " " << i;
    }
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
