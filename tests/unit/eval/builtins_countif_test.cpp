//
// End-to-end tests for the conditional aggregators COUNTIF, SUMIF, and
// AVERAGEIF. All three route through the lazy dispatch table in
// `tree_walker.cpp` because their first argument must be seen as AST so a
// single-cell `Ref` can be promoted to a 1-cell range, and because SUMIF /
// AVERAGEIF need a parallel second-range iteration shape that the eager
// `accepts_ranges` path does not provide.

#include <cstdint>
#include <initializer_list>
#include <string>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Parses `src` and evaluates it through the default function registry with
// no bound workbook. Each call resets the shared arenas to avoid
// cross-test contamination.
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
  return evaluate(*root, eval_arena);
}

// Parses `src` and evaluates it against a bound workbook + current sheet.
// Used by every range-integration test below.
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
  const EvalContext ctx = test::workbook_context(wb, current, state);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// ---------------------------------------------------------------------------
// COUNTIF — numeric criteria
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, RangeWithNumericEqCriterion) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(7.0));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, ArrayLiteralUsesSharedRangeMaterialization) {
  const Value v = EvalSource("=COUNTIF({1,2;2,3},2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, RangeWithGtNumericCriterion) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(7.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \">5\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, SumIfOverflowIsNum) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(1.0));
  sheet.set_cell_value(0, 1, Value::number(1.0e308));
  sheet.set_cell_value(1, 1, Value::number(1.0e308));
  const Value v = EvalSourceIn("=SUMIF(A1:A2, 1, B1:B2)", wb, sheet);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsCountIf, AverageIfOverflowIsNum) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(1.0));
  sheet.set_cell_value(0, 1, Value::number(1.0e308));
  sheet.set_cell_value(1, 1, Value::number(1.0e308));
  const Value v = EvalSourceIn("=AVERAGEIF(A1:A2, 1, B1:B2)", wb, sheet);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsCountIf, AMatchingCellErrorWinsOverAnOverflow) {
  for (const std::uint32_t error_row : {0U, 2U}) {
    Workbook wb = Workbook::create();
    Sheet& sheet = wb.sheet(0);
    for (std::uint32_t r = 0; r < 3U; ++r) {
      sheet.set_cell_value(r, 0, Value::number(1.0));
      sheet.set_cell_value(r, 1, r == error_row ? Value::error(ErrorCode::NA) : Value::number(1.0e308));
    }
    for (const char* src : {"=SUMIF(A1:A3, 1, B1:B3)", "=SUMIFS(B1:B3, A1:A3, 1)", "=AVERAGEIF(A1:A3, 1, B1:B3)",
                            "=AVERAGEIFS(B1:B3, A1:A3, 1)"}) {
      const Value v = EvalSourceIn(src, wb, sheet);
      ASSERT_TRUE(v.is_error()) << src;
      EXPECT_EQ(v.as_error(), ErrorCode::NA) << src;
    }
  }
}

TEST(BuiltinsCountIf, RangeWithLtEqNumericCriterion) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(11.0));
  const Value v = EvalSourceIn("=COUNTIF(A1:A3, \"<=10\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, IntersectedRangesKeepWholeOverlap) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  // A1:C3 ∩ B1:B5 is B1:B3. Two of those values exceed 1.
  sheet.set_cell_value(0, 1, Value::number(1.0));
  sheet.set_cell_value(1, 1, Value::number(2.0));
  sheet.set_cell_value(2, 1, Value::number(3.0));
  const Value v = EvalSourceIn("=COUNTIF(A1:C3 B1:B5, \">1\")", wb, sheet);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, RangeWithNotEqNumericCriterion) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(0.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(0.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(-1.0));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \"<>0\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, MacAndWinProfilesControlJapaneseTextFolding) {
  Workbook mac = test::mac_workbook();
  mac.sheet(0).set_cell_value(0, 0, Value::text("あ"));
  mac.sheet(0).set_cell_value(1, 0, Value::text("ア"));

  Value v = EvalSourceIn("=COUNTIF(A1:A2, \"あ\")", mac, mac.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);

  Workbook win = test::win_workbook();
  win.sheet(0).set_cell_value(0, 0, Value::text("あ"));
  win.sheet(0).set_cell_value(1, 0, Value::text("ア"));

  v = EvalSourceIn("=COUNTIF(A1:A2, \"あ\")", win, win.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

// ---------------------------------------------------------------------------
// COUNTIF — text criteria
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, CaseInsensitiveTextEquality) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Apple"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("APPLE"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("banana"));
  wb.sheet(0).set_cell_value(3, 0, Value::text("apple"));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \"apple\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsCountIf, WildcardStarSuffix) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Apple"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("Apricot"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("banana"));
  wb.sheet(0).set_cell_value(3, 0, Value::text("Ant"));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \"A*\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsCountIf, WildcardQuestionInteriorMatch) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("bed"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("red"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("ed"));
  wb.sheet(0).set_cell_value(3, 0, Value::text("breed"));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \"?ed\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, EmptyStringCriterionCountsBlanks) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  // row 1: blank
  wb.sheet(0).set_cell_value(2, 0, Value::text(""));
  // row 3: blank
  wb.sheet(0).set_cell_value(4, 0, Value::text("y"));
  const Value v = EvalSourceIn("=COUNTIF(A1:A5, \"\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsCountIf, NotEqEmptyCountsNonBlank) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  // row 1: blank
  wb.sheet(0).set_cell_value(2, 0, Value::number(7.0));
  // row 3: blank
  wb.sheet(0).set_cell_value(4, 0, Value::text(""));
  // "<>" matches non-blank cells. The empty-string text cell ("") is NOT
  // blank — it's a concrete Text value — so it IS counted.
  const Value v = EvalSourceIn("=COUNTIF(A1:A5, \"<>\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// ---------------------------------------------------------------------------
// COUNTIF — cross-sheet and single-cell ref
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, CrossSheetRange) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.sheet(1).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(1).set_cell_value(2, 0, Value::number(100.0));
  const Value v = EvalSourceIn("=COUNTIF(Sheet2!A1:A3, \">=10\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, SingleCellRefTreatedAsOneCellRange) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(42.0));
  const Value yes = EvalSourceIn("=COUNTIF(A1, \">0\")", wb, wb.sheet(0));
  ASSERT_TRUE(yes.is_number());
  EXPECT_EQ(yes.as_number(), 1.0);
  const Value no = EvalSourceIn("=COUNTIF(A1, \"<0\")", wb, wb.sheet(0));
  ASSERT_TRUE(no.is_number());
  EXPECT_EQ(no.as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// COUNTIF — error / arity
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, ScalarFirstArgIsTreatedAsOneCellRange) {
  // Mac Excel 365 accepts a scalar first argument and treats it as a
  // 1-cell range (verified via xlwings: `=SUM(7)` -> 7, parallel
  // semantics for COUNTIF). `resolve_range_arg`'s generic fallback
  // (faf447f) implements that contract.
  const Value match = EvalSource("=COUNTIF(1, \">0\")");
  ASSERT_TRUE(match.is_number());
  EXPECT_EQ(match.as_number(), 1.0);
  const Value miss = EvalSource("=COUNTIF(1, \"<0\")");
  ASSERT_TRUE(miss.is_number());
  EXPECT_EQ(miss.as_number(), 0.0);
}

TEST(BuiltinsCountIf, CriterionIsErrorFiltersMatchingErrorCells) {
  // An error criterion is not propagated; it counts cells with the same
  // error code. Matches Excel 365 behaviour verified against IronCalc
  // golden COUNTIF_Columns G20 (#N/A) and H20 (#DIV/0!).
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_formula(0, 0, "=1/0");
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_formula(2, 0, "=1/0");
  wb.sheet(0).set_cell_formula(3, 0, "=NA()");
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, #DIV/0!)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, ErrorCellInRangeIsSkipped) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_formula(1, 0, "=1/0");
  wb.sheet(0).set_cell_value(2, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=COUNTIF(A1:A3, \">0\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, Arity1IsValueError) {
  const Value v = EvalSource("=COUNTIF(1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsCountIf, Arity3IsValueError) {
  const Value v = EvalSource("=COUNTIF(1, 2, 3)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// SUMIF
// ---------------------------------------------------------------------------

TEST(BuiltinsSumIf, SumOverCriteriaRangeWithoutSumRange) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(6.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(8.0));
  const Value v = EvalSourceIn("=SUMIF(A1:A4, \">5\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 14.0);
}

TEST(BuiltinsSumIf, ExplicitSumRangeSameShape) {
  Workbook wb = Workbook::create();
  // Criteria column: A1..A4 = {low, low, high, high}
  wb.sheet(0).set_cell_value(0, 0, Value::text("low"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("low"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("high"));
  wb.sheet(0).set_cell_value(3, 0, Value::text("high"));
  // Sum column: B1..B4 = {10, 20, 30, 40}
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 1, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 1, Value::number(40.0));
  const Value v = EvalSourceIn("=SUMIF(A1:A4, \"high\", B1:B4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 70.0);
}

TEST(BuiltinsSumIf, SumRangeSmallerTakesCriteriaShape) {
  // The sum range keeps its top-left cell and takes the criteria range's shape: B1:B2 reads as B1:B3.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(7.0));
  // B3 left blank — only two of three matches have a numeric sum cell.
  const Value v = EvalSourceIn("=SUMIF(A1:A3, \"x\", B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(BuiltinsSumIf, NonNumericMatchingCellsAreExcluded) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("50"));     // skipped
  wb.sheet(0).set_cell_value(2, 1, Value::boolean(true));  // skipped
  const Value v = EvalSourceIn("=SUMIF(A1:A3, \"x\", B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsSumIf, CrossSheetQualifiedRanges) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  wb.sheet(1).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(1).set_cell_value(2, 0, Value::number(100.0));
  wb.sheet(1).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(1).set_cell_value(2, 1, Value::number(3.0));
  const Value v = EvalSourceIn("=SUMIF(Data!A1:A3, \">=10\", Data!B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsSumIf, NoMatchesReturnsZero) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=SUMIF(A1:A2, \">999\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsSumIf, ArityViolations) {
  EXPECT_EQ(EvalSource("=SUMIF(1)").as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSource("=SUMIF(1, 2, 3, 4)").as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// AVERAGEIF
// ---------------------------------------------------------------------------

TEST(BuiltinsAverageIf, AverageOverMatchingNumerics) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(30.0));
  const Value v = EvalSourceIn("=AVERAGEIF(A1:A4, \">=10\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 20.0);  // (10+20+30)/3
}

TEST(BuiltinsAverageIf, NoMatchesReturnsDiv0) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=AVERAGEIF(A1:A2, \">999\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsAverageIf, TextOrBoolMatchesExcludedFromPool) {
  // Three cells match ("x") but only two are numeric on the average side;
  // the text-typed sum cell is excluded from both numerator and
  // denominator so the result is (10+30)/2 = 20, not (10+30)/3.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("20"));  // excluded
  wb.sheet(0).set_cell_value(2, 1, Value::number(30.0));
  const Value v = EvalSourceIn("=AVERAGEIF(A1:A3, \"x\", B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 20.0);
}

TEST(BuiltinsAverageIf, ExplicitAverageRange) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("cat"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("dog"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("cat"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(100.0));
  wb.sheet(0).set_cell_value(2, 1, Value::number(8.0));
  const Value v = EvalSourceIn("=AVERAGEIF(A1:A3, \"cat\", B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsAverageIf, ArityViolations) {
  EXPECT_EQ(EvalSource("=AVERAGEIF(1)").as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSource("=AVERAGEIF(1, 2, 3, 4)").as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Range shape edge cases — reverse-ordered endpoints
// ---------------------------------------------------------------------------

// `A3:A1` and `A1:A3` describe the same rectangle in Excel; the parser
// produces RangeOp(Ref{A3}, Ref{A1}) for the former and the resolver must
// normalise endpoint ordering so the reported `(rows, cols)` shape stays
// positive. A regression here would surface as a giant unsigned underflow
// in `*out_rows = union_rhs.row - union_lhs.row + 1U` (or a hard crash
// when SUM iterates a 4-billion-cell phantom rectangle).
TEST(BuiltinsCountIf, ReverseRowRangeNormalises) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(5.0));
  // Reverse: A3:A1 — same rectangle as A1:A3.
  const Value v = EvalSourceIn("=COUNTIF(A3:A1, 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, ReverseColumnRangeNormalises) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(3.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(5.0));
  // Reverse: C1:A1 — same rectangle as A1:C1.
  const Value v = EvalSourceIn("=COUNTIF(C1:A1, 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, ReverseDiagonalRangeNormalises) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(7.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(7.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(7.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(7.0));
  // Bottom-right -> top-left ordering must yield the same 2x2 rectangle.
  const Value v = EvalSourceIn("=COUNTIF(B2:A1, 7)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

// ---------------------------------------------------------------------------
// Dispatcher pins
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIfDispatch, AllThreeGoThroughLazyPath) {
  // These names must NOT be looked up through the eager function
  // registry — if they were, the dispatcher would pre-evaluate arg 0 as a
  // scalar (bypassing the AST-shape check) and a Ref argument would lose
  // its range semantics. The registry should therefore NOT have entries
  // for them.
  EXPECT_EQ(default_registry().lookup("COUNTIF"), nullptr);
  EXPECT_EQ(default_registry().lookup("SUMIF"), nullptr);
  EXPECT_EQ(default_registry().lookup("AVERAGEIF"), nullptr);
}

// ---------------------------------------------------------------------------
// Text ordering criteria: type separation. A text criterion with an ordering
// operator compares only Text cells; Number and Bool cells never match.
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, TextOrderingGreaterMatchesTextCellsOnly) {
  // Over {6 (number), "5y" (text), TRUE (bool)}, ">5x" matches only the text
  // cell "5y": the number 6 and the bool TRUE are different Excel types and
  // do not participate in the text ordering comparison.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(6.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("5y"));
  wb.sheet(0).set_cell_value(2, 0, Value::boolean(true));
  const Value v = EvalSourceIn("=COUNTIF(A1:A3, \">5x\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsCountIf, TextOrderingLessMatchesNoNumberCells) {
  // "<5x" over the same range matches nothing: the number 6 does NOT count
  // as "less than" a text criterion (type separation, not a number<text
  // ordering), and the text "5y" is not < "5x".
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(6.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("5y"));
  wb.sheet(0).set_cell_value(2, 0, Value::boolean(true));
  const Value v = EvalSourceIn("=COUNTIF(A1:A3, \"<5x\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsCountIf, NumericOrderingMatchesNumberCellsOnly) {
  // A numeric ordering criterion still compares only number cells: ">5" over
  // {6, "5y", TRUE} matches the single number 6.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(6.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("5y"));
  wb.sheet(0).set_cell_value(2, 0, Value::boolean(true));
  const Value v = EvalSourceIn("=COUNTIF(A1:A3, \">5\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

// ---------------------------------------------------------------------------
// Numeric Eq / NotEq are intentionally NOT complements: a text cell whose
// string coerces to the criterion number satisfies both "=N" and "<>N".
// These lock the Mac Excel 365 behaviour so it cannot silently drift.
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, NumericEqMatchesNumberAndCoercibleText) {
  // Over {23 (number), "23" (text), "abc" (text), TRUE (bool)}, "=23" matches
  // the number 23 and the coercible text "23".
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(23.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("23"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("abc"));
  wb.sheet(0).set_cell_value(3, 0, Value::boolean(true));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \"=23\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsCountIf, NumericNotEqMatchesEveryNonMatchingNumberAndAllNonNumbers) {
  // "<>23" over the same range matches all non-number cells (text "23",
  // text "abc", bool TRUE) and excludes only the number 23 itself. Note the
  // text "23" satisfies BOTH "=23" and "<>23" — Excel is asymmetric here.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(23.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("23"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("abc"));
  wb.sheet(0).set_cell_value(3, 0, Value::boolean(true));
  const Value v = EvalSourceIn("=COUNTIF(A1:A4, \"<>23\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// ---------------------------------------------------------------------------
// Locale-aware numeric criteria (thousands grouping) shared with VALUE().
// ---------------------------------------------------------------------------

TEST(BuiltinsCountIf, ThousandsGroupedNumericCriterion) {
  // ">1,000" parses as the number 1000, so 999 does not match and 1001 does.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(999.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(1001.0));
  const Value count = EvalSourceIn("=COUNTIF(A1:A2, \">1,000\")", wb, wb.sheet(0));
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 1.0);
  const Value sum = EvalSourceIn("=SUMIF(A1:A2, \">1,000\")", wb, wb.sheet(0));
  ASSERT_TRUE(sum.is_number());
  EXPECT_EQ(sum.as_number(), 1001.0);
}

// ---------------------------------------------------------------------------
// Array criteria lift: the call returns an array shaped by its criteria,
// one result per criterion element (on Mac Excel 365, with
// A1:A3 = 1, 2, 2 and B1:B3 = 10, 20, 30).
// ---------------------------------------------------------------------------

Workbook LiftFixture() {
  Workbook wb = Workbook::create();
  const double a[] = {1.0, 2.0, 2.0};
  for (std::uint32_t r = 0; r < 3U; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(a[r]));
    wb.sheet(0).set_cell_value(r, 1, Value::number(10.0 * (r + 1U)));
  }
  return wb;
}

void ExpectLifted(std::string_view src, std::uint32_t rows, std::uint32_t cols, std::initializer_list<double> want) {
  const Workbook wb = LiftFixture();
  const Value v = EvalSourceIn(src, wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array()) << src << " -> " << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), rows) << src;
  ASSERT_EQ(v.as_array_cols(), cols) << src;
  std::size_t i = 0;
  for (const double w : want) {
    const Value& cell = v.as_array()->cells[i++];
    ASSERT_TRUE(cell.is_number()) << src << " [" << i - 1U << "] -> " << cell.debug_to_string();
    EXPECT_EQ(cell.as_number(), w) << src << " [" << i - 1U << "]";
  }
}

TEST(BuiltinsCountIfLift, RangeAndArrayCriteriaLift) {
  ExpectLifted("=COUNTIF(A1:A3,A1:A2)", 2U, 1U, {1.0, 2.0});
  ExpectLifted("=COUNTIF(A1:A3,{1,2})", 1U, 2U, {1.0, 2.0});
  ExpectLifted("=COUNTIF(A1:A3,\">\"&A1:A2)", 2U, 1U, {2.0, 0.0});
  ExpectLifted("=SUMIF(A1:A3,A1:A2,B1:B3)", 2U, 1U, {10.0, 50.0});
  ExpectLifted("=SUMIF(A1:A3,{1,2})", 1U, 2U, {1.0, 4.0});
}

TEST(BuiltinsCountIfLift, OneElementArrayCriterion) {
  const Workbook wb = LiftFixture();
  const Value v = EvalSourceIn("=COUNTIF(A1:A3,{2})", wb, wb.sheet(0));
  const Value& cell = v.is_array() ? v.as_array()->cells[0] : v;
  ASSERT_TRUE(cell.is_number()) << v.debug_to_string();
  EXPECT_EQ(cell.as_number(), 2.0);
}

TEST(BuiltinsCountIfLift, ScalarCriterionStaysScalar) {
  const Workbook wb = LiftFixture();
  const Value v = EvalSourceIn("=COUNTIF(A1:A3,A2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 2.0);
}

// ---------------------------------------------------------------------------
// Wildcard `?` over lone surrogates
// ---------------------------------------------------------------------------

// `?` takes one UTF-16 unit, so a lone surrogate (as a file can store one)
// is one `?` and a valid pair two, in COUNTIF, MATCH and XMATCH alike (Mac
// Excel 365 ja-JP).
TEST(BuiltinsCountIfSurrogate, QuestionMarkTakesOneUtf16Unit) {
  const std::string hi = "\xED\xA0\xBD";
  const std::string lo = "\xED\xB8\x80";
  const struct {
    std::string text;
    bool one;  // matched by "?"; otherwise by "??"
  } cases[] = {
      {hi + "a", false},           {"a" + hi, false}, {hi + hi, false}, {lo + lo, false},
      {"\xF0\x9F\x98\x80", false}, {hi, true},        {lo, true},
  };
  for (const auto& c : cases) {
    Workbook wb = Workbook::create();
    wb.set_excel_profile(mac_365_ja_jp_profile());
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, c.text)));
    for (const bool one : {true, false}) {
      const bool expect = one == c.one;
      const std::string q = one ? "\"?\"" : "\"??\"";
      const Value n = EvalSourceIn("=COUNTIF(A1," + q + ")", wb, wb.sheet(0));
      ASSERT_TRUE(n.is_number()) << q;
      EXPECT_EQ(n.as_number(), expect ? 1.0 : 0.0) << q;
      for (const std::string& f : {"=MATCH(" + q + ",A1,0)", "=XMATCH(" + q + ",A1,2)"}) {
        const Value m = EvalSourceIn(f, wb, wb.sheet(0));
        EXPECT_EQ(m.is_number(), expect) << f;
      }
    }
  }
}

// ---------------------------------------------------------------------------
// An array no reference produced, at a range parameter
// ---------------------------------------------------------------------------

// A1:A3 = A, B, A and B1:B3 = 1, 2, 3.
Workbook RangeArrayFixture() {
  Workbook wb = Workbook::create();
  const char* const keys[] = {"A", "B", "A"};
  for (std::uint32_t r = 0; r < 3U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(0U, r, 0U, keys[r])));
    wb.sheet(0).set_cell_value(r, 1U, Value::number(static_cast<double>(r + 1U)));
  }
  return wb;
}

// An array no reference produced at a range parameter answers the call in the
// range array and the criteria arrays broadcast together: #N/A (N) where the
// range array has no element, #VALUE! (V) elsewhere (Mac Excel 365 ja-JP).
TEST(BuiltinsConditionalRangeArray, ArrayAtRangeParameterRefusesInTheBroadcastShape) {
  const struct {
    const char* src;
    std::uint32_t rows;
    std::uint32_t cols;
    const char* cells;  // row-major
  } cases[] = {
      {"=COUNTIF(TAKE({\"A\";\"B\";\"A\"},2),\"A\")", 2U, 1U, "VV"},
      {"=COUNTIF(INDEX({\"A\";\"B\";\"A\"},0,1),{\"A\";\"B\"})", 3U, 1U, "VVV"},
      {"=COUNTIF(TAKE(GROUPBY(A1:A3,B1:B3,SUM,0,0),,1),\"A\")", 2U, 1U, "VV"},
      {"=LET(r,FILTER(A1:A3,B1:B3>0),COUNTIF(r,\"A\"))", 3U, 1U, "VVV"},
      {"=SUMIF(TAKE({\"A\";\"B\";\"A\"},2),\"A\",B1:B3)", 2U, 1U, "VV"},
      {"=SUMIF(INDEX({1;2;3},0,1),\">1\")", 3U, 1U, "VVV"},
      {"=AVERAGEIF(TAKE({\"A\";\"B\";\"A\"},2),\"A\",B1:B3)", 2U, 1U, "VV"},
      {"=COUNTIFS(TAKE({\"A\";\"B\";\"A\"},2),\"A\")", 2U, 1U, "VV"},
      {"=SUMIFS(B1:B3,TAKE(GROUPBY(A1:A3,B1:B3,SUM,0,0),,1),\"A\")", 2U, 1U, "VV"},
      {"=SUMIFS(TAKE({1;2;3},3),A1:A3,\"A\")", 3U, 1U, "VVV"},
      {"=AVERAGEIFS(TAKE({1;2;3},3),A1:A3,\"A\")", 3U, 1U, "VVV"},
      {"=AVERAGEIFS(B1:B3,TAKE({\"A\";\"B\";\"A\"},3),\"A\")", 3U, 1U, "VVV"},
      {"=MAXIFS(TAKE({1;2;3},3),A1:A3,\"A\")", 3U, 1U, "VVV"},
      {"=MAXIFS(B1:B3,TAKE({\"A\";\"B\";\"A\"},3),\"A\")", 3U, 1U, "VVV"},
      {"=MINIFS(TAKE({1;2;3},3),A1:A3,\"A\")", 3U, 1U, "VVV"},
      {"=MINIFS(B1:B3,TAKE({\"A\";\"B\";\"A\"},3),\"A\")", 3U, 1U, "VVV"},
      {"=SUMIF(A1:A3,\"A\",TAKE({1;2;3},3))", 3U, 1U, "VVV"},
      {"=SUMIF(A1:A3,\"A\",INDEX({1;2;3},0,1))", 3U, 1U, "VVV"},
      {"=LET(s,FILTER(B1:B3,B1:B3>0),SUMIF(A1:A3,\"A\",s))", 3U, 1U, "VVV"},
      {"=AVERAGEIF(A1:A3,\"A\",TAKE({1;2;3},3))", 3U, 1U, "VVV"},
      {"=COUNTBLANK(TAKE({\"A\";\"\";\"B\"},3))", 3U, 1U, "VVV"},
      {"=LET(r,FILTER(A1:A3,B1:B3>0),COUNTBLANK(r))", 3U, 1U, "VVV"},
      {"=COUNTIF(TAKE({\"A\";\"B\"},1),\"A\")", 1U, 1U, "V"},
      {"=SUMIF(TAKE({1;2},1),\">0\")", 1U, 1U, "V"},
      {"=LET(r,FILTER(A1:A3,B1:B3=2),COUNTIF(r,\"B\"))", 1U, 1U, "V"},
      {"=SUMIFS(TAKE({1;2},1),TAKE({\"A\";\"B\"},1),\"A\")", 1U, 1U, "V"},
      {"=COUNTIF(TAKE({\"A\",\"B\",\"A\"},,2),\"A\")", 1U, 2U, "VV"},
      {"=COUNTIF(TAKE({\"A\",\"B\",\"A\"},1),\"A\")", 1U, 3U, "VVV"},
      {"=SUMIF(TAKE({1,2,3},1),\">1\")", 1U, 3U, "VVV"},
      {"=COUNTIFS(TAKE({\"A\",\"B\",\"A\"},1),\"A\")", 1U, 3U, "VVV"},
      {"=COUNTIF(TAKE({\"A\",\"B\";\"A\",\"C\"},2),\"A\")", 2U, 2U, "VVVV"},
      {"=SUMIF(TAKE({1,2;3,4},2),\">1\")", 2U, 2U, "VVVV"},
      {"=COUNTIFS(TAKE({\"A\",\"B\";\"A\",\"C\"},2),\"A\")", 2U, 2U, "VVVV"},
      {"=SUMIFS(TAKE({1,2;3,4},2),A1:B2,\"A\")", 2U, 2U, "VVVV"},
      {"=COUNTIF(TAKE({\"A\";\"B\";\"A\"},2),{\"A\";\"B\";\"C\"})", 3U, 1U, "VVN"},
      {"=SUMIF(TAKE({1;2;3},2),{\">0\";\">1\";\">2\"})", 3U, 1U, "VVN"},
      {"=COUNTIFS(TAKE({\"A\";\"B\";\"A\"},2),{\"A\";\"B\";\"C\"})", 3U, 1U, "VVN"},
      {"=SUMIFS(TAKE({1;2;3},2),TAKE({\"A\";\"B\";\"A\"},2),{\"A\";\"B\";\"C\"})", 3U, 1U, "VVN"},
      {"=COUNTIF(TAKE({\"A\";\"B\";\"A\"},2),{\"A\",\"B\",\"C\"})", 2U, 3U, "VVVVVV"},
      {"=COUNTIF(TAKE({\"A\";\"B\";\"A\"},3),{\"A\",\"B\";\"A\",\"C\"})", 3U, 2U, "VVVVVV"},
      {"=COUNTIF(TAKE({\"A\";\"B\";\"A\"},3),{\"A\"})", 3U, 1U, "VVV"},
  };
  const Workbook wb = RangeArrayFixture();
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_array()) << c.src << " -> " << v.debug_to_string();
    ASSERT_EQ(v.as_array_rows(), c.rows) << c.src;
    ASSERT_EQ(v.as_array_cols(), c.cols) << c.src;
    for (std::uint32_t i = 0; i < c.rows * c.cols; ++i) {
      const Value& cell = v.as_array()->cells[i];
      ASSERT_TRUE(cell.is_error()) << c.src << " [" << i << "] -> " << cell.debug_to_string();
      EXPECT_EQ(cell.as_error(), c.cells[i] == 'N' ? ErrorCode::NA : ErrorCode::Value) << c.src << " [" << i << "]";
    }
  }
}

// A reference at the same parameter, however it is produced, is read as cells.
TEST(BuiltinsConditionalRangeArray, ReferenceAtRangeParameterComputes) {
  const struct {
    const char* src;
    double want;
  } cases[] = {
      {"=COUNTIF(TAKE(A1:A3,2),\"A\")", 1.0},         {"=COUNTIF(INDEX(A1:A3,0,1),\"A\")", 2.0},
      {"=LET(r,A1:A3,COUNTIF(r,\"A\"))", 2.0},        {"=SUMIF(DROP(A1:A3,1),\"A\",B1:B3)", 2.0},
      {"=AVERAGEIF(TAKE(A1:A3,2),\"A\",B1:B3)", 1.0}, {"=COUNTIFS(TAKE(A1:A3,2),\"A\")", 1.0},
  };
  const Workbook wb = RangeArrayFixture();
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.want) << c.src;
  }
  const Value lifted = EvalSourceIn("=COUNTIF(TAKE(A1:A3,2),{\"A\";\"B\"})", wb, wb.sheet(0));
  ASSERT_TRUE(lifted.is_array()) << lifted.debug_to_string();
  ASSERT_EQ(lifted.as_array_rows(), 2U);
  EXPECT_EQ(lifted.as_array()->cells[0].as_number(), 1.0);
  EXPECT_EQ(lifted.as_array()->cells[1].as_number(), 1.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
