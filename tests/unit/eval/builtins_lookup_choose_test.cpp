// Lookup builtin tests grouped by function.

#include <cstdint>
#include <string>
#include <string_view>

#include "builtins_lookup_test_helpers.h"
#include "eval/builtins.h"
#include "util/test_eval_helpers.h"

namespace formulon {
namespace eval {
namespace {
using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;
using namespace lookup_test_helpers;

TEST(BuiltinsChoose, BasicSelect) {
  const Value v = EvalSource("=CHOOSE(2, \"a\", \"b\", \"c\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsChoose, FractionalIndexTruncates) {
  // 2.9 -> floor to 2, selects "b" (not rounding to 3).
  const Value v = EvalSource("=CHOOSE(2.9, \"a\", \"b\", \"c\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsChoose, OutOfRangeZeroIsValueError) {
  const Value v = EvalSource("=CHOOSE(0, \"a\", \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, OutOfRangeTooLargeIsValueError) {
  const Value v = EvalSource("=CHOOSE(4, \"a\", \"b\", \"c\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, HugeIndexIsValueWithoutNarrowing) {
  const Value v = EvalSource("=CHOOSE(1E100, \"a\", \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, IndexErrorPropagates) {
  const Value v = EvalSource("=CHOOSE(#DIV/0!, \"a\", \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsChoose, ChosenArgErrorPropagates) {
  const Value v = EvalSource("=CHOOSE(2, 1, #N/A)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsChoose, ChosenArgIsCellRef) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(11.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(22.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(33.0));
  const Value v = EvalSourceIn("=CHOOSE(3, A1, A2, A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 33.0);
}

TEST(BuiltinsChoose, LargeArity) {
  // Ten values; pick the 7th.
  const Value v = EvalSource("=CHOOSE(7, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(BuiltinsChoose, UnselectedArgNotEvaluated) {
  // Non-chosen arg contains a #DIV/0! literal that would propagate if
  // evaluated. CHOOSE must short-circuit so the result is "a".
  const Value v = EvalSource("=CHOOSE(1, \"a\", #DIV/0!)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a");
}

TEST(BuiltinsChoose, ZeroArityIsValueError) {
  EXPECT_EQ(EvalSource("=CHOOSE()").as_error(), ErrorCode::Value);
  // Just an index without any values is also invalid.
  EXPECT_EQ(EvalSource("=CHOOSE(1)").as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, ArrayIndexSelectsScalarBranches) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(1.0));
  const Value v = EvalSourceIn("=CHOOSE(A1:B2,10,20)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 10.0);
  EXPECT_EQ(cells[1].as_number(), 20.0);
  EXPECT_EQ(cells[2].as_number(), 20.0);
  EXPECT_EQ(cells[3].as_number(), 10.0);
}

TEST(BuiltinsChoose, HorizontalIndexTilesVerticalBranches) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(12.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(22.0));
  const Value v = EvalSourceIn("=CHOOSE(A1:B1,D1:D2,E1:E2)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 11.0);
  EXPECT_EQ(cells[1].as_number(), 21.0);
  EXPECT_EQ(cells[2].as_number(), 12.0);
  EXPECT_EQ(cells[3].as_number(), 22.0);
}

TEST(BuiltinsChoose, VerticalIndexTilesHorizontalBranches) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(12.0));
  wb.sheet(0).set_cell_value(0, 5, Value::number(21.0));
  wb.sheet(0).set_cell_value(0, 6, Value::number(22.0));
  const Value v = EvalSourceIn("=CHOOSE(A1:A2,D1:E1,F1:G1)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 11.0);
  EXPECT_EQ(cells[1].as_number(), 12.0);
  EXPECT_EQ(cells[2].as_number(), 21.0);
  EXPECT_EQ(cells[3].as_number(), 22.0);
}

TEST(BuiltinsChoose, ArrayIndexUsesSelectedBranchShape) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(22.0));
  const Value v = EvalSourceIn("=CHOOSE(A1:B1,9,D1:D2)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 2U);
  for (std::uint32_t i = 0; i < 4U; ++i) {
    EXPECT_EQ(v.as_array_cells()[i].as_number(), 9.0);
  }
}

TEST(BuiltinsChoose, UnequalBranchShapesBroadcastShortAxes) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(12.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(21.0));
  wb.sheet(0).set_cell_value(0, 5, Value::number(22.0));
  const Value v = EvalSourceIn("=CHOOSE(A1:B1,D1:D2,E1:F1)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 11.0);
  EXPECT_EQ(cells[1].as_number(), 22.0);
  EXPECT_EQ(cells[2].as_number(), 12.0);
  EXPECT_EQ(cells[3].as_number(), 22.0);
}

TEST(BuiltinsChoose, ArrayIndexSelectedBranchErrorIsLaneLocal) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  const Value v = EvalSourceIn("=CHOOSE(A1:B1,10,1/0)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 10.0);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Div0);
}

TEST(BuiltinsChoose, ArrayIndexDecodesEachLane) {
  // Text, error, fractional and zero index cells each decide their own lane.
  const Value v = EvalSource("=CHOOSE({1,\"2\",#N/A,2.9,0},10,{20,21,22,23,24})");
  ExpectArrayShape(v, 1U, 5U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 10.0);
  EXPECT_EQ(cells[1].as_number(), 21.0);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::NA);
  EXPECT_EQ(cells[3].as_number(), 23.0);
  ASSERT_TRUE(cells[4].is_error());
  EXPECT_EQ(cells[4].as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, ArrayIndexShorterThanBranchIsLaneLocalNa) {
  const Value v = EvalSource("=CHOOSE({1,2},{5,6,7},8)");
  ExpectArrayShape(v, 1U, 3U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 5.0);
  EXPECT_EQ(cells[1].as_number(), 8.0);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsChoose, ArraySelectorReferenceBlankCountsInCountA) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(1.0));
  const Value v = EvalSourceIn("=COUNTA(CHOOSE(SEQUENCE(1),A1:A3))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);

  const Value scalar = EvalSourceIn("=COUNTA(CHOOSE(1,A1:A3))", wb, wb.sheet(0));
  ASSERT_TRUE(scalar.is_number());
  EXPECT_EQ(scalar.as_number(), 2.0);
}

TEST(BuiltinsChoose, ArraySelectorReferenceBlankIsTheNumberZero) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(1.0));

  const Value count = EvalSourceIn("=COUNT(CHOOSE(SEQUENCE(1),A1:A3))", wb, wb.sheet(0));
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 3.0);

  const Value blank = EvalSourceIn("=ISBLANK(INDEX(CHOOSE(SEQUENCE(1),A1:A3),2,1))", wb, wb.sheet(0));
  ASSERT_TRUE(blank.is_boolean());
  EXPECT_FALSE(blank.as_boolean());
}

TEST(BuiltinsChoose, ArraySelectorRangeExpanderEvaluatesIndexOnce) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(1.0));

  FunctionRegistry registry;
  register_builtins(registry);
  ASSERT_TRUE(registry.register_function(FunctionDef{"TICKARRAY", 0U, 0U, &TickArrayImpl}));

  std::uint32_t calls = 0U;
  g_tick_array_calls = &calls;
  const Value value = EvalSourceInWithRegistry("=COUNTA(CHOOSE(TICKARRAY(),A1:A3))", wb, wb.sheet(0), registry);
  g_tick_array_calls = nullptr;

  ASSERT_TRUE(value.is_number());
  EXPECT_EQ(value.as_number(), 3.0);
  EXPECT_EQ(calls, 1U);
}

TEST(BuiltinsChoose, ChooseAsRangeProducerInSumPicksMiddleRange) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(40.0));
  // Picks A1:A3 -> 10 + 20 + 30 = 60.
  const Value v = EvalSourceIn("=SUM(CHOOSE(2, A1:A2, A1:A3, A1:A4))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(BuiltinsChoose, ChooseAsRangeProducerInAverage) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  // CHOOSE(1, A1:A2, ...) -> AVERAGE(10, 20) = 15.
  const Value v = EvalSourceIn("=AVERAGE(CHOOSE(1, A1:A2, A1:A3))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(BuiltinsChoose, ChooseAsRangeProducerSkipsTextInSum) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Ranges"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(23.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(45.0));
  // CHOOSE(2, A1:A2, A1:A3, A1:A4) -> SUM over A1:A3, text in A1 is
  // skipped per range-provenance filter.
  const Value v = EvalSourceIn("=SUM(CHOOSE(2, A1:A2, A1:A3, A1:A4))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 68.0);
}

TEST(BuiltinsChoose, ChooseScalarChildIsTreatedAsOneCellRange) {
  // CHOOSE's scalar child is treated as a 1-cell range by the aggregator
  // (faf447f). Verified against Mac Excel 365 via xlwings: scalar
  // SUM(CHOOSE(1, 7, A1:A2)) = 7, range SUM(CHOOSE(2, 7, A1:A2)) = 3.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value scalar = EvalSourceIn("=SUM(CHOOSE(1, 7, A1:A2))", wb, wb.sheet(0));
  ASSERT_TRUE(scalar.is_number());
  EXPECT_EQ(scalar.as_number(), 7.0);
  const Value range = EvalSourceIn("=SUM(CHOOSE(2, 7, A1:A2))", wb, wb.sheet(0));
  ASSERT_TRUE(range.is_number());
  EXPECT_EQ(range.as_number(), 3.0);
}

TEST(BuiltinsChoose, ChooseOutOfRangeIndexIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=SUM(CHOOSE(5, A1:A2, A1:A3))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, HugeRangeIndexIsValueWithoutNarrowing) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=SUM(CHOOSE(1E100, A1:A2, A1:A3))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, ChooseErrorIndexPropagates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=SUM(CHOOSE(NA(), A1:A2))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsChoose, ChooseNestedRecurses) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(40.0));
  // Outer CHOOSE picks slot 2 -> inner CHOOSE(1, A1:A3, A1:A4) -> A1:A3.
  // SUM(A1:A3) = 60.
  const Value v = EvalSourceIn("=SUM(CHOOSE(2, A1:A2, CHOOSE(1, A1:A3, A1:A4)))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(BuiltinsChoose, AnArrayIndexPastEveryBranchIsValueAtAnySize) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CHOOSE({3,5000000000,1},7,8)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cells()[0].as_error(), ErrorCode::Value);
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Value);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 7.0);
}

TEST(BuiltinsAreas, ASelectorErrorIsTheResult) {
  Workbook wb = Workbook::create();
  for (const char* src : {"=AREAS(IF(1/0,A1,B1))", "=AREAS(CHOOSE(1/0,A1,B1))"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Div0) << src;
  }
  const Value beyond = EvalSourceIn("=AREAS(CHOOSE(3,A1,B1))", wb, wb.sheet(0));
  ASSERT_TRUE(beyond.is_error());
  EXPECT_EQ(beyond.as_error(), ErrorCode::Value);
}

TEST(BuiltinsChoose, ArraySelectorRefusesATextPast255Units) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_text(0, 0, std::string(256U, 'a'));
  const struct {
    const char* formula;
    double expected;
  } cases[] = {
      {"=LEN(INDEX(CHOOSE({1,2},\"b\",REPT(\"a\",255)),2))", 255.0},
      {"=ERROR.TYPE(INDEX(CHOOSE({1,2},\"b\",REPT(\"a\",256)),2))", 3.0},
      {"=LEN(INDEX(CHOOSE({1,2},\"b\",REPT(\"a\",256)),1))", 1.0},
      {"=LEN(ARRAYTOTEXT(CHOOSE({1,2},\"b\",REPT(\"a\",32767))))", 10.0},
      // A scalar index does not limit the text.
      {"=LEN(CHOOSE(2,\"b\",REPT(\"a\",256)))", 256.0},
      {"=ERROR.TYPE(INDEX(CHOOSE({1,2},\"b\",A1),2))", 3.0},
      {"=ERROR.TYPE(INDEX(CHOOSE({1,2},\"b\",A1:A2),1,2))", 3.0},
      {"=ERROR.TYPE(INDEX(CHOOSE({2},\"b\",A1),1))", 3.0},
  };
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

// Each element is limited on its own, in UTF-16 units.
TEST(BuiltinsChoose, ArraySelectorLimitsEachPickedCell) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  std::string emoji;
  for (int i = 0; i < 127; ++i) {
    emoji += "\xF0\x9F\x98\x80";
  }
  sheet.set_cell_text(0, 0, std::string(255U, 'a'));
  sheet.set_cell_text(1, 0, std::string(256U, 'a'));
  sheet.set_cell_text(2, 0, emoji);
  sheet.set_cell_text(3, 0, emoji + "\xF0\x9F\x98\x80");
  sheet.set_cell_value(0, 1, Value::number(1.0));
  sheet.set_cell_value(0, 2, Value::number(2.0));
  const Value v = EvalSourceIn("=CHOOSE({1,2},\"b\",A1:A4)", wb, sheet);
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  for (const std::size_t kept : {1U, 5U}) {
    EXPECT_TRUE(v.as_array_cells()[kept].is_text()) << kept;
  }
  for (const std::size_t refused : {3U, 7U}) {
    ASSERT_TRUE(v.as_array_cells()[refused].is_error()) << refused;
    EXPECT_EQ(v.as_array_cells()[refused].as_error(), ErrorCode::Value) << refused;
  }
  const Value found = EvalSourceIn("=ERROR.TYPE(VLOOKUP(\"b\",CHOOSE({1,2},\"b\",A2),2,FALSE))", wb, sheet);
  ASSERT_TRUE(found.is_number()) << found.debug_to_string();
  EXPECT_EQ(found.as_number(), 3.0);
  const Value range_index = EvalSourceIn("=ERROR.TYPE(INDEX(CHOOSE(B1:C1,\"b\",A2),2))", wb, sheet);
  ASSERT_TRUE(range_index.is_number()) << range_index.debug_to_string();
  EXPECT_EQ(range_index.as_number(), 3.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
