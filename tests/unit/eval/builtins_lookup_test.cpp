// Lookup builtin tests grouped by function.

#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <string>
#include <string_view>

#include "builtins_lookup_test_helpers.h"
#include "eval/builtins.h"
#include "eval/eval_profile_scope.h"
#include "excel_profile.h"
#include "util/test_eval_helpers.h"

namespace formulon {
namespace eval {
namespace {
using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;
using namespace lookup_test_helpers;

TEST(BuiltinsMatch, ExactNumericFirstHit) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(20.0));  // duplicate, should be ignored
  const Value v = EvalSourceIn("=MATCH(20, A1:A4, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, ExactFullwidthDigitsFollowHostFolding) {
  struct ProfileCase {
    ExcelProfile profile;
    bool folds_fullwidth_digits;
  };
  const ProfileCase cases[] = {
      {mac_365_ja_jp_profile(), true},
      {mac_365_en_us_profile(), true},
      {win_365_ja_jp_profile(), false},
      {win_365_en_us_profile(), false},
  };

  for (const ProfileCase& test_case : cases) {
    SCOPED_TRACE(excel_profile_id(test_case.profile));
    Workbook wb = Workbook::create();
    wb.set_excel_profile(test_case.profile);
    const Value v = EvalSourceIn("=MATCH(\"１２３\",{\"123\";\"456\"},0)", wb, wb.sheet(0));
    if (test_case.folds_fullwidth_digits) {
      ASSERT_TRUE(v.is_number());
      EXPECT_EQ(v.as_number(), 1.0);
    } else {
      ASSERT_TRUE(v.is_error());
      EXPECT_EQ(v.as_error(), ErrorCode::NA);
    }
  }
}

TEST(BuiltinsMatch, ExactMatchArrayLiteralUsesSharedRangeMaterialization) {
  const Value v = EvalSource("=MATCH(20,{10;20;30},0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, XmatchTruncatesAFractionalMatchModeTowardZero) {
  // XMATCH narrows `-0.5` toward zero to mode 0 (exact); MATCH reads its type by sign instead.
  const Value xmatch = EvalSource("=XMATCH(2,{1;2;3},-0.5)");
  ASSERT_TRUE(xmatch.is_number());
  EXPECT_EQ(xmatch.as_number(), 2.0);
}

TEST(BuiltinsMatch, ArrayLookupValueExactPreservesShapeAndErrors) {
  const Value v = EvalSource("=MATCH({20;99;#DIV/0!},{10;20;30},0)");
  ExpectArrayShape(v, 3U, 1U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_number());
  EXPECT_EQ(cells[0].as_number(), 2.0);
  ASSERT_TRUE(cells[1].is_error());
  EXPECT_EQ(cells[1].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::Div0);
}

TEST(BuiltinsMatch, ArrayLookupValueNestedSequenceMapsOnce) {
  const Value v = EvalSource("=MATCH(SEQUENCE(1,3,25,-10),SEQUENCE(3,1,10,10),1)");
  ExpectArrayShape(v, 1U, 3U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_number());
  EXPECT_EQ(cells[0].as_number(), 2.0);
  ASSERT_TRUE(cells[1].is_number());
  EXPECT_EQ(cells[1].as_number(), 1.0);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, ArrayLookupValueModeTwoUsesAscendingCoercion) {
  const Value v = EvalSource("=MATCH({20;#DIV/0!},{10;20;30},2)");
  ExpectArrayShape(v, 2U, 1U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_number());
  EXPECT_EQ(cells[0].as_number(), 2.0);
  ASSERT_TRUE(cells[1].is_error());
  EXPECT_EQ(cells[1].as_error(), ErrorCode::Div0);
}

TEST(BuiltinsMatch, ExactZeroDoesNotMatchBlankCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  // A2 remains empty. MATCH exact mode excludes blank array cells from a
  // numeric lookup; it must not coerce the blank to zero.
  const Value v = EvalSourceIn("=MATCH(0, A1:A2, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, ExactZeroSkipsBlankBeforeRealZero) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(1, 0, Value::number(0.0));
  // A1 remains empty; only the literal zero in A2 can match.
  const Value v = EvalSourceIn("=MATCH(0, A1:A2, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, ExactTextCaseInsensitive) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("apple"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("Banana"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("CHERRY"));
  const Value v = EvalSourceIn("=MATCH(\"banana\", A1:A3, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, ExactWildcardStar) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Banana"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("Apple"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("Apricot"));
  const Value v = EvalSourceIn("=MATCH(\"A*\", A1:A3, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, ExactWildcardQuestion) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("cab"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("ab"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("abc"));
  // "?b" matches exactly one byte before 'b' -> "ab" doesn't match (no
  // leading byte) but "cb" would; we want "?b" to match a 2-byte string
  // whose 2nd char is 'b'. Only "ab" is length 2 with b at index 1, which
  // matches "?b" (? eats "a"). "cab" is 3 bytes so no match.
  const Value v = EvalSourceIn("=MATCH(\"?b\", A1:A3, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, ExactWildcardEscape) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("foo"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("*"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("bar"));
  // "~*" is the literal asterisk.
  const Value v = EvalSourceIn("=MATCH(\"~*\", A1:A3, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, ExactNoMatchIsNa) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=MATCH(99, A1:A2, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, AscendingExactHit) {
  // Ascending array, target exactly matches a cell.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=MATCH(5, A1:A3, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, AscendingBetweenCells) {
  // Target falls between cells: return the position whose value is
  // largest but still <= target.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=MATCH(7, A1:A3, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, AscendingAllGreaterIsNa) {
  // Every cell is strictly greater than the target -> #N/A.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(20.0));
  const Value v = EvalSourceIn("=MATCH(1, A1:A3, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, DescendingSmallestGreaterOrEqual) {
  // Descending array: return largest position whose value is >= target.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=MATCH(15, A1:A3, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, DescendingAllLessIsNa) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(1.0));
  const Value v = EvalSourceIn("=MATCH(10, A1:A3, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, TwoDimensionalRangeIsNa) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 2; ++r) {
    for (std::uint32_t c = 0; c < 2; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 2 + c)));
    }
  }
  const Value v = EvalSourceIn("=MATCH(1, A1:B2, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, OmittedMatchTypeDefaultsToAscending) {
  // Default match_type is 1; omitting it should behave identically.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=MATCH(7, A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, LookupValueErrorPropagates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  const Value v = EvalSourceIn("=MATCH(#DIV/0!, A1:A1, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsMatch, SingleCellRefAsLookupArray) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(42.0));
  const Value hit = EvalSourceIn("=MATCH(42, A1, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(hit.is_number());
  EXPECT_EQ(hit.as_number(), 1.0);
  const Value miss = EvalSourceIn("=MATCH(99, A1, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(miss.is_error());
  EXPECT_EQ(miss.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatch, CrossSheetLookupArray) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  wb.sheet(1).set_cell_value(0, 0, Value::text("alpha"));
  wb.sheet(1).set_cell_value(1, 0, Value::text("beta"));
  wb.sheet(1).set_cell_value(2, 0, Value::text("gamma"));
  const Value v = EvalSourceIn("=MATCH(\"beta\", Data!A1:A3, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsMatch, MatchTypeIsReadBySign) {
  Workbook wb = Workbook::create();
  for (std::uint32_t i = 0; i < 3; ++i) {
    wb.sheet(0).set_cell_value(i, 0, Value::number(1.0 + 4.0 * i));  // A1:A3 = 1, 5, 9
    wb.sheet(0).set_cell_value(i, 1, Value::number(9.0 - 4.0 * i));  // B1:B3 = 9, 5, 1
  }
  wb.sheet(0).set_cell_value(4, 0, Value::number(1.0));  // A5
  struct Case {
    const char* formula;
    double want;
  };
  const Case cases[] = {
      {"=MATCH(6,{1,5,9},2)", 2.0},
      {"=MATCH(5,{1,5,9},2)", 2.0},
      {"=MATCH(6,A1:A3,3)", 2.0},
      {"=MATCH(6,{1,5,9},1.5)", 2.0},
      {"=MATCH(6,{1,5,9},0.5)", 2.0},
      {"=MATCH(6,{1,5,9},\"2\")", 2.0},
      {"=MATCH(6,OFFSET(A1,0,0,3),2)", 2.0},
      {"=MATCH(6,{9,5,1},-2)", 1.0},
      {"=MATCH(6,B1:B3,-3)", 1.0},
      {"=MATCH(2,{1},2)", 1.0},
      {"=MATCH(2,A5,2)", 1.0},
  };
  for (const Case& c : cases) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.want) << c.formula;
  }
  // A bare scalar is no lookup array, whatever the type.
  for (const char* formula : {"=MATCH(1,1,2)", "=MATCH(2,1,1)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::NA) << formula;
  }
}

TEST(BuiltinsMatch, WrongArityIsValueError) {
  EXPECT_EQ(EvalSource("=MATCH(1)").as_error(), ErrorCode::Value);
}

TEST(BuiltinsLookup, VectorFormExactMatch) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("one"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("two"));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(2, 1, Value::text("three"));
  const Value v = EvalSourceIn("=LOOKUP(3, A1:A3, B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "three");
}

TEST(BuiltinsLookup, VectorFormApproximateBetween) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("a"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("b"));
  wb.sheet(0).set_cell_value(2, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(2, 1, Value::text("c"));
  // 4 falls between 3 and 5; the last cell with lookup <= 4 is row 2 -> "b".
  const Value v = EvalSourceIn("=LOOKUP(4, A1:A3, B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsLookup, VectorFormBelowFirstIsNA) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("x"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("y"));
  const Value v = EvalSourceIn("=LOOKUP(1, A1:A2, B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsLookup, VectorFormAboveAllClampsToLastMatch) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("a"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("b"));
  const Value v = EvalSourceIn("=LOOKUP(99, A1:A2, B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsLookup, ErrorInLookupValuePropagates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("a"));
  const Value v = EvalSourceIn("=LOOKUP(1/0, A1:A1, B1:B1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsLookup, BlankLookupValueIsNA) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("a"));
  // A99 is blank; LOOKUP of blank surfaces `#N/A` even when the vector is
  // numeric and could otherwise compare blank as 0.
  const Value v = EvalSourceIn("=LOOKUP(A99, A1:A1, B1:B1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsLookup, TwoArgFormReturnsLookupVectorCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  // No result-vector arg: the matched lookup cell itself is the result.
  const Value v = EvalSourceIn("=LOOKUP(2.5, A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

// An array lookup value is searched element by element, as VLOOKUP's is: the
// result has the lookup value's shape and an error element stays in its lane.
TEST(BuiltinsLookup, ArrayLookupValueSearchesEachElement) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(90.0 * r));
    wb.sheet(0).set_cell_value(r, 1, Value::number(r + 1.0));
  }
  const auto expect_column = [&](std::string_view formula, std::initializer_list<Value> want) {
    SCOPED_TRACE(std::string(formula));
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ExpectArrayShape(v, static_cast<std::uint32_t>(want.size()), 1U);
    std::size_t i = 0;
    for (const Value& w : want) {
      const Value& got = v.as_array_cells()[i++];
      if (w.is_error()) {
        ASSERT_TRUE(got.is_error()) << i;
        EXPECT_EQ(got.as_error(), w.as_error()) << i;
      } else {
        ASSERT_TRUE(got.is_number()) << i;
        EXPECT_EQ(got.as_number(), w.as_number()) << i;
      }
    }
  };
  expect_column("=LOOKUP({100;5},A1:A3,B1:B3)", {Value::number(2.0), Value::number(1.0)});
  expect_column("=LOOKUP({100;5},A1:A3)", {Value::number(90.0), Value::number(0.0)});
  expect_column("=LOOKUP(A1:A3+1,A1:A3,B1:B3)", {Value::number(1.0), Value::number(2.0), Value::number(3.0)});
  // Array form: the first column is searched and the last column returned.
  expect_column("=LOOKUP({100;5},A1:B3)", {Value::number(2.0), Value::number(1.0)});
  expect_column("=LOOKUP({#DIV/0!;-1;200},A1:A3,B1:B3)",
                {Value::error(ErrorCode::Div0), Value::error(ErrorCode::NA), Value::number(3.0)});
  // A result vector that fails is every lane's result, a lane matching nothing included.
  expect_column("=LOOKUP({100;-1},A1:A3,1/0)", {Value::error(ErrorCode::Div0), Value::error(ErrorCode::Div0)});
}

// A whole-axis vector is read in its declared shape: how far its populated
// extent reaches never decides the result.
TEST(BuiltinsLookup, EmptyWholeColumnLookupVectorIsNA) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  for (const char* src : {"=LOOKUP(1, A:A)", "=LOOKUP(1, A:A, B:B)", "=LOOKUP(1, 5:5)"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::NA) << src;
  }
}

TEST(BuiltinsLookup, WholeAxisResultVectorPastPopulatedCellsIsBlank) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 3, Value::number(7.0));  // D1 only
  // Same top-level result as the bounded reference to a blank cell (0).
  const Value bounded = EvalSourceIn("=LOOKUP(2, {1,2}, D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(bounded.is_number()) << bounded.debug_to_string();
  EXPECT_EQ(bounded.as_number(), 0.0);
  for (const char* src : {"=LOOKUP(1, {1,2}, C:C)", "=LOOKUP(1, {1,2}, 3:3)", "=LOOKUP(2, {1,2}, D:D)"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.0) << src;
  }
  const Value d1 = EvalSourceIn("=LOOKUP(1, {1,2}, D:D)", wb, wb.sheet(0));
  ASSERT_TRUE(d1.is_number()) << d1.debug_to_string();
  EXPECT_EQ(d1.as_number(), 7.0);
  // A bounded result vector shorter than the match offset stays #N/A.
  const Value short_result = EvalSourceIn("=LOOKUP(3, {1,2,3}, D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(short_result.is_error()) << short_result.debug_to_string();
  EXPECT_EQ(short_result.as_error(), ErrorCode::NA);
}

TEST(BuiltinsLookup, ATwoDimensionalResultRangeIsNA) {
  Workbook wb = Workbook::create();
  for (std::uint32_t i = 0; i < 6U; ++i) {
    wb.sheet(0).set_cell_value(i / 2U, i % 2U, Value::number(static_cast<double>(i + 1U)));
  }
  for (const char* src :
       {"=LOOKUP(2,{1;2;3},{1,2;3,4;5,6})", "=LOOKUP(2,{1,2,3},{1,2;3,4;5,6})", "=LOOKUP(2,{1;2;3},A1:B3)",
        "=LOOKUP(2,{1;2;3},A:B)", "=LOOKUP(2,{1;2},{1,2;3,4})", "=LOOKUP(0,{1;2;3},A1:B3)", "=LOOKUP(2,{1;2;3},1:2)"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::NA) << src;
  }
  const Value lanes = EvalSourceIn("=LOOKUP({2;3},{1;2;3},A1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(lanes.is_array()) << lanes.debug_to_string();
  ASSERT_EQ(lanes.as_array_rows(), 2U);
  EXPECT_EQ(lanes.as_array_cells()[0], Value::error(ErrorCode::NA));
  EXPECT_EQ(lanes.as_array_cells()[1], Value::error(ErrorCode::NA));
}

// A lookup_array that is no reference and no array is never searched: its error follows its type, #VALUE! for text
// and #N/A for a number or a logical, literal or computed and at either match type, even when it equals the lookup
// value (Mac Excel 16.115). A one-cell reference and a one-element array are searched.
TEST(BuiltinsMatch, ScalarLookupArrayErrorFollowsItsType) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(2, 0, Value::text("c3"));   // A3
  s.set_cell_value(2, 1, Value::number(5.0));  // B3
  const auto expect_error = [&](const char* src, ErrorCode code) {
    const Value v = EvalSourceIn(src, wb, s);
    ASSERT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), code) << src;
  };
  for (const char* src : {"=MATCH(\"c3\",\"c3\",0)", "=MATCH(\"c3\",\"c\"&\"3\",0)", "=MATCH(\"c3\",A3&\"\",1)",
                          "=MATCH(\"c3\",A3&B3,0)"}) {
    expect_error(src, ErrorCode::Value);
  }
  for (const char* src : {"=MATCH(1,1,0)", "=MATCH(1,1+0,1)", "=MATCH(5,B3+0,0)", "=MATCH(TRUE,1=1,0)"}) {
    expect_error(src, ErrorCode::NA);
  }
  for (const char* src : {"=MATCH(\"c3\",A3,0)", "=MATCH(5,B3,1)", "=MATCH(\"c3\",{\"c3\"},0)"}) {
    const Value v = EvalSourceIn(src, wb, s);
    ASSERT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 1.0) << src;
  }
}

// A LET name or a defined name standing for a reference is that reference, a one-cell one included: MATCH searches
// it as a lookup array and ISREF is TRUE (Mac Excel 16.115).
TEST(BuiltinsMatch, NameStandingForAReferenceIsAReference) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  for (std::uint32_t r = 0; r < 3U; ++r) {
    s.set_cell_value(r, 0, Value::number(static_cast<double>(r + 1U)));  // A1:A3
  }
  const std::string sheet = std::string(s.name());
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm_1", "=" + sheet + "!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm_3", "=" + sheet + "!$A$1:$A$3")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmo", "=OFFSET(" + sheet + "!$A$1,0,0)")));
  const auto number = [&](const char* src) {
    const Value v = EvalSourceIn(src, wb, s);
    EXPECT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
    return v.is_number() ? v.as_number() : -1.0;
  };
  EXPECT_EQ(number("=LET(r,A1,MATCH(1,r,0))"), 1.0);
  EXPECT_EQ(number("=MATCH(1,nm_1,0)"), 1.0);
  EXPECT_EQ(number("=MATCH(1,nmo,0)"), 1.0);
  EXPECT_EQ(number("=LET(r,OFFSET(A1,0,0),MATCH(1,r,0))"), 1.0);
  EXPECT_EQ(number("=LET(r,A1:A3,MATCH(2,r,0))"), 2.0);
  EXPECT_EQ(number("=MATCH(2,nm_3,0)"), 2.0);
  for (const char* src : {"=LET(r,A1,ISREF(r))", "=ISREF(nm_1)", "=ISREF(nmo)"}) {
    const Value v = EvalSourceIn(src, wb, s);
    ASSERT_TRUE(v.is_boolean()) << src << " -> " << v.debug_to_string();
    EXPECT_TRUE(v.as_boolean()) << src;
  }
  // A lone value is no lookup array; IRR is #NUM! for a one-cell reference and its binding.
  const Value lone = EvalSourceIn("=MATCH(1,1,0)", wb, s);
  EXPECT_TRUE(lone.is_error() && lone.as_error() == ErrorCode::NA) << lone.debug_to_string();
  EXPECT_EQ(number("=MATCH(1,A1,0)"), 1.0);
  for (const char* src : {"=LET(r,A1,IRR(r))", "=IRR(A1)"}) {
    const Value v = EvalSourceIn(src, wb, s);
    EXPECT_TRUE(v.is_error() && v.as_error() == ErrorCode::Num) << src << " -> " << v.debug_to_string();
  }
}

// An approximate lookup bisects a whole-axis vector over its declared length, the blank cells past the populated ones
// included: on a column that is not sorted (ascending values, then a tail of small ones, then blanks) the whole column
// lands in the tail where the bounded reference lands on the sorted position (Mac Excel 16.115).
TEST(BuiltinsLookup, ApproximateSearchBisectsAWholeAxisOverItsDeclaredLength) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(9, 2, Value::number(3.0));  // C10
  s.set_cell_value(10, 2, Value::text("t"));   // C11
  for (std::uint32_t r = 11; r <= 146; ++r) {  // C12:C147, M12:M147
    const double key = r <= 106U ? 35462.0 + 90.0 * static_cast<double>(r - 11U) : 5.0;
    s.set_cell_value(r, 2, Value::number(key));
    s.set_cell_value(r, 12, Value::number(static_cast<double>(r + 1U)));
  }
  const auto number = [&](const char* src) {
    const Value v = EvalSourceIn(src, wb, s);
    EXPECT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
    return v.is_number() ? v.as_number() : -1.0;
  };
  EXPECT_EQ(number("=MATCH(35797,C:C,1)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,C1:C1048576,1)"), 147.0);
  EXPECT_EQ(number("=VLOOKUP(35797,C:M,11,TRUE)"), 147.0);
  EXPECT_EQ(number("=LOOKUP(35797,C:C,M:M)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,C1:C147,1)"), 15.0);
  EXPECT_EQ(number("=VLOOKUP(35797,C1:M147,11,TRUE)"), 15.0);

  // A name standing for the reference, directly or through another name, reads as the reference.
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Keys", "Sheet1!$C:$C")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Alias", "Keys")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Grid", "Sheet1!$C:$M")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Out", "Sheet1!$M:$M")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Few", "Sheet1!$C$1:$C$147")));
  EXPECT_EQ(number("=MATCH(35797,Keys,1)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,Alias,1)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,[0]!Keys,1)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,Sheet1!Keys,1)"), 147.0);
  EXPECT_EQ(number("=LET(k,Keys,MATCH(35797,k,1))"), 147.0);
  EXPECT_EQ(number("=VLOOKUP(35797,Grid,11,TRUE)"), 147.0);
  EXPECT_EQ(number("=LOOKUP(35797,Keys,Out)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,Few,1)"), 15.0);
  // A reference a call returns is searched over its declared length too.
  EXPECT_EQ(number("=MATCH(35797,INDIRECT(\"C:C\"),1)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,OFFSET(C:C,0,0),1)"), 147.0);
  EXPECT_EQ(number("=VLOOKUP(35797,INDIRECT(\"C:M\"),11,TRUE)"), 147.0);
  EXPECT_EQ(number("=MATCH(35797,INDIRECT(\"C1:C147\"),1)"), 15.0);
  // A LET name hides the defined name it spells.
  EXPECT_EQ(number("=LET(Keys,{1;2;3},MATCH(2,Keys,1))"), 2.0);
}

// ---- text collation ----

Value EvalWithProfile(const std::string& formula, ExcelProfile profile) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  return EvalSourceIn(formula, wb, wb.sheet(0));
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

struct MatchRow {
  const char* a;
  const char* b;
  int want;
};

const MatchRow kMatchMacJa[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 2}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 2}, {"ガ", "ｶﾞ", 0},
};

const MatchRow kMatchMacEn[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 0}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 0},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 0},
};

const MatchRow kMatchMacZhCn[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 0},   {"²", "2", 0},   {"Ａ", "A", 0},      {"ａ", "A", 0},
    {"ｱ", "ア", 0},      {"ぁ", "あ", 0}, {"ア", "あ", 0}, {"ヴ", "ゔ", 0}, {"かー", "かあ", 0}, {"Ⅰ", "i", 0},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 0},  {"　", " ", 0},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 0},
};

TEST(BuiltinsMatchCollation, MacJaFixture) {
  const ExcelProfile profile = mac_365_ja_jp_profile();
  ScopedEvalProfile scope(profile);
  for (const MatchRow& r : kMatchMacJa) {
    const Value v = EvalWithProfile(
        std::string("=MATCH(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"},0)"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsMatchCollation, MacEnFixture) {
  const ExcelProfile profile = mac_365_en_us_profile();
  ScopedEvalProfile scope(profile);
  for (const MatchRow& r : kMatchMacEn) {
    const Value v = EvalWithProfile(
        std::string("=MATCH(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"},0)"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsMatchCollation, MacZhCnFixture) {
  const ExcelProfile profile = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
  ScopedEvalProfile scope(profile);
  for (const MatchRow& r : kMatchMacZhCn) {
    const Value v = EvalWithProfile(
        std::string("=MATCH(\"" + std::string(r.a) + "\",{\"zz\";\"" + std::string(r.b) + "\"},0)"), profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsMatchCollation, WindowsJaFixture) {
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("ｶﾞ",{"zz";"ガ"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=MATCH("ｶﾞ",{"zz";"ガ"},0))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("ß",{"zz";"ss"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=MATCH("ß",{"zz";"ss"},0))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("σ",{"zz";"ς"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=MATCH("σ",{"zz";"ς"},0))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("Ａ",{"zz";"A"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=MATCH("Ａ",{"zz";"A"},0))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("a",{"zz";"A"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=MATCH("a",{"zz";"A"},0))";
  }
}

TEST(BuiltinsMatchCollation, WildcardsKeepFoldedPath) {
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("a*",{"zz";"ABC"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=MATCH("a*",{"zz";"ABC"},0))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("a~*",{"zz";"A*"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=MATCH("a~*",{"zz";"A*"},0))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("a?c",{"zz";"ABC"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=MATCH("a?c",{"zz";"ABC"},0))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("a~*",{"zz";"ab"},0))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=MATCH("a~*",{"zz";"ab"},0))";
  }
}

TEST(BuiltinsMatchCollation, ZhApproximateIsDirectional) {
  {
    const ExcelProfile p = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("A",{"Ａ";"B"},1))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=MATCH("A",{"Ａ";"B"},1))";
  }
  {
    const ExcelProfile p = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("Ａ",{"A";"B"},1))", p);
    EXPECT_TRUE(ExpectHit(v, 1)) << R"(=MATCH("Ａ",{"A";"B"},1))";
  }
  {
    const ExcelProfile p = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhTW};
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("A",{"Ａ";"B"},1))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=MATCH("A",{"Ａ";"B"},1))";
  }
  {
    const ExcelProfile p = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhTW};
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=MATCH("Ａ",{"A";"B"},1))", p);
    EXPECT_TRUE(ExpectHit(v, 1)) << R"(=MATCH("Ａ",{"A";"B"},1))";
  }
}

TEST(BuiltinsMatchApproximate, EqualProbeContinuesRight) {
  const Value v = EvalSource("=MATCH(3,{3,3,3,3},1)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsMatchApproximate, ForeignTypeProbeFallsBackToLinearScan) {
  const Value v = EvalSource("=MATCH(3,{1,\"b\",3,\"a\",5,TRUE,7},1)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsMatchApproximate, UnsortedNumbersCanMiss) {
  const Value v = EvalSource("=MATCH(4,{5,3,9,1,7},1)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsMatchApproximate, BooleanLookupAmongMixedCells) {
  const Value v = EvalSource("=MATCH(TRUE,{TRUE,FALSE,1,0,\"1\"},1)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsMatchApproximate, DescendingIsLinearScan) {
  const Value miss = EvalSource("=MATCH(6,{5,3,9,1,7},-1)");
  ASSERT_TRUE(miss.is_error()) << miss.debug_to_string();
  const Value hit = EvalSource("=MATCH(3,{5,3,9,1,7},-1)");
  ASSERT_TRUE(hit.is_number()) << hit.debug_to_string();
  EXPECT_EQ(hit.as_number(), 2.0);
}

TEST(BuiltinsMatchApproximate, ErrorCellProbeLooksPastToTheNextSameTypeCell) {
  // A smaller cell after the error becomes the candidate.
  const Value smaller = EvalSource("=MATCH(45,{80,70,60,#N/A,40,30,20,10},1)");
  ASSERT_TRUE(smaller.is_number()) << smaller.debug_to_string();
  EXPECT_EQ(smaller.as_number(), 8.0);
  // An equal cell after the error ends the search at the last cell of its run.
  const Value equal = EvalSource("=MATCH(80,{10,20,30,#N/A,80,70,80,90},1)");
  ASSERT_TRUE(equal.is_number()) << equal.debug_to_string();
  EXPECT_EQ(equal.as_number(), 5.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
