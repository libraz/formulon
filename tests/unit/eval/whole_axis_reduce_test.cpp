//
// ROWS / COLUMNS and SUMPRODUCT over a whole column or row read the declared
// size of the array without expanding it.
//
// Sheet L: A1:A5 = "k1","k2","k3",(blank),"k5"; B1:B5 = 10..50; column C is
// empty. Formulas are evaluated as if on sheet H. Expected values are the Mac
// Excel 365 ja-JP results recorded in
// tests/oracle/cases/whole_axis_spill.yaml.

#include <cstddef>
#include <cstdint>
#include <string>

#include "eval/adhoc_eval.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::uint32_t kH = 0U;  // Sheet index of H.
constexpr std::uint32_t kL = 1U;  // Sheet index of L.
constexpr std::uint32_t kHCol = 7U;

// A dense whole column cannot come in under this; the evaluations
// here stay far below it.
constexpr std::size_t kArenaCeilingBytes = 1U << 20;

class WholeAxisReduce : public ::testing::Test {
 protected:
  WholeAxisReduce() : wb_(Workbook::create()) {
    EXPECT_TRUE(static_cast<bool>(wb_.rename_sheet(0U, "H")));
    wb_.add_sheet("L");
    const char* const keys[] = {"k1", "k2", "k3", nullptr, "k5"};
    for (std::uint32_t r = 0; r < 5U; ++r) {
      if (keys[r] != nullptr) {
        EXPECT_TRUE(static_cast<bool>(wb_.set_cell_text(kL, r, 0U, keys[r])));
      }
      EXPECT_TRUE(static_cast<bool>(wb_.set_cell_value(kL, r, 1U, Value::number(10.0 * (r + 1U)))));
    }
  }

  // Read-only evaluation of `formula` anchored at H1; `bytes_` records the
  // arena the evaluation used.
  Value Adhoc(const std::string& formula) {
    Arena arena;
    const Value v = evaluate_formula_text_array(wb_, wb_.sheet(kH), 0U, kHCol, formula, arena, default_registry());
    bytes_ = arena.bytes_used();
    return v;
  }

  double Number(const std::string& formula) {
    const Value v = Adhoc(formula);
    EXPECT_TRUE(v.is_number()) << formula;
    return v.is_number() ? v.as_number() : 0.0;
  }

  void ExpectError(const std::string& formula, ErrorCode code) {
    const Value v = Adhoc(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), code) << formula;
  }

  Workbook wb_;
  std::size_t bytes_ = 0;
};

TEST_F(WholeAxisReduce, RowsOfDerivedColumnIsDeclaredHeight) {
  EXPECT_EQ(Number("ROWS(L!B:B+0)"), 1048576.0);
  EXPECT_LT(bytes_, kArenaCeilingBytes);
}

TEST_F(WholeAxisReduce, RowsOfLetBoundColumnIsDeclaredHeight) {
  EXPECT_EQ(Number("LET(x,L!B:B,ROWS(x))"), 1048576.0);
  EXPECT_LT(bytes_, kArenaCeilingBytes);
}

TEST_F(WholeAxisReduce, RowsOfScalarFunctionOverColumn) {
  EXPECT_EQ(Number("ROWS(ABS(L!B:B))"), 1048576.0);
}

TEST_F(WholeAxisReduce, RowsOfWideDerivedSpanStaysUnderTheCeiling) {
  EXPECT_EQ(Number("ROWS(L!A:J+0)"), 1048576.0);
  EXPECT_EQ(Number("COLUMNS(L!A:J+0)"), 10.0);
  EXPECT_LT(bytes_, kArenaCeilingBytes);
}

TEST_F(WholeAxisReduce, ColumnsOfDerivedRowIsDeclaredWidth) {
  EXPECT_EQ(Number("COLUMNS(L!1:1+0)"), 16384.0);
  EXPECT_EQ(Number("ROWS(L!1:1+0)"), 1.0);
}

TEST_F(WholeAxisReduce, SumproductOfMaskedColumn) {
  EXPECT_EQ(Number("SUMPRODUCT((L!A:A=\"k2\")*L!B:B)"), 20.0);
  EXPECT_LT(bytes_, kArenaCeilingBytes);
}

TEST_F(WholeAxisReduce, SumproductCountsBlankTail) {
  EXPECT_EQ(Number("SUMPRODUCT((L!A:A=\"\")*1)"), 1048572.0);
  EXPECT_LT(bytes_, kArenaCeilingBytes);
}

TEST_F(WholeAxisReduce, SumproductOfTwoColumns) {
  EXPECT_EQ(Number("SUMPRODUCT(L!B:B,L!B:B)"), 5500.0);
}

TEST_F(WholeAxisReduce, SumproductColumnAgainstShortRangeIsValueError) {
  ExpectError("SUMPRODUCT(L!A:A,L!B1:B5)", ErrorCode::Value);
}

TEST_F(WholeAxisReduce, SumproductTailIsSummedRowByRow) {
  // 0.1 added 1048572 times in row order; a product x count would differ in
  // the last bits.
  EXPECT_EQ(Number("SUMPRODUCT((L!A:A=\"\")*0.1)-104857.2"), 1.6156118363142014e-06);
}

TEST_F(WholeAxisReduce, SumproductTailIsScannedForErrors) {
  // Every head cell is a number; only the repeated tail divides by zero.
  ExpectError("SUMPRODUCT(1/(L!B:B*1))", ErrorCode::Div0);
}

TEST_F(WholeAxisReduce, SumproductOfWholeRow) {
  EXPECT_EQ(Number("SUMPRODUCT((L!1:1=\"\")*1)"), 16382.0);
}

// A range from inside the grid to its last row or column declares more cells than one read takes; written out it reads
// as the same range from INDIRECT does.
TEST_F(WholeAxisReduce, LargeWrittenRangeReadsAsTheReturnedOne) {
  const char* const ranges[] = {"L!A2:K1048576", "L!B1:XFD1000", "L!A1:K1000000"};
  const char* const calls[] = {
      "SUM(#)",
      "COUNT(#)",
      "COUNTA(#)",
      "AVERAGE(#)",
      "MAX(#)",
      "MEDIAN(#)",
      "LARGE(#,1)",
      "PRODUCT(#)",
      "COUNTBLANK(#)",
      "COUNTIF(#,\">20\")",
      "SUMIF(#,\">20\")",
      "SUMIF(#,\"\",#)",
      "SUMIFS(#,#,\">20\")",
      "SUMPRODUCT(--(#>20))",
      "SUMPRODUCT(#,#)",
      "CORREL(#,#)",
      "ROWS(#)",
      "COLUMNS(#)",
      "ROWS(#+0)",
      "INDEX(#,3,2)",
      "TEXTJOIN(\",\",TRUE,#)",
  };
  for (const char* range : ranges) {
    for (const char* call : calls) {
      std::string written;
      std::string returned;
      for (const char* c = call; *c != '\0'; ++c) {
        written += *c == '#' ? std::string(range) : std::string(1U, *c);
        returned += *c == '#' ? "INDIRECT(\"" + std::string(range) + "\")" : std::string(1U, *c);
      }
      EXPECT_EQ(Adhoc(written).debug_to_string(), Adhoc(returned).debug_to_string()) << written;
    }
  }
}

// A read refused for its filled size is no error among the values of a function that takes errors as values.
TEST_F(WholeAxisReduce, RefusedReadFailsACountingCall) {
  EXPECT_TRUE(static_cast<bool>(wb_.set_cell_value(kL, 999U, Sheet::kMaxCols - 1U, Value::number(1.0))));
  for (const char* formula : {"COUNT(L!1:1000*1)", "COUNTA(L!1:1000*1)", "TEXTJOIN(\",\",FALSE,L!1:1000)",
                              "SUMIFS(L!1:1000,L!1:1000,\">1\")"}) {
    ExpectError(formula, ErrorCode::Calc);
  }
}

// A function no blank changes reads a range of any declared and filled extent by its filled cells.
TEST_F(WholeAxisReduce, LimitCountsTheFilledCellsWhereBlanksChangeNothing) {
  wb_.add_sheet("F");
  const std::size_t f = wb_.sheet_count() - 1U;
  EXPECT_TRUE(static_cast<bool>(wb_.set_cell_value(f, 0U, 0U, Value::number(1.0))));
  EXPECT_TRUE(static_cast<bool>(wb_.set_cell_value(f, 999U, Sheet::kMaxCols - 1U, Value::number(4.0))));
  struct Row {
    const char* call;
    double rows;   // over 1:1000
    double inner;  // over B1:XFD1000
  };
  const Row rows[] = {
      {"SUM(#)", 5.0, 4.0},
      {"COUNT(#)", 2.0, 1.0},
      {"COUNTA(#)", 2.0, 1.0},
      {"MAX(#)", 4.0, 4.0},
      {"MEDIAN(#)", 2.5, 4.0},
      {"COUNTBLANK(#)", 16383998.0, 16382999.0},
      {"COUNTIF(#,\">0\")", 2.0, 1.0},
      {"COUNTIF(#,\"\")", 16383998.0, 16382999.0},
      {"COUNTIFS(#,\"<>4\")", 16383999.0, 16382999.0},
      {"SUMIF(#,\">0\")", 5.0, 4.0},
      {"SUMPRODUCT(#)", 5.0, 4.0},
      {"SUBTOTAL(9,#)", 5.0, 4.0},
      {"SUBTOTAL(3,#)", 2.0, 1.0},
      {"AGGREGATE(14,6,#,1)", 4.0, 4.0},
  };
  const auto filled_in = [](const char* call, const std::string& range) {
    std::string out;
    for (const char* c = call; *c != '\0'; ++c) {
      out += *c == '#' ? range : std::string(1U, *c);
    }
    return out;
  };
  for (const Row& row : rows) {
    for (const bool inner : {false, true}) {
      const std::string range = inner ? "F!B1:XFD1000" : "F!1:1000";
      const double expected = inner ? row.inner : row.rows;
      for (const std::string& argument : {range, "INDIRECT(\"" + range + "\")"}) {
        const std::string formula = filled_in(row.call, argument);
        const Value v = Adhoc(formula);
        ASSERT_TRUE(v.is_number()) << formula << " " << v.debug_to_string();
        EXPECT_EQ(v.as_number(), expected) << formula;
      }
    }
  }
  const Row whole_sheet[] = {{"SUM(#)", 5.0, 0.0}, {"COUNT(#)", 2.0, 0.0},          {"COUNTA(#)", 2.0, 0.0},
                             {"MAX(#)", 4.0, 0.0}, {"COUNTIF(#,\">0\")", 2.0, 0.0}, {"SUBTOTAL(9,#)", 5.0, 0.0}};
  for (const Row& row : whole_sheet) {
    const Value v = Adhoc(filled_in(row.call, "F!A:XFD"));
    ASSERT_TRUE(v.is_number()) << row.call << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), row.rows) << row.call;
  }
}

// The detail of an error read from filled cells far apart is that of the range's first error, plain or not.
TEST_F(WholeAxisReduce, FilledCellsKeepTheDetailOfTheFirstError) {
  for (const bool plain_first : {true, false}) {
    Workbook wb = Workbook::create();
    wb.add_sheet("E");
    EXPECT_TRUE(static_cast<bool>(plain_first ? wb.set_cell_value(1U, 0U, 0U, Value::error(ErrorCode::Value))
                                              : wb.set_cell_formula(1U, 0U, 0U, "=NOSUCHFN()")));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 2U, 2U, "=\"a\"+1")));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 999U, Sheet::kMaxCols - 1U, Value::number(1.0))));
    const char* const calls[] = {"SUM(", "MAX(", "SUMPRODUCT(", "SUBTOTAL(9,", "AND(", "MEDIAN("};
    std::uint32_t row = 0;
    for (const char* call : calls) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=" + std::string(call) + "E!1:1000)")));
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, "=" + std::string(call) + "E!1:10)")));
      ++row;
    }
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    row = 0;
    for (const char* call : calls) {
      SCOPED_TRACE(call);
      EXPECT_EQ(wb.sheet(0U).resolve_cell_value(row, 0U).debug_to_string(),
                wb.sheet(0U).resolve_cell_value(row, 1U).debug_to_string());
      const auto large = wb.sheet(0U).error_detail_at(row, 0U);
      const auto small = wb.sheet(0U).error_detail_at(row, 1U);
      ASSERT_EQ(large.has_value(), small.has_value());
      if (small.has_value()) {
        EXPECT_EQ(large->code, small->code);
        EXPECT_EQ(large->shape, small->shape);
        EXPECT_EQ(large->sub_type, small->sub_type);
      }
      ++row;
    }
  }
}

// The filled cells come in the order of the range, so its first error and its first value of a kind are the range's.
TEST_F(WholeAxisReduce, FilledCellsKeepTheOrderOfTheRange) {
  wb_.add_sheet("O");
  const std::size_t o = wb_.sheet_count() - 1U;
  const auto put = [&](std::uint32_t row, std::uint32_t col, Value v) {
    EXPECT_TRUE(static_cast<bool>(wb_.set_cell_value(o, row, col, v)));
  };
  for (std::uint32_t row = 0; row < 4U; ++row) {
    put(row, 1U, Value::number(10.0 + row));
    put(row, 2U, Value::number(20.0 + row));
  }
  put(1U, 5U, Value::error(ErrorCode::NA));
  put(3U, 0U, Value::error(ErrorCode::Div0));
  put(999U, Sheet::kMaxCols - 1U, Value::number(23.0));
  ExpectError("SUM(O!1:1000)", ErrorCode::NA);
  ExpectError("SUMPRODUCT(O!1:1000)", ErrorCode::NA);
  const Value count = Adhoc("COUNT(O!1:1000)");
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 9.0);
  const Value mode = Adhoc("AGGREGATE(13,6,O!1:1000)");
  ASSERT_TRUE(mode.is_number()) << mode.debug_to_string();
  EXPECT_EQ(mode.as_number(), 23.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
