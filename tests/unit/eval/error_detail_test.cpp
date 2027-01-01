//
// The rich detail a recalc gives an error cell: a measured `#CALC!` /
// `#VALUE!` origin, an error that arrived from another cell, or nothing for a
// plain error. Also the side record's lifecycle across writes, row edits and
// sheet copies.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_evaluator.h"
#include "cf/cf_types.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/pivot_formula.h"
#include "eval/recalc_engine.h"
#include "eval/received_error_iftab.h"
#include "eval/tree_walker_lazy_table.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/xlsb/ptg.h"
#include "phonetic.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

using Shape = CellErrorDetail::Shape;

constexpr std::uint32_t kC = 2U;
constexpr std::uint32_t kE = 4U;
constexpr std::uint32_t kH = 7U;
constexpr std::uint32_t kX = 23U;

// H1:H3 = 1, 2, 3 and I1:I3 = 10, 20, 30: every empty FILTER below asks for values over 100.
Workbook Book() {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kH, Value::number(r + 1.0))));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kH + 1U, Value::number(10.0 * (r + 1.0)))));
  }
  return wb;
}

void Set(Workbook& wb, std::uint32_t row, std::uint32_t col, const std::string& formula) {
  const Expected<void, Error> set = wb.set_cell_formula(0U, row, col, formula);
  ASSERT_TRUE(static_cast<bool>(set)) << formula;
}

void Recalc(Workbook& wb) {
  const Expected<void, Error> done = wb.ensure_calculated(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(done)) << done.error().message();
}

ErrorCode ErrorAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(0U).resolve_cell_value(row, col);
  EXPECT_TRUE(v.is_error()) << "row " << row << " col " << col;
  return v.is_error() ? v.as_error() : ErrorCode::Null;
}

void ExpectDetail(const Workbook& wb, std::uint32_t row, std::uint32_t col, ErrorCode code, Shape shape,
                  std::uint32_t sub_type = 0U, std::uint32_t iftab = 0U) {
  SCOPED_TRACE("row " + std::to_string(row) + " col " + std::to_string(col));
  EXPECT_EQ(ErrorAt(wb, row, col), code);
  const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row, col);
  ASSERT_TRUE(detail.has_value());
  EXPECT_EQ(detail->code, code);
  EXPECT_EQ(detail->shape, shape);
  if (shape != Shape::kPropagated) {
    EXPECT_EQ(detail->sub_type, sub_type);
  }
  if (shape == Shape::kIftab) {
    EXPECT_EQ(detail->iftab, iftab);
  }
}

void ExpectPlain(const Workbook& wb, std::uint32_t row, std::uint32_t col, ErrorCode code) {
  SCOPED_TRACE("row " + std::to_string(row) + " col " + std::to_string(col));
  EXPECT_EQ(ErrorAt(wb, row, col), code);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(row, col).has_value());
}

constexpr const char* kEmptyFilter = "=FILTER(H1:H3,H1:H3>100)";

// ---------------------------------------------------------------------------
// Classification
// ---------------------------------------------------------------------------

TEST(ErrorDetail, PropagatedThroughAReference) {
  Workbook wb = Book();
  Set(wb, 0U, kC, kEmptyFilter);
  Set(wb, 0U, kE, "=C1");
  Set(wb, 1U, kE, "=C1&\"x\"");
  // C10 is a spill blocked by C11; its detail is the footprint, its readers' is propagated.
  Set(wb, 9U, kC, "=SEQUENCE(3)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 10U, kC, "x")));
  Set(wb, 9U, kE, "=C10");
  Set(wb, 10U, kE, "=LET(x,C10,x)");
  Set(wb, 11U, kE, "=IFERROR(C10,1)+C10");
  Recalc(wb);

  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  ExpectDetail(wb, 0U, kE, ErrorCode::Calc, Shape::kPropagated);
  ExpectDetail(wb, 1U, kE, ErrorCode::Calc, Shape::kPropagated);
  EXPECT_EQ(ErrorAt(wb, 9U, kC), ErrorCode::Spill);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(9U, kC).has_value());
  EXPECT_TRUE(wb.sheet(0U).blocked_spill_footprint_at(9U, kC).has_value());
  ExpectDetail(wb, 9U, kE, ErrorCode::Spill, Shape::kPropagated);
  ExpectDetail(wb, 10U, kE, ErrorCode::Spill, Shape::kPropagated);
  ExpectDetail(wb, 11U, kE, ErrorCode::Spill, Shape::kPropagated);
}

TEST(ErrorDetail, SpillReferenceToBlockedAnchorIsSpill) {
  Workbook wb = Book();
  Set(wb, 9U, kC, "=SEQUENCE(3)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 10U, kC, "x")));
  Set(wb, 9U, kE, "=INDEX(C10#,1)");
  Set(wb, 10U, kE, "=SUM(C10#)");
  Set(wb, 11U, kE, "=C10#");
  // C20 is no anchor at all.
  Set(wb, 12U, kE, "=INDEX(C20#,1)");
  Recalc(wb);

  EXPECT_EQ(ErrorAt(wb, 9U, kE), ErrorCode::Spill);
  EXPECT_EQ(ErrorAt(wb, 10U, kE), ErrorCode::Spill);
  EXPECT_EQ(ErrorAt(wb, 11U, kE), ErrorCode::Spill);
  EXPECT_EQ(ErrorAt(wb, 12U, kE), ErrorCode::Ref);
}

TEST(ErrorDetail, EmptyFilterIsCalcSubTypeThree) {
  Workbook wb = Book();
  const char* formulas[] = {
      kEmptyFilter,
      "=TAKE(H1:H3,0)",
      "=DROP(H1:H3,3)",
      "=TEXTSPLIT(\",\",\",\",,TRUE)",
      // An origin passing through the same formula keeps its form.
      "=FILTER(H1:H3,H1:H3>100)&\"x\"",
      "=ROWS(FILTER(H1:H3,H1:H3>100))",
      "=UNIQUE(FILTER(H1:H3,H1:H3>100))",
  };
  std::uint32_t row = 0;
  for (const char* formula : formulas) {
    Set(wb, row, kC, formula);
    row += 2U;
  }
  Recalc(wb);
  for (std::uint32_t r = 0; r < row; r += 2U) {
    SCOPED_TRACE(formulas[r / 2U]);
    ExpectDetail(wb, r, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  }
}

TEST(ErrorDetail, NestedArraysAndUncalledLambdaHaveTheirSubTypes) {
  Workbook wb = Book();
  Set(wb, 0U, kC, "=BYROW(H1:I2,LAMBDA(r,r))");
  Set(wb, 2U, kC, "=MAP(H1:H2,LAMBDA(x,SEQUENCE(2)))");
  Set(wb, 4U, kC, "=SCAN(0,H1:H2,LAMBDA(a,x,SEQUENCE(2)))");
  Set(wb, 6U, kC, "=MAKEARRAY(2,2,LAMBDA(r,c,SEQUENCE(2)))");
  Set(wb, 8U, kC, "=LAMBDA(x,x)");
  Set(wb, 10U, kC, "=BYCOL(H1:I2,LAMBDA(c,c))");
  Recalc(wb);
  ExpectDetail(wb, 10U, kC, ErrorCode::Calc, Shape::kSubType, 2U);
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 2U);
  ExpectDetail(wb, 2U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
  ExpectDetail(wb, 4U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
  ExpectDetail(wb, 6U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
  ExpectDetail(wb, 8U, kC, ErrorCode::Calc, Shape::kSubType, 24U);
}

TEST(ErrorDetail, ByRowWithoutCallableIsCalcSubTypeOne) {
  Workbook wb = Book();
  Set(wb, 0U, kC, "=BYROW(H1:H2)");
  Set(wb, 2U, kC, "=BYCOL(1)");
  Set(wb, 4U, kC, "=BYROW(FILTER(H1:H2,H1:H2>99),LAMBDA(r,1))");
  Recalc(wb);
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
  ExpectDetail(wb, 2U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
  // An empty FILTER source answers with FILTER's own #CALC!.
  ExpectDetail(wb, 4U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
}

TEST(ErrorDetail, ByRowMultiCellResultSubTypeFollowsItsOrigin) {
  Workbook wb = Book();
  Set(wb, 0U, kC, "=BYROW(H1:I2,LAMBDA(r,r))");
  Set(wb, 2U, kC, "=BYROW(H1:I2,LAMBDA(r,OFFSET(r,0,0)))");
  Set(wb, 4U, kC, "=BYROW(H1:I2,LAMBDA(r,r+0))");
  Set(wb, 6U, kC, "=BYCOL({1,2;3,4},LAMBDA(c,c))");
  Recalc(wb);
  // A multi-cell reference is subType 2, a multi-cell array subType 1.
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 2U);
  ExpectDetail(wb, 2U, kC, ErrorCode::Calc, Shape::kSubType, 2U);
  ExpectDetail(wb, 4U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
  ExpectDetail(wb, 6U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
}

TEST(ErrorDetail, LambdaElementIsCalcSubTypeTwentyFour) {
  Workbook wb = Book();
  Set(wb, 0U, kC, "=BYROW({1;2},LAMBDA(r,IF(r=1,LAMBDA(x,x),5)))");
  Set(wb, 4U, kC, "=REDUCE(0,{1;2},LAMBDA(a,v,LAMBDA(x,x)))");
  Set(wb, 6U, kC, "=MAP({1;2},LAMBDA(v,IF(v=1,LAMBDA(x,x),{1,2})))");
  Recalc(wb);
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 24U);
  ExpectDetail(wb, 4U, kC, ErrorCode::Calc, Shape::kSubType, 24U);
  // A multi-cell array element fails the whole call, whichever element came first.
  ExpectDetail(wb, 6U, kC, ErrorCode::Calc, Shape::kSubType, 1U);
}

TEST(ErrorDetail, CommittedSpillAnchorKeepsItsElementsOrigin) {
  Workbook wb = Book();
  // Every element is an empty FILTER; the spill commits and its anchor holds the first.
  Set(wb, 0U, kE, "=BYROW(H1:H3,LAMBDA(r,FILTER(r,r>100)))");
  Set(wb, 0U, kC, "=SEQUENCE(3)/{1;0;1}");
  Recalc(wb);
  ExpectDetail(wb, 0U, kE, ErrorCode::Calc, Shape::kSubType, 3U);
  EXPECT_EQ(ErrorAt(wb, 2U, kE), ErrorCode::Calc);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(2U, kE).has_value());
  for (std::uint32_t row = 1U; row <= 2U; ++row) {
    const std::optional<CellErrorDetail> element = wb.sheet(0U).spill_element_detail_at(row, kE);
    ASSERT_TRUE(element.has_value());
    EXPECT_EQ(element->code, ErrorCode::Calc);
    EXPECT_EQ(element->shape, Shape::kSubType);
    EXPECT_EQ(element->sub_type, 3U);
  }
  EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(0U, kE).has_value());
  // Classic error elements carry no origin.
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, kC).as_number(), 1.0);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(0U, kC).has_value());
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(1U, kC).has_value());
}

TEST(ErrorDetail, ElementsOfANonErrorAnchorCarryTheOrigin) {
  Workbook wb = Book();
  // The first element is a number; the others are empty FILTERs.
  Set(wb, 0U, kE, "=BYROW(H1:H3,LAMBDA(r,IF(r>1,FILTER(r,r>100),r)))");
  Recalc(wb);
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, kE).as_number(), 1.0);
  EXPECT_EQ(ErrorAt(wb, 1U, kE), ErrorCode::Calc);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(0U, kE).has_value());
  const std::optional<CellErrorDetail> detail = wb.sheet(0U).spill_element_detail_at(1U, kE);
  ASSERT_TRUE(detail.has_value());
  EXPECT_EQ(detail->code, ErrorCode::Calc);
  EXPECT_EQ(detail->shape, Shape::kSubType);
  EXPECT_EQ(detail->sub_type, 3U);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(1U, kE).has_value());
}

TEST(ErrorDetail, LeftErrorOperandWins) {
  Workbook wb = Book();
  Set(wb, 4U, kC, "=BYROW(H1:I2,LAMBDA(r,r))");
  Set(wb, 0U, kE, "=C5&FILTER(H1:H3,H1:H3>100)");
  Set(wb, 1U, kE, "=FILTER(H1:H3,H1:H3>100)&C5");
  Set(wb, 2U, kE, "=C5+FILTER(H1:H3,H1:H3>100)+1");
  Recalc(wb);
  ExpectDetail(wb, 4U, kC, ErrorCode::Calc, Shape::kSubType, 2U);
  ExpectDetail(wb, 0U, kE, ErrorCode::Calc, Shape::kPropagated);
  ExpectDetail(wb, 1U, kE, ErrorCode::Calc, Shape::kSubType, 3U);
  ExpectDetail(wb, 2U, kE, ErrorCode::Calc, Shape::kPropagated);
}

// Mac Excel 16.118 captures: P3 and Q4 hold a rich #VALUE! (sub-type 37), P4 and
// Q3 a plain one; S3 and T4 a made #NAME? (sub-type 1), S4 and T3 a plain one;
// U3:U4 = S3, P3 and V3:V4 = P3, S3. iftab is the function the received error
// passed and ptg the binary operator; a code without detail is a plain error.
TEST(ErrorDetail, ReceivedErrorTakesTheStampsOfItsPath) {
  struct Case {
    const char* formula;
    ErrorCode code;
    bool rich;
    std::uint32_t iftab;
    std::uint32_t ptg;
  };
  constexpr ErrorCode V = ErrorCode::Value;
  constexpr ErrorCode N = ErrorCode::Name;
  const Case cases[] = {
      {"=SUM(P3:P4)", V, true, 0U, 0U},
      {"=SUM(Q3:Q4)", V, false, 0U, 0U},
      {"=SUM(S3:S4)", N, true, 0U, 0U},
      {"=SUM(T3:T4)", N, false, 0U, 0U},
      {"=SUM(U3:U4)", N, true, 0U, 0U},
      {"=SUM(V3:V4)", V, true, 0U, 0U},
      {"=SUM(P3,1)", V, true, 0U, 0U},
      {"=SUM(1,P3)", V, true, 0U, 0U},
      {"=SUM(P3,P4)", V, true, 0U, 0U},
      {"=SUM(P4,P3)", V, false, 0U, 0U},
      {"=SUM(1,P3,P4)", V, true, 0U, 0U},
      {"=SUM(1,P3,S3)", V, true, 0U, 0U},
      {"=P3", V, true, 0U, 0U},
      {"=S3", N, true, 0U, 0U},
      {"=SUM(P3:P4,1)", V, true, 0U, 0U},
      {"=ROUND(P3,1)", V, true, 27U, 0U},
      {"=ROUND(1,P3)", V, true, 27U, 0U},
      {"=ROUND(P3,P4)", V, true, 27U, 0U},
      {"=ROUND(P4,P3)", V, false, 0U, 0U},
      {"=IF(P3,P4)", V, true, 1U, 0U},
      {"=IF(TRUE,P3,P4)", V, true, 0U, 0U},
      {"=P3+P4", V, true, 0U, 3U},
      {"=P3&P4", V, true, 0U, 8U},
      {"=ABS(P3)+P4", V, true, 24U, 3U},
      {"=-P3", V, true, 0U, 0U},
      {"=-ABS(P3)", V, true, 24U, 0U},
      {"=ABS(-P3)", V, true, 24U, 0U},
      {"=ABS(P3+1)", V, true, 24U, 3U},
      {"=SUM(P3+1,1)", V, true, 4U, 3U},
      {"=ABS(SUM(1,P3))", V, true, 24U, 0U},
      {"=LET(x,P3,x)", V, true, 0U, 0U},
      {"=LET(x,P3,ABS(x))", V, true, 24U, 0U},
      {"=LAMBDA(x,ABS(x))(P3)", V, true, 24U, 0U},
      {"=LAMBDA(x,x+1)(P3)", V, true, 0U, 3U},
      {"=LAMBDA(x,SUM(1,x))(P3)", V, true, 0U, 0U},
      {"=LET(f,LAMBDA(x,ABS(x)),f(P3))", V, true, 24U, 0U},
      {"=ABS(S3)", N, true, 0U, 0U},
      {"=SUM(1,S3)", N, true, 0U, 0U},
      {"=S3+1", N, true, 0U, 0U},
      {"=S3&\"x\"", N, true, 0U, 0U},
      {"=ABS(S3)+P3", N, true, 0U, 0U},
      {"=ROUND(S3,P3)", N, true, 0U, 0U},
      {"=IF(FALSE,1,NOSUCHFN(1))", N, false, 0U, 0U},
      // Nested stamps of one kind keep the inner one.
      {"=ABS(ROUND(P3,1))", V, true, 27U, 0U},
      {"=(P3+1)&\"x\"", V, true, 0U, 3U},
      {"=ABS(ROUND(P3,1)+1)", V, true, 27U, 3U},
      // A lazy function's pass-through position stamps no computed value.
      {"=IF(TRUE,P3+1,1)", V, true, 0U, 3U},
      {"=CHOOSE(1,P3+1)", V, true, 0U, 3U},
      {"=CHOOSE(1,P3)", V, true, 0U, 0U},
  };
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  const char* const sources[][2] = {
      {"=GROUPBY(H1:H3,I1:I3,1)", "=\"a\"+1"},        // P
      {"=\"a\"+1", "=GROUPBY(H1:H3,I1:I3,1)"},        // Q
      {nullptr, nullptr},                             // R
      {"=_xlfn.R1C1(1)", "=NOSUCHFN(1)"},             // S
      {"=NOSUCHFN(1)", "=_xlfn.R1C1(1)"},             // T
      {"=_xlfn.R1C1(1)", "=GROUPBY(H1:H3,I1:I3,1)"},  // U
      {"=GROUPBY(H1:H3,I1:I3,1)", "=_xlfn.R1C1(1)"},  // V
  };
  for (std::uint32_t c = 0; c < std::size(sources); ++c) {
    for (std::uint32_t r = 0; r < 2U; ++r) {
      if (sources[c][r] != nullptr) {
        Set(wb, 2U + r, kP + c, sources[c][r]);
      }
    }
  }
  std::uint32_t row = 0;
  for (const Case& entry : cases) {
    Set(wb, row++, kK, entry.formula);
  }
  Set(wb, row, kK, "=IF(FALSE,1,_xlfn.R1C1(1))");
  Recalc(wb);
  ExpectDetail(wb, 2U, kP, ErrorCode::Value, Shape::kSubType, 37U);
  ExpectPlain(wb, 3U, kP, ErrorCode::Value);
  ExpectDetail(wb, 2U, kP + 3U, ErrorCode::Name, Shape::kSubType, 1U);
  ExpectPlain(wb, 3U, kP + 3U, ErrorCode::Name);
  ExpectDetail(wb, row, kK, ErrorCode::Name, Shape::kSubType, 1U);
  row = 0;
  for (const Case& entry : cases) {
    SCOPED_TRACE(entry.formula);
    const std::uint32_t r = row++;
    EXPECT_EQ(ErrorAt(wb, r, kK), entry.code);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(r, kK);
    ASSERT_EQ(detail.has_value(), entry.rich);
    if (!entry.rich) {
      continue;
    }
    EXPECT_EQ(detail->code, entry.code);
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, entry.iftab);
    // The engine records the operator; the Ptg id is the writer's mapping.
    const std::uint32_t ptg =
        detail->binop == 0U ? 0U : io::xlsb::ptg_of_binop(static_cast<parser::BinOp>(detail->binop - 1U));
    EXPECT_EQ(ptg, entry.ptg);
    EXPECT_EQ(detail->ptg, 0U);
  }
}

// The same captures, spilled: an anchor whose own element is a received error
// carries that error's stamps. Spills whose anchor element is plain (Q3:Q4,
// ABS(Q3:Q4)) are left out; the elements are pinned against Excel's saves in
// the rich-value writer tests.
TEST(ErrorDetail, SpillAnchorTakesItsOwnElementsStamps) {
  struct Case {
    const char* formula;
    ErrorCode code;
    bool rich;
    std::uint32_t iftab;
    std::uint32_t ptg;
  };
  constexpr ErrorCode V = ErrorCode::Value;
  constexpr ErrorCode N = ErrorCode::Name;
  const Case cases[] = {
      {"=P3:P4", V, true, 0U, 0U},           {"=S3:S4", N, true, 0U, 0U},      {"=T3:T4", N, false, 0U, 0U},
      {"=ABS(P3:P4)", V, true, 24U, 0U},     {"=P3:P4+1", V, true, 0U, 3U},    {"=ROUND(P3:P4,1)", V, true, 27U, 0U},
      {"=ROUND(1,P3:P4)", V, true, 27U, 0U}, {"=ABS(S3:S4)", N, true, 0U, 0U}, {"=ABS(T3:T4)", N, false, 0U, 0U},
  };
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 3U, kP, "=\"a\"+1");
  Set(wb, 2U, kP + 3U, "=_xlfn.R1C1(1)");
  Set(wb, 3U, kP + 3U, "=NOSUCHFN(1)");
  Set(wb, 2U, kP + 4U, "=NOSUCHFN(1)");
  Set(wb, 3U, kP + 4U, "=_xlfn.R1C1(1)");
  std::uint32_t row = 0;
  for (const Case& entry : cases) {
    Set(wb, row, kX, entry.formula);
    row += 3U;
  }
  Recalc(wb);
  row = 0;
  for (const Case& entry : cases) {
    SCOPED_TRACE(entry.formula);
    const std::uint32_t r = row;
    row += 3U;
    EXPECT_EQ(ErrorAt(wb, r, kX), entry.code);
    EXPECT_EQ(ErrorAt(wb, r + 1U, kX), entry.code);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(r, kX);
    ASSERT_EQ(detail.has_value(), entry.rich);
    if (!entry.rich) {
      continue;
    }
    EXPECT_EQ(detail->code, entry.code);
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, entry.iftab);
    const std::uint32_t ptg =
        detail->binop == 0U ? 0U : io::xlsb::ptg_of_binop(static_cast<parser::BinOp>(detail->binop - 1U));
    EXPECT_EQ(ptg, entry.ptg);
  }
}

// A reshape keeps each element's own error, so the first error a reader meets
// decides its detail by value: M4 and M6 are rich, M5 is a plain #VALUE!. An
// array element SUM reads arrives without SUM's stamp, and MAP adds none to an
// error leaving its LAMBDA (measured on a Mac Excel save: K16, K17,
// and the MAP / BYROW children Y76, Y88).
TEST(ErrorDetail, AReshapedErrorKeepsItsOwnDetail) {
  struct Case {
    const char* formula;
    ErrorCode code;
    bool rich;
  };
  constexpr ErrorCode V = ErrorCode::Value;
  constexpr ErrorCode N = ErrorCode::Name;
  const Case scalars[] = {
      {"=SUM(DROP(M3:M6,2))", V, false},   {"=SUM(SORTBY(M3:M5,{3;2;1}))", V, false}, {"=SUM(VSTACK(Q3,P3))", V, false},
      {"=SUM(TRANSPOSE(M4:M5))", V, true}, {"=SUM(MAP(M4:M5,LAMBDA(x,x)))", V, true}, {"=INDEX(M3:M6,2)", V, true},
      {"=INDEX(M3:M6,3)", V, false},       {"=SUM(ANCHORARRAY(X13))", V, false},
  };
  // Spill anchors, six rows apart in column X.
  const Case anchors[] = {
      {"=M4:M6", V, true},
      {"=SORTBY(M3:M5,{3;2;1})", V, false},
      {"=SORTBY(M3:M6,{4;3;2;1})", N, true},
      {"=FILTER(M3:M6,{FALSE;TRUE;TRUE;TRUE})", V, true},
      {"=INDEX(M3:M6,{2;3;4})", V, true},
      {"=TAKE(M3:M6,-2)", V, false},
      {"=DROP(M3:M6,1)", V, true},
      {"=VSTACK(P3:P4,Q3:Q4)", V, true},
      {"=IF({TRUE,FALSE},P3,Q3)", V, true},
      {"=IF({FALSE,TRUE},P3,Q3)", V, false},
  };
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kM = 12U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kM, Value::number(2.0))));
  Set(wb, 3U, kM, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, kM, "=\"a\"+1");
  Set(wb, 5U, kM, "=_xlfn.R1C1(1)");
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 3U, kP, "=\"a\"+1");
  Set(wb, 2U, kP + 1U, "=\"a\"+1");
  Set(wb, 3U, kP + 1U, "=GROUPBY(H1:H3,I1:I3,1)");
  std::uint32_t row = 0;
  for (const Case& entry : scalars) {
    Set(wb, row++, kK, entry.formula);
  }
  row = 6U;
  for (const Case& entry : anchors) {
    Set(wb, row, kX, entry.formula);
    row += 6U;
  }
  Recalc(wb);
  const auto check = [&wb](const Case& entry, std::uint32_t r, std::uint32_t c) {
    SCOPED_TRACE(entry.formula);
    if (entry.rich) {
      ExpectDetail(wb, r, c, entry.code, Shape::kPropagated);
    } else {
      ExpectPlain(wb, r, c, entry.code);
    }
  };
  row = 0;
  for (const Case& entry : scalars) {
    check(entry, row, kK);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row++, kK);
    if (entry.rich && detail.has_value()) {
      SCOPED_TRACE(entry.formula);
      EXPECT_EQ(detail->iftab, 0U);
      EXPECT_EQ(detail->binop, 0U);
    }
  }
  row = 6U;
  for (const Case& entry : anchors) {
    check(entry, row, kX);
    row += 6U;
  }
  // Each element below an anchor carries the detail of its own error (=M4:M6).
  EXPECT_EQ(ErrorAt(wb, 7U, kX), V);
  EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(7U, kX).has_value());
  const std::optional<CellErrorDetail> element = wb.sheet(0U).spill_element_detail_at(8U, kX);
  ASSERT_TRUE(element.has_value());
  EXPECT_EQ(element->code, N);
  EXPECT_EQ(element->shape, Shape::kPropagated);
}

// No LAMBDA helper stamps an error leaving its body: a received error keeps the
// stamps of its path inside the body, a made one stays plain, and a function
// over the helper's result stamps as over any computed value (measured on a
// Mac Excel save).
TEST(ErrorDetail, ALambdaHelperAddsNoStampToItsBodysError) {
  struct Case {
    const char* formula;
    ErrorCode code;
    bool rich;
    std::uint32_t iftab;
    std::uint32_t binop = 0U;
  };
  constexpr ErrorCode V = ErrorCode::Value;
  constexpr ErrorCode D = ErrorCode::Div0;
  constexpr std::uint32_t kAdd = static_cast<std::uint32_t>(parser::BinOp::Add) + 1U;
  const Case scalars[] = {
      {"=SUM(MAP(M4:M5,LAMBDA(x,x)))", V, true, 0U},
      {"=SUM(BYROW(M4:M5,LAMBDA(r,r)))", V, true, 0U},
      {"=SUM(SCAN(0,M4:M5,LAMBDA(a,x,x)))", V, true, 0U},
      {"=SUM(BYCOL(AK1:AL1,LAMBDA(c,c)))", V, true, 0U},
      {"=SUM(MAKEARRAY(2,1,LAMBDA(r,c,INDEX(M4:M5,r))))", V, true, 0U},
      {"=SUM(REDUCE(0,M4,LAMBDA(a,x,x)))", V, true, 0U},
      {"=REDUCE(0,M4,LAMBDA(a,x,x))", V, true, 0U},
      {"=REDUCE(0,{1},LAMBDA(a,x,P3))", V, true, 0U},
      {"=REDUCE(0,{1},LAMBDA(a,x,ABS(P3)))", V, true, 24U},
      {"=REDUCE(0,M4,LAMBDA(a,x,ABS(x)))", V, true, 24U},
      {"=REDUCE(0,{1},LAMBDA(a,x,ABS(\"a\")))", V, false, 0U},
      {"=REDUCE(0,{1},LAMBDA(a,x,1/0))", D, false, 0U},
      {"=ABS(REDUCE(0,{1},LAMBDA(a,x,P3)))", V, true, 24U},
      {"=SUM(MAP({1;2},LAMBDA(x,P3)))", V, true, 0U},
      {"=ABS(MAP({1},LAMBDA(x,P3)))", V, true, 24U},
      // An error the body computes arrives by value; one it returns as read, through any callback, does not.
      {"=SUM(REDUCE(0,M4,LAMBDA(a,x,x+\"z\")))", V, true, 4U, kAdd},
      {"=ABS(REDUCE(0,M4,LAMBDA(a,x,x+\"z\")))", V, true, 24U, kAdd},
      {"=ABS(REDUCE(0,M4,Fn))", V, true, 24U},
      {"=ABS(LAMBDA(x,x)(M4))", V, true, 24U},
      {"=REDUCE(0,M4,Fn)", V, true, 0U},
      {"=SUM(REDUCE(0,M4,Fn))", V, true, 0U},
      {"=SUM(LET(f,LAMBDA(a,x,x),REDUCE(0,M4,f)))", V, true, 0U},
      {"=SUM(LAMBDA(x,x)(M4))", V, true, 0U},
  };
  // Spill anchors, six rows apart in column Y.
  const Case anchors[] = {
      {"=MAP({1;2},LAMBDA(x,P3))", V, true, 0U},
      {"=SCAN(0,{1;2},LAMBDA(a,x,P3))", V, true, 0U},
      {"=BYROW({1;2},LAMBDA(r,P3))", V, true, 0U},
      {"=BYCOL({1,2},LAMBDA(c,P3))", V, true, 0U},
      {"=MAKEARRAY(2,1,LAMBDA(r,c,P3))", V, true, 0U},
      {"=MAP({1;2},LAMBDA(x,ABS(\"a\")))", V, false, 0U},
      {"=SCAN(0,{1;2},LAMBDA(a,x,ABS(\"a\")))", V, false, 0U},
      {"=BYROW({1;2},LAMBDA(r,ABS(\"a\")))", V, false, 0U},
      {"=BYCOL({1,2},LAMBDA(c,ABS(\"a\")))", V, false, 0U},
      {"=MAKEARRAY(2,1,LAMBDA(r,c,ABS(\"a\")))", V, false, 0U},
      {"=MAP({1;2},LAMBDA(x,1/0))", D, false, 0U},
      {"=SCAN(0,{1;2},LAMBDA(a,x,1/0))", D, false, 0U},
      {"=MAKEARRAY(2,1,LAMBDA(r,c,1/0))", D, false, 0U},
  };
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kM = 12U;
  constexpr std::uint32_t kP = 15U;
  constexpr std::uint32_t kY = 24U;
  constexpr std::uint32_t kAK = 36U;
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kM, Value::number(2.0))));
  Set(wb, 3U, kM, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, kM, "=\"a\"+1");
  Set(wb, 5U, kM, "=_xlfn.R1C1(1)");
  Set(wb, 0U, kAK, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 0U, kAK + 1U, "=\"a\"+1");
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fn", "LAMBDA(a,x,x)")));
  std::uint32_t row = 2U;
  for (const Case& entry : scalars) {
    Set(wb, row++, kK, entry.formula);
  }
  row = 2U;
  for (const Case& entry : anchors) {
    Set(wb, row, kY, entry.formula);
    row += 6U;
  }
  Recalc(wb);
  const auto check = [&wb](const Case& entry, std::uint32_t r, std::uint32_t c) {
    SCOPED_TRACE(entry.formula);
    EXPECT_EQ(ErrorAt(wb, r, c), entry.code);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(r, c);
    ASSERT_EQ(detail.has_value(), entry.rich);
    if (entry.rich) {
      EXPECT_EQ(detail->shape, Shape::kPropagated);
      EXPECT_EQ(detail->iftab, entry.iftab);
      EXPECT_EQ(detail->binop, entry.binop);
    }
  };
  row = 2U;
  for (const Case& entry : scalars) {
    check(entry, row++, kK);
  }
  row = 2U;
  for (const Case& entry : anchors) {
    check(entry, row, kY);
    row += 6U;
  }
}

// An Analysis-ToolPak function answers its own plain #VALUE! for a reference of more than one cell in a
// single-value argument, and for an error it reads in a range argument; a one-cell received error stays received.
TEST(ErrorDetail, AnalysisToolPakAnswerIsPlain) {
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  // P3 holds a rich #VALUE!, P4 is 1; X1# spills that error above a 1.
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 3U, kP, Value::number(1.0))));
  Set(wb, 0U, kX, "=IF(SEQUENCE(2)=1,P3,1)");
  const char* const plain[] = {
      "=QUOTIENT(X1#,1)",    "=QUOTIENT(1,X1#)",  "=IMABS(X1#)",
      "=BESSELJ(1,X1#)",     "=ERF.PRECISE(X1#)", "=CONVERT(X1#,\"m\",\"cm\")",
      "=GCD(P3:P4)",         "=GCD(1,1,P3:P4)",   "=GCD(1,P3:P4)",
      "=GCD(X1#)",           "=LCM(P3:P4)",       "=LCM(1,X1#)",
      "=MULTINOMIAL(P3:P4)", "=MULTINOMIAL(X1#)", "=FVSCHEDULE(1,P3:P4)",
      "=FVSCHEDULE(X1#,1)",  "=FACTDOUBLE(X1#)",  "=SQRTPI(X1#)",
  };
  std::uint32_t row = 0;
  for (const char* formula : plain) {
    Set(wb, row++, kK, formula);
  }
  Set(wb, row, kK, "=QUOTIENT(P3,1)");
  Set(wb, row + 1U, kK, "=GCD(P3)");
  Recalc(wb);
  row = 0;
  for (const char* formula : plain) {
    SCOPED_TRACE(formula);
    ExpectPlain(wb, row++, kK, ErrorCode::Value);
  }
  ExpectDetail(wb, row, kK, ErrorCode::Value, Shape::kPropagated);
  EXPECT_TRUE(wb.sheet(0U).error_detail_at(row + 1U, kK).has_value());
}

// A lazy Analysis-ToolPak function answers the same plain #VALUE! for a reference of more than one cell in a
// value argument, where an array lifts.
TEST(ErrorDetail, LazyAnalysisToolPakRangeArgumentIsPlainValue) {
  constexpr std::uint32_t kK = 10U;
  Workbook wb = Book();
  Set(wb, 0U, kX, "=SEQUENCE(2)");
  const char* const plain[] = {
      "=EDATE(H1:H2,1)",
      "=EOMONTH(40000,H1:H2)",
      "=YEARFRAC(H1:H2,41000)",
      "=WEEKNUM(H1:H2)",
      "=WEEKNUM(1,H1:H2)",
      "=COUPNUM(H1:H2,41000,1)",
      "=EDATE(X1#,1)",
      "=PRICE(40000,41000,0.05,H1:H2,100,1)",
      "=DISC(40000,41000,95,100,H:H)",
      "=SERIESSUM(H1:H2,1,1,{1,2,3})",
      "=SERIESSUM(2,H1:H2,1,{1,2,3})",
      "=SERIESSUM(2,1,X1#,{1,2,3})",
      "=XNPV(H1:H2,{-100,110},{40000,40365})",
      "=XNPV(X1#,{-100,110},{40000,40365})",
      "=XIRR({-100,110},{40000,40365},H1:H2)",
  };
  std::uint32_t row = 0;
  for (const char* formula : plain) {
    Set(wb, row++, kK, formula);
  }
  Set(wb, row, kK, "=EDATE(H1,1)");
  Set(wb, row + 1U, kK, "=INDEX(EDATE({40000;40100},1),2)");
  Recalc(wb);
  row = 0;
  for (const char* formula : plain) {
    SCOPED_TRACE(formula);
    ExpectPlain(wb, row++, kK, ErrorCode::Value);
  }
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(row, kK).as_number(), 32.0);
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(row + 1U, kK).as_number(), 40131.0);
}

// WEEKNUM reads both arguments before it answers, and the first error argument is still the result with its own
// detail, a rich one included.
TEST(ErrorDetail, WeeknumReportsItsFirstErrorArgument) {
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  // P3 holds a rich #VALUE!; P5 a plain #DIV/0!.
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U, kP, Value::error(ErrorCode::Div0))));
  Set(wb, 0U, kK, "=WEEKNUM(P3,P5)");
  Set(wb, 1U, kK, "=WEEKNUM(P5,P3)");
  Set(wb, 2U, kK, "=WEEKNUM(P3,TRUE)");
  Set(wb, 3U, kK, "=P3");
  Set(wb, 4U, kK, "=P5");
  Recalc(wb);
  ExpectDetail(wb, 0U, kK, ErrorCode::Value, Shape::kPropagated);
  EXPECT_EQ(ErrorAt(wb, 1U, kK), ErrorCode::Div0);
  EXPECT_EQ(wb.sheet(0U).error_detail_at(1U, kK).has_value(), wb.sheet(0U).error_detail_at(4U, kK).has_value());
  ExpectDetail(wb, 2U, kK, ErrorCode::Value, Shape::kPropagated);
  ExpectDetail(wb, 3U, kK, ErrorCode::Value, Shape::kPropagated);
}

// A computed array side carries into a paired call as its value: each element after the first keeps the detail
// the same array gives a call that does not pair.
TEST(ErrorDetail, PairedComputedArraySideKeepsItsElementDetail) {
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kL = 11U;
  constexpr std::uint32_t kM = 12U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  // P3 holds a rich #VALUE!.
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kM, Value::number(40000.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kM, Value::number(40200.0))));
  Set(wb, 0U, kK, "=EDATE(M1:M2,{1;2;3;4}+P3)");
  Set(wb, 0U, kL, "=EDATE(M1,{1;2;3;4}+P3)");
  Recalc(wb);
  EXPECT_EQ(ErrorAt(wb, 0U, kK), ErrorCode::Value);
  for (std::uint32_t row = 1U; row < 4U; ++row) {
    SCOPED_TRACE(row);
    EXPECT_EQ(ErrorAt(wb, row, kK), ErrorAt(wb, row, kL));
    const std::optional<CellErrorDetail> paired = wb.sheet(0U).error_detail_at(row, kK);
    const std::optional<CellErrorDetail> alone = wb.sheet(0U).error_detail_at(row, kL);
    ASSERT_EQ(paired.has_value(), alone.has_value());
    if (paired.has_value()) {
      EXPECT_EQ(paired->code, alone->code);
      EXPECT_EQ(paired->shape, alone->shape);
      EXPECT_EQ(paired->sub_type, alone->sub_type);
      EXPECT_EQ(paired->iftab, alone->iftab);
    }
  }
}

// ---------------------------------------------------------------------------
// The measured (function, argument position) iftab table.
// ---------------------------------------------------------------------------

TEST(ReceivedErrorIftab, AFunctionThatCoercesTheErrorCarriesItsId) {
  EXPECT_EQ(eval::received_error_iftab("ABS", 1U, true), 24U);
  // A newer function's id is the internal one Excel writes.
  EXPECT_EQ(eval::received_error_iftab("SEQUENCE", 1U, true), 632U);
  EXPECT_EQ(eval::received_error_iftab("SORT", 1U, true), 615U);
}

TEST(ReceivedErrorIftab, APositionIsMeasuredOnItsOwn) {
  // IF carries iftab at its condition only; NPV at its rate only.
  EXPECT_EQ(eval::received_error_iftab("IF", 1U, true), 1U);
  EXPECT_EQ(eval::received_error_iftab("IF", 2U, true), 0U);
  EXPECT_EQ(eval::received_error_iftab("NPV", 1U, true), 11U);
  EXPECT_EQ(eval::received_error_iftab("NPV", 2U, true), 0U);
  // Z.TEST and ZTEST carry iftab at x and sigma, not at the array.
  EXPECT_EQ(eval::received_error_iftab("Z.TEST", 1U, true), 0U);
  EXPECT_EQ(eval::received_error_iftab("Z.TEST", 2U, true), 542U);
  EXPECT_EQ(eval::received_error_iftab("Z.TEST", 3U, true), 542U);
  EXPECT_EQ(eval::received_error_iftab("ZTEST", 1U, true), 0U);
  EXPECT_EQ(eval::received_error_iftab("ZTEST", 2U, true), 324U);
  EXPECT_EQ(eval::received_error_iftab("ZTEST", 3U, true), 324U);
  // Past the sweep, a variadic position folds into its last measured group.
  EXPECT_EQ(eval::received_error_iftab("NPV", 12U, true), 0U);
  EXPECT_EQ(eval::received_error_iftab("SUM", 1U, true), 0U);
  EXPECT_EQ(eval::received_error_iftab("NOSUCHFUNCTION", 1U, true), 0U);
  EXPECT_EQ(eval::received_error_iftab("ABS", 0U, true), 0U);
}

TEST(ReceivedErrorIftab, PositionsPastSixAndNamesTableIdsCarryTheirIds) {
  struct Row {
    const char* fn;
    std::uint32_t argpos;
    std::uint32_t iftab;
  };
  const Row rows[] = {
      {"GROUPBY", 7U, 666U},
      {"PIVOTBY", 11U, 667U},
      {"FORECAST.ETS.CONFINT", 7U, 599U},
      {"VDB", 7U, 222U},
      // Field-name arguments repeat in pairs from position 5, so 7 folds onto 5 and 8 onto the item at 6.
      {"GETPIVOTDATA", 7U, 358U},
      {"GETPIVOTDATA", 8U, 0U},
      {"FLOOR.PRECISE", 1U, 547U},
      {"INDIRECT", 1U, 148U},
  };
  for (const Row& row : rows) {
    EXPECT_EQ(eval::received_error_iftab(row.fn, row.argpos, true), row.iftab) << row.fn << " " << row.argpos;
  }
}

TEST(ReceivedErrorIftab, APlainPositionDropsTheOrigin) {
  EXPECT_FALSE(eval::received_error_iftab("SUMIFS", 1U, true).has_value());
  EXPECT_FALSE(eval::received_error_iftab("MAXIFS", 1U, true).has_value());
  EXPECT_EQ(eval::received_error_iftab("SUMIFS", 2U, true), 0U);
}

TEST(ReceivedErrorIftab, AComputedValueTakesTheFunctionsOwnId) {
  EXPECT_EQ(eval::received_error_iftab("SUM", 1U, false), 4U);
  EXPECT_EQ(eval::received_error_iftab("SUM", 2U, false), 4U);
  EXPECT_EQ(eval::received_error_iftab("ABS", 1U, false), 24U);
  EXPECT_EQ(eval::received_error_iftab("NOSUCHFUNCTION", 1U, false), 0U);
}

TEST(ErrorDetail, TextCapCarriesItsIftab) {
  Workbook wb = Book();
  Set(wb, 0U, kC, "=CONCAT(REPT(\"a\",20000),REPT(\"a\",20000))");
  Set(wb, 1U, kC, "=TEXTJOIN(\",\",TRUE,REPT(\"a\",20000),REPT(\"a\",20000))");
  Recalc(wb);
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kIftab, 9U, 606U);
  ExpectDetail(wb, 1U, kC, ErrorCode::Calc, Shape::kIftab, 9U, 605U);
}

TEST(ErrorDetail, GroupbyFunctionArgumentIsValueSubType37) {
  Workbook wb = Book();
  Set(wb, 0U, kC, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, kC, "=\"a\"+1");
  Set(wb, 5U, kC, "=1/0");
  Recalc(wb);
  ExpectDetail(wb, 0U, kC, ErrorCode::Value, Shape::kSubType, 37U);
  ExpectPlain(wb, 4U, kC, ErrorCode::Value);
  ExpectPlain(wb, 5U, kC, ErrorCode::Div0);
}

TEST(ErrorDetail, IfIsErrorFallbackIsPropagated) {
  Workbook wb = Book();
  Set(wb, 9U, kC, "=BYROW(H1:I2,LAMBDA(r,r))");
  Set(wb, 0U, kE, "=IF(ISERROR(FILTER(H1:H3,H1:H3>100)),C10,0)");
  Set(wb, 1U, kE, "=IFERROR(FILTER(H1:H3,H1:H3>100),C10)");
  // The consumed GROUPBY origin does not label the fallback's own error.
  Set(wb, 2U, kE, "=IFERROR(GROUPBY(H1:H3,I1:I3,1),\"a\"+1)");
  Recalc(wb);
  ExpectDetail(wb, 9U, kC, ErrorCode::Calc, Shape::kSubType, 2U);
  ExpectDetail(wb, 0U, kE, ErrorCode::Calc, Shape::kPropagated);
  ExpectDetail(wb, 1U, kE, ErrorCode::Calc, Shape::kPropagated);
  ExpectPlain(wb, 2U, kE, ErrorCode::Value);
}

TEST(ErrorDetail, UnknownProducerIsPlain) {
  Workbook wb = Book();
  // TOCOL left with nothing is not measured.
  Set(wb, 0U, kC, "=TOCOL({1,2}/0,2)");
  Recalc(wb);
  ExpectPlain(wb, 0U, kC, ErrorCode::Calc);
}

TEST(ErrorDetail, ACellRecomputedToANumberClearsItsDetail) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kX, Value::number(100.0))));
  Set(wb, 0U, kC, "=SUM(FILTER(H1:H3,H1:H3>X1))");
  Recalc(wb);
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kX, Value::number(0.0))));
  Recalc(wb);
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, kC).as_number(), 6.0);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(0U, kC).has_value());
  EXPECT_FALSE(wb.sheet(0U).has_error_details());
}

TEST(ErrorDetail, AWriteClearsTheDetail) {
  Workbook wb = Book();
  Set(wb, 0U, kC, kEmptyFilter);
  Set(wb, 1U, kC, kEmptyFilter);
  Recalc(wb);
  ASSERT_TRUE(wb.sheet(0U).error_detail_at(0U, kC).has_value());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kC, Value::number(1.0))));
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(0U, kC).has_value());
  Set(wb, 1U, kC, "=1");
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(1U, kC).has_value());
  EXPECT_FALSE(wb.sheet(0U).has_error_details());
}

TEST(ErrorDetail, RowInsertAndDeleteRemapTheDetail) {
  Workbook wb = Book();
  Set(wb, 4U, kC, kEmptyFilter);
  Recalc(wb);
  // Rows 4 onward, below H1:H3, so the formula text and its cached error stay.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 3U, 2U)));
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(4U, kC).has_value());
  ExpectDetail(wb, 6U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 3U, 1U)));
  ExpectDetail(wb, 5U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 5U, 1U)));
  EXPECT_FALSE(wb.sheet(0U).has_error_details());
}

TEST(ErrorDetail, CopySheetCopiesTheDetails) {
  Workbook wb = Book();
  Set(wb, 0U, kC, kEmptyFilter);
  Recalc(wb);
  const Expected<std::size_t, Error> copied = wb.copy_sheet(0U, 1U, std::nullopt);
  ASSERT_TRUE(static_cast<bool>(copied)) << copied.error().message();
  const std::optional<CellErrorDetail> detail = wb.sheet(copied.value()).error_detail_at(0U, kC);
  ASSERT_TRUE(detail.has_value());
  EXPECT_EQ(detail->sub_type, 3U);
  EXPECT_TRUE(wb.sheet(copied.value()).has_error_details());
}

// ---------------------------------------------------------------------------
// Evaluations that never commit
// ---------------------------------------------------------------------------

TEST(ErrorDetail, CfAtAnErrorCellKeepsItsDetail) {
  Workbook wb = Book();
  Set(wb, 0U, kC, kEmptyFilter);
  Recalc(wb);
  ASSERT_TRUE(wb.sheet(0U).error_detail_at(0U, kC).has_value());

  Sheet& sheet = wb.sheet(0U);
  Arena arena;
  eval::EvalState state;
  const eval::EvalContext eval_ctx(wb, sheet, state);
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  // A rule whose formula produces and consumes errors of other origins.
  rule.formula1 = "ISERROR(BYROW($H$1:$I$2,LAMBDA(r,r)))";
  cf::CFEvalContext ctx;
  ctx.anchor = CellAddress{0U, kC};
  ctx.target = CellAddress{0U, kC};
  ctx.arena = &arena;
  ctx.registry = &eval::default_registry();
  ctx.eval_ctx = &eval_ctx;
  EXPECT_TRUE(cf::match_rule(rule, sheet.resolve_cell_value(0U, kC), ctx));

  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  Recalc(wb);
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
}

TEST(ErrorDetail, CalculatedFieldLeavesTheEnclosingOriginAlone) {
  const eval::ScopedEvalProfile profile(mac_365_en_us_profile());
  pivot::PivotCache cache;
  cache.set_cache_id(1U);
  cache.mutable_fields().push_back(pivot::PivotCacheField{"Amt", {}});
  eval::PivotFormulaEvaluator host;
  std::vector<pivot::FormulaRef> refs;
  const Expected<std::uint32_t, Error> id =
      host.compile("=ISERROR(1/0)", pivot::FormulaScope{&cache, std::nullopt}, &refs, nullptr);
  ASSERT_TRUE(static_cast<bool>(id)) << id.error().message();

  const eval::ErrorOriginScope cell_scope;
  eval::note_calc_sub_type(3U);
  const Value v = host.evaluate(id.value(), nullptr, 0U);
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
  EXPECT_EQ(eval::error_origin(), eval::ErrorOrigin::kMeasured);
  EXPECT_EQ(eval::noted_error_detail().sub_type, 3U);
}

// ---------------------------------------------------------------------------
// The side record itself
// ---------------------------------------------------------------------------

TEST(ErrorDetail, DetailInRectangleSeesOnlyItsOwnCells) {
  Sheet sheet("Sheet1");
  EXPECT_FALSE(sheet.has_error_detail_in(0U, 0U, 100U, 100U));
  sheet.set_error_detail(3U, 4U, CellErrorDetail{ErrorCode::Value, Shape::kSubType, 37U, 0U});
  // Inside, and on each edge of the rectangle.
  EXPECT_TRUE(sheet.has_error_detail_in(0U, 0U, 10U, 10U));
  EXPECT_TRUE(sheet.has_error_detail_in(3U, 4U, 3U, 4U));
  EXPECT_TRUE(sheet.has_error_detail_in(3U, 0U, 9U, 4U));
  EXPECT_TRUE(sheet.has_error_detail_in(0U, 4U, 3U, 9U));
  // Outside: rows above / below, columns left / right within the row span.
  EXPECT_FALSE(sheet.has_error_detail_in(0U, 0U, 2U, 10U));
  EXPECT_FALSE(sheet.has_error_detail_in(4U, 0U, 10U, 10U));
  EXPECT_FALSE(sheet.has_error_detail_in(0U, 0U, 10U, 3U));
  EXPECT_FALSE(sheet.has_error_detail_in(0U, 5U, 10U, 10U));
}

TEST(ErrorDetail, SideRecordCountGuardsEveryAccessor) {
  Sheet sheet("Sheet1");
  EXPECT_FALSE(sheet.has_error_details());
  EXPECT_FALSE(sheet.error_detail_at(0U, 0U).has_value());
  sheet.clear_error_detail(0U, 0U);
  sheet.set_error_detail(1U, 2U, CellErrorDetail{ErrorCode::Calc, Shape::kSubType, 3U, 0U});
  sheet.set_error_detail(4U, 5U, CellErrorDetail{ErrorCode::Spill, Shape::kPropagated, 0U, 0U});
  EXPECT_TRUE(sheet.has_error_details());
  EXPECT_EQ(sheet.error_details().size(), 2U);
  sheet.clear_error_detail(1U, 2U);
  EXPECT_FALSE(sheet.error_detail_at(1U, 2U).has_value());
  EXPECT_TRUE(sheet.has_error_details());
  sheet.replace_error_details({{CellAddress{7U, 8U}, CellErrorDetail{ErrorCode::Calc, Shape::kPropagated, 0U, 0U}}});
  EXPECT_FALSE(sheet.error_detail_at(4U, 5U).has_value());
  ASSERT_TRUE(sheet.error_detail_at(7U, 8U).has_value());
  sheet.replace_error_details({});
  EXPECT_FALSE(sheet.has_error_details());
}

TEST(ErrorDetail, RestoreRecordsTheLoadedDetail) {
  Workbook wb = Book();
  Set(wb, 0U, kC, kEmptyFilter);
  ASSERT_TRUE(static_cast<bool>(
      wb.restore_error_detail(0U, 0U, kC, ErrorCode::Calc, CellErrorDetail{ErrorCode::Calc, Shape::kSubType, 3U, 0U})));
  ExpectDetail(wb, 0U, kC, ErrorCode::Calc, Shape::kSubType, 3U);
  EXPECT_FALSE(static_cast<bool>(wb.restore_error_detail(5U, 0U, kC, ErrorCode::Calc, CellErrorDetail{})));
}

// The detail lives beside the cell store, never in it.
// ---------------------------------------------------------------------------
// Origin handles
// ---------------------------------------------------------------------------

TEST(ErrorHandle, EqualityIgnoresTheHandle) {
  static_assert(sizeof(Value) == 24U, "the handle lives in the error arm");
  const Value with = Value::error(ErrorCode::Value, 7U);
  EXPECT_EQ(with.error_handle(), 7U);
  EXPECT_EQ(with, Value::error(ErrorCode::Value));
  EXPECT_NE(with, Value::error(ErrorCode::Name, 7U));
  EXPECT_EQ(with.as_error(), ErrorCode::Value);
  EXPECT_EQ(with.without_error_handle().error_handle(), 0U);
  EXPECT_EQ(with.without_error_handle(), with);
  EXPECT_EQ(Value::error(ErrorCode::NA).error_handle(), 0U);
  EXPECT_EQ(Value::number(7.0).error_handle(), 0U);
  EXPECT_EQ(Value::number(7.0).without_error_handle(), Value::number(7.0));
}

TEST(ErrorHandle, TheTableLivesForTheOutermostScope) {
  const CellErrorDetail detail{ErrorCode::Value, Shape::kPropagated, 0U, 0U};
  EXPECT_EQ(eval::mint_error_handle(detail), 0U);
  EXPECT_FALSE(eval::error_handles_minted());
  {
    const eval::ErrorOriginScope outer;
    EXPECT_EQ(eval::mint_error_handle(detail), 1U);
    {
      const eval::ErrorOriginScope inner;
      CellErrorDetail stamped = detail;
      stamped.iftab = 27U;
      EXPECT_EQ(eval::mint_error_handle(stamped), 2U);
    }
    ASSERT_TRUE(eval::error_handle_detail(2U).has_value());
    EXPECT_EQ(eval::error_handle_detail(2U)->iftab, 27U);
    EXPECT_EQ(eval::error_handle_detail(1U)->iftab, 0U);
    EXPECT_FALSE(eval::error_handle_detail(0U).has_value());
    EXPECT_FALSE(eval::error_handle_detail(3U).has_value());
  }
  EXPECT_FALSE(eval::error_handles_minted());
  EXPECT_FALSE(eval::error_handle_detail(1U).has_value());
}

// A read of a rich cell mints a handle; the cell, spill and memo stores keep none.
TEST(ErrorHandle, ReadsMintAndStoresKeepNoHandle) {
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("rich", "=Sheet1!$P$3")));
  Set(wb, 0U, kK, "=P3");
  Set(wb, 1U, kK, "=LET(x,P3,x)");
  Set(wb, 2U, kK, "=rich");
  Set(wb, 3U, kK, "=SUM(P3:P4)");
  Set(wb, 4U, kK, "={1;1}*P3");
  eval::reset_error_handle_mints();
  reset_error_handle_strips();
  Recalc(wb);
  EXPECT_GT(eval::error_handle_mints(), 0U);
  EXPECT_GT(error_handle_strips(), 0U);
  for (std::uint32_t row = 0; row < 6U; ++row) {
    SCOPED_TRACE("row " + std::to_string(row));
    const Value stored = wb.sheet(0U).resolve_cell_value(row, kK);
    ASSERT_TRUE(stored.is_error());
    EXPECT_EQ(stored.as_error(), ErrorCode::Value);
    EXPECT_EQ(stored.error_handle(), 0U);
  }
  EXPECT_FALSE(eval::error_handles_minted());

  eval::EvalState state;
  state.memoize(&wb.sheet(0U), 0U, 0U, Value::error(ErrorCode::Value, 3U));
  const Value* memo = state.lookup_memo(&wb.sheet(0U), 0U, 0U);
  ASSERT_NE(memo, nullptr);
  EXPECT_EQ(memo->error_handle(), 0U);
}

// Plain errors and details outside every read rectangle cost the table nothing.
TEST(ErrorHandle, PlainErrorsAndUnreadDetailsDoNoWork) {
  constexpr std::uint32_t kK = 10U;
  Workbook wb = Book();
  Sheet& sheet = wb.sheet(0U);
  for (std::uint32_t r = 0; r < 3U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 0U, Value::error(ErrorCode::NA))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(r + 1.0))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 20U, 20U, Value::error(ErrorCode::Value))));
  sheet.set_error_detail(20U, 20U, CellErrorDetail{ErrorCode::Value, Shape::kSubType, 37U, 0U});
  Set(wb, 0U, kK, "=SUM(A1:A3)");
  Set(wb, 1U, kK, "=VLOOKUP(1,A1:B3,2,FALSE)");
  Set(wb, 2U, kK, "=SORT(A1:A3)");
  Set(wb, 6U, kK, "=SUM(A1:B3,T1:T20)");
  eval::reset_error_handle_mints();
  reset_error_handle_strips();
  Recalc(wb);
  EXPECT_EQ(eval::error_handle_mints(), 0U);
  EXPECT_EQ(error_handle_strips(), 0U);
  EXPECT_EQ(ErrorAt(wb, 0U, kK), ErrorCode::NA);
}

// Array results are scanned for a stampable error only inside an evaluation that minted a handle: the table
// ends with each cell's evaluation, so a handle in one cell costs the next cell's array calls nothing.
TEST(ErrorHandle, ArrayResultsAreScannedOnlyWhileAHandleLives) {
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 0U, kK, "=SORT(SEQUENCE(50)*2)");
  Set(wb, 6U, kK, "=SUM(P3)");
  Set(wb, 7U, kK, "=SUM(SORT(SEQUENCE(50)*2))");
  eval::reset_error_handle_mints();
  eval::reset_error_stamp_scans();
  Recalc(wb);
  EXPECT_GT(eval::error_handle_mints(), 0U);
  EXPECT_EQ(eval::error_stamp_scans(), 0U);
  EXPECT_FALSE(eval::error_handles_minted());
  ExpectDetail(wb, 6U, kK, ErrorCode::Value, Shape::kPropagated);

  // A handle in the evaluating cell scans that cell's array results and no other cell's.
  Set(wb, 8U, kK, "=IFERROR(P3,0)+SUM(SORT(SEQUENCE(50)*2))");
  eval::reset_error_stamp_scans();
  Recalc(wb);
  EXPECT_GT(eval::error_stamp_scans(), 0U);
  EXPECT_LE(eval::error_stamp_scans(), 3U * 50U);
}

TEST(ErrorHandle, ArgumentsNoteHandlesOnlyWhileOneLives) {
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kP = 15U;
  Workbook wb = Book();
  Set(wb, 0U, kK, "=SUM(ABS(H1),ROUND(I1,1),SUM(H1:H3))");
  Set(wb, 1U, kK, "=REDUCE(0,H1:H3,LAMBDA(a,x,a+ABS(x)))");
  eval::reset_error_through_arg_writes();
  Recalc(wb);
  EXPECT_EQ(eval::error_through_arg_writes(), 0U);

  Set(wb, 2U, kP, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 2U, kK, "=ABS(REDUCE(0,P3,LAMBDA(a,x,x)))");
  eval::reset_error_through_arg_writes();
  Recalc(wb);
  EXPECT_GT(eval::error_through_arg_writes(), 0U);
  EXPECT_LE(eval::error_through_arg_writes(), 16U);
}

// X1 = VSTACK(1, P3): a number anchor over a received rich #VALUE! element at X2.
Workbook ElementBook() {
  Workbook wb = Book();
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 15U, "=GROUPBY(H1:H3,I1:I3,1)")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 3U, 15U, "=\"a\"+1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kX, "=VSTACK(1,P3)")));
  EXPECT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  const std::optional<CellErrorDetail> element = wb.sheet(0U).spill_element_detail_at(1U, kX);
  EXPECT_TRUE(element.has_value() && element->code == ErrorCode::Value && element->shape == Shape::kPropagated);
  EXPECT_FALSE(wb.sheet(0U).error_detail_at(1U, kX).has_value());
  EXPECT_EQ(wb.sheet(0U).spill_element_detail_count(), 1U);
  return wb;
}

// An element's detail lives in its spill and goes with it on every path that drops or replaces the region.
TEST(SpillElementDetail, GoesWithItsRegion) {
  // P3's own GROUPBY error is a stored detail outside every region; each path below leaves it alone.
  const auto gone = [](const Workbook& wb, std::uint32_t row, std::uint32_t col) {
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(row, col).has_value());
    EXPECT_TRUE(wb.sheet(0U).error_detail_at(2U, 15U).has_value());
  };
  {
    SCOPED_TRACE("anchor edit");
    Workbook wb = ElementBook();
    Set(wb, 0U, kX, "=5");
    Recalc(wb);
    gone(wb, 1U, kX);
    EXPECT_EQ(wb.sheet(0U).spill_element_detail_count(), 0U);
  }
  {
    SCOPED_TRACE("recommit with a plain element");
    Workbook wb = ElementBook();
    Set(wb, 0U, kX, "=VSTACK(1,P4)");
    Recalc(wb);
    EXPECT_EQ(ErrorAt(wb, 1U, kX), ErrorCode::Value);
    gone(wb, 1U, kX);
  }
  {
    SCOPED_TRACE("shrink");
    Workbook wb = ElementBook();
    Set(wb, 0U, kX, "=VSTACK(1)");
    Recalc(wb);
    gone(wb, 1U, kX);
  }
  {
    SCOPED_TRACE("blocked");
    Workbook wb = ElementBook();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kX, Value::number(9.0))));
    Recalc(wb);
    EXPECT_EQ(ErrorAt(wb, 0U, kX), ErrorCode::Spill);
    gone(wb, 1U, kX);
  }
  {
    SCOPED_TRACE("clear_spill");
    Workbook wb = ElementBook();
    wb.sheet(0U).clear_spill(0U, kX);
    gone(wb, 1U, kX);
    EXPECT_EQ(wb.sheet(0U).spill_element_detail_count(), 0U);
  }
  {
    SCOPED_TRACE("structural edit");
    Workbook wb = ElementBook();
    ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
    Recalc(wb);
    // The inserted row moves P3's stored detail down with the cell.
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(1U, kX).has_value());
    EXPECT_TRUE(wb.sheet(0U).error_detail_at(3U, 15U).has_value());
    EXPECT_TRUE(wb.sheet(0U).spill_element_detail_at(2U, kX).has_value());
    EXPECT_EQ(wb.sheet(0U).spill_element_detail_count(), 1U);
  }
  {
    SCOPED_TRACE("sheet copy");
    const Workbook wb = ElementBook();
    const Sheet copy = wb.sheet(0U).clone_as("Copy");
    EXPECT_EQ(copy.spill_element_detail_count(), 0U);
    gone(wb, 0U, kX);
  }
}

// A region owns its cells: committing it drops a detail stored on any of them but the anchor, so a phantom's
// detail is only ever its element's and point and range reads agree on it. Nothing is lost: a footprint cell left
// behind when the region shrinks or clears is blank, with no error to show a detail for.
TEST(SpillElementDetail, CommitDropsDetailsStoredOnItsCells) {
  constexpr std::uint32_t kK = 10U;
  Workbook wb = ElementBook();
  Sheet& sheet = wb.sheet(0U);
  CellErrorDetail stale;
  stale.code = ErrorCode::Value;
  stale.shape = Shape::kIftab;
  stale.sub_type = 1U;
  stale.iftab = 5U;
  sheet.set_error_detail(1U, kX, stale);
  sheet.set_error_detail(5U, kX, stale);
  Set(wb, 0U, kX, "=VSTACK(1,P3)");
  Set(wb, 0U, kK, "=ABS(X2)");
  Set(wb, 1U, kK, "=SUM(X1:X2)");
  Recalc(wb);
  EXPECT_FALSE(sheet.error_detail_at(1U, kX).has_value());
  const std::optional<CellErrorDetail> element = sheet.spill_element_detail_at(1U, kX);
  ASSERT_TRUE(element.has_value());
  EXPECT_EQ(element->shape, Shape::kPropagated);
  EXPECT_TRUE(sheet.error_detail_at(5U, kX).has_value());
  EXPECT_EQ(sheet.error_detail_at(0U, kK)->iftab, 24U);
  ExpectDetail(wb, 1U, kK, ErrorCode::Value, Shape::kPropagated);
}

// An argument of one element -- a cell, a one-element spill, a reference call naming one cell, a name bound to a
// cell -- is read through a grid parameter as a value, and its error is stamped; the elements of a longer argument
// pass unstamped, even into a one-element result. An error an inner call already stamped keeps that stamp through
// an outer parameter that passes it.
TEST(SpillElementDetail, OneElementArgumentThroughAGridParameterIsStamped) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;  // 0: returned unstamped
  };
  const Row rows[] = {
      {"=SORT(P3)", 615U},
      {"=TRANSPOSE(P3)", 83U},
      {"=UNIQUE(P3)", 616U},
      {"=EXPAND(P3,1)", 659U},
      {"=SORTBY(P3,1)", 630U},
      {"=WRAPROWS(P3,1)", 634U},
      {"=WRAPCOLS(P3,1)", 652U},
      {"=IF(P3,1)", 1U},
      {"=TEXTSPLIT(1,P3)", 625U},
      {"=TEXTSPLIT(1,1,P3)", 625U},
      {"=SORT(Z1#)", 615U},
      {"=TRANSPOSE(Z1#)", 83U},
      {"=TRANSPOSE(INDEX(P3:P4,1))", 83U},
      {"=TRANSPOSE(OFFSET(P3,0,0))", 83U},
      {"=UNIQUE(P3:P4)", 0U},
      {"=TEXTSPLIT(1,P3:P4)", 0U},
      {"=TEXTSPLIT(1,X1#)", 0U},
      {"=TEXTSPLIT(1,1,X1#)", 0U},
      {"=LET(x,P3,SORT(x))", 615U},
      {"=LET(x,P3,TRANSPOSE(x))", 83U},
      {"=LET(x,P3:P4,UNIQUE(x))", 0U},
      {"=UNIQUE(VSTACK(TRANSPOSE(P3),P4))", 83U},
      {"=SORT(VSTACK(SORT(P3),1))", 615U},
      {"=TRANSPOSE(VSTACK(UNIQUE(P3),1))", 616U},
      {"=TEXTSPLIT(1,VSTACK(SORT(P3),\"x\"))", 615U},
      // These parameters pass even a cell, as do FILTER's if_empty and IF's value.
      {"=VSTACK(P3)", 0U},
      {"=HSTACK(P3)", 0U},
      {"=TOCOL(P3)", 0U},
      {"=TOROW(P3)", 0U},
      {"=TAKE(P3,1)", 0U},
      {"=DROP(P3,0)", 0U},
      {"=FILTER(P3,TRUE)", 0U},
      {"=FILTER(1,FALSE,P3)", 0U},
      {"=IF(TRUE,P3)", 0U},
  };
  Workbook wb = ElementBook();
  // Z1 spills one element, P3's error.
  Set(wb, 0U, kX + 2U, "=VSTACK(P3)");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U + static_cast<std::uint32_t>(i), 0U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t row = 10U + static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, row, 0U), ErrorCode::Value);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row, 0U);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
  }
}

// GROUPBY's and PIVOTBY's values read a one-cell reference as a value and stamp the error it holds.
TEST(SpillElementDetail, GroupbyAndPivotbyValuesStampAOneCellError) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;
  };
  const Row rows[] = {
      {"=GROUPBY(1,C5,1)", 666U},
      {"=PIVOTBY(1,1,C5,1)", 667U},
  };
  Workbook wb = Book();
  // C5 holds #VALUE!: 1 is not a function.
  Set(wb, 4U, 2U, "=GROUPBY(H1:H3,I1:I3,1)");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U + static_cast<std::uint32_t>(i), 0U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t row = 10U + static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, row, 0U), ErrorCode::Value);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row, 0U);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
  }
}

// A call stamps its own id on an error read as a one-cell argument and passes one it read among two or more
// elements of an argument unstamped.
TEST(SpillElementDetail, ErrorReadAmongSeveralElementsPassesUnstamped) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;  // 0: returned unstamped
  };
  const Row rows[] = {
      {"=SUMPRODUCT(P3)", 228U}, {"=SUMPRODUCT(1,P3)", 228U}, {"=SUMPRODUCT(X1#)", 0U}, {"=MDETERM(P3)", 163U},
      {"=MDETERM(X1#)", 0U},     {"=MINVERSE(X1#)", 0U},      {"=MMULT(X1#,1)", 0U},    {"=MMULT(1,X1#)", 0U},
  };
  Workbook wb = ElementBook();
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U + static_cast<std::uint32_t>(i), 0U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t row = 10U + static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, row, 0U), ErrorCode::Value);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row, 0U);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
  }
}

// A lazy call the dispatcher lifts over a multi-cell reference reads each cell as a value and stamps its own id on
// a received #VALUE!; a parameter read whole passes it unstamped. M4 holds a received #VALUE!, M5 holds 1.
TEST(SpillElementDetail, DispatcherLiftOverARangeStampsItsElements) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;  // 0: returned unstamped
  };
  const Row rows[] = {
      {"=TEXTBEFORE(M4:M5,1)", 623U},
      {"=TEXTBEFORE(1,1,M4:M5)", 623U},
      {"=TEXTBEFORE(1,1,1,1,M4:M5)", 623U},
      {"=TEXTAFTER(M4:M5,1)", 624U},
      {"=TEXTAFTER(1,1,1,M4:M5)", 624U},
      {"=SUBTOTAL(M4:M5,H1:H3)", 344U},
      {"=TEXTBEFORE(1,M4:M5)", 0U},
      {"=GROUPBY(H1:H3,I1:I3,SUM,M4:M5)", 666U},
      {"=GROUPBY(H1:H3,I1:I3,SUM,,M4:M5)", 666U},
      {"=GROUPBY(H1:H3,I1:I3,SUM,,,,,M4:M5)", 666U},
      {"=TEXTSPLIT(M4:M5,\",\")", 625U},
      {"=TEXTSPLIT(\"a,,b\",\",\",,M4:M5)", 625U},
      {"=TEXTSPLIT(\"a,b\",\",\",,,M4:M5)", 625U},
      {"=REGEXTEST(M4:M5,\"a\")", 676U},
      {"=REGEXEXTRACT(M4:M5,\"a\")", 678U},
      {"=REGEXREPLACE(M4:M5,\"a\",\"b\")", 677U},
      {"=ARRAYTOTEXT({1,2},M4:M5)", 648U},
      {"=CELL(\"contents\",M4:M5)", 0U},
  };
  Workbook wb = Book();
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U, 12U, Value::number(1.0))));
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, 10U, col), ErrorCode::Value);
    // A spilled anchor's detail lives in its spill region.
    std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(10U, col);
    if (!detail.has_value()) {
      detail = wb.sheet(0U).spill_element_detail_at(10U, col);
    }
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
  }
}

// FORECAST.ETS and FORECAST.ETS.CONFINT map their target date element by element and stamp their own id on a
// received #VALUE! read there, from a multi-cell reference, a reference call or a computed array (which keeps the
// operator's stamp). M4 holds a received #VALUE!, M5 holds 1.
TEST(SpillElementDetail, ForecastEtsTargetDateStampsItsElements) {
  constexpr std::uint32_t kAdd = static_cast<std::uint32_t>(parser::BinOp::Add) + 1U;
  struct Row {
    const char* formula;
    std::uint32_t iftab;
    std::uint32_t binop;
  };
  const Row rows[] = {
      {"=FORECAST.ETS(M4:M5,{1;2;3;4},{1;2;3;4})", 598U, 0U},
      {"=FORECAST.ETS.CONFINT(M4:M5,{1;2;3;4},{1;2;3;4})", 599U, 0U},
      {"=FORECAST.ETS(INDEX(M4:M5,0),{1;2;3;4},{1;2;3;4})", 598U, 0U},
      {"=FORECAST.ETS.CONFINT(INDEX(M4:M5,0),{1;2;3;4},{1;2;3;4})", 599U, 0U},
      {"=FORECAST.ETS(M4:M5+0,{1;2;3;4},{1;2;3;4})", 598U, kAdd},
      {"=FORECAST.ETS.CONFINT(M4:M5+0,{1;2;3;4},{1;2;3;4})", 599U, kAdd},
  };
  Workbook wb = Book();
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U, 12U, Value::number(1.0))));
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, 10U, col), ErrorCode::Value);
    // A spilled anchor's detail lives in its spill region.
    std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(10U, col);
    if (!detail.has_value()) {
      detail = wb.sheet(0U).spill_element_detail_at(10U, col);
    }
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
    EXPECT_EQ(detail->binop, rows[i].binop);
  }
}

// HYPERLINK's friendly name passes an error element of an array read through it unstamped and stamps a received
// #VALUE! read from a one-cell reference; its location stamps both. M4 holds a received #VALUE!, M5 holds 1, and
// Y1 spills M4:M5.
TEST(SpillElementDetail, HyperlinkFriendlyNamePassesArrayErrorElements) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;  // 0: returned unstamped
  };
  const Row rows[] = {
      {"=HYPERLINK(1,M4:M5)", 0U}, {"=HYPERLINK(1,Y1#)", 0U}, {"=HYPERLINK(1,M4)", 359U},
      {"=HYPERLINK(M4:M5)", 359U}, {"=HYPERLINK(Y1#)", 359U}, {"=HYPERLINK(M4)", 359U},
  };
  Workbook wb = Book();
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U, 12U, Value::number(1.0))));
  Set(wb, 0U, 24U, "=IF(SEQUENCE(2)=1,M4,1)");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, 10U, col), ErrorCode::Value);
    // A spilled anchor's detail lives in its spill region.
    std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(10U, col);
    if (!detail.has_value()) {
      detail = wb.sheet(0U).spill_element_detail_at(10U, col);
    }
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
  }
}

// A call building a reference, lifted over a spill, stamps its own id on each received #VALUE! element and passes a
// received #NAME? with its detail: M3:M6 holds 2, a received #VALUE!, a plain #VALUE! and a received #NAME?.
TEST(SpillElementDetail, ReferenceBuildingLiftStampsItsElements) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;
  };
  const Row rows[] = {
      {"=INDIRECT(Y3#)", 148U},      {"=INDIRECT(1,Y3#)", 148U},        {"=OFFSET(AZ1,Y3#,AZ1)", 78U},
      {"=OFFSET(AZ1,AZ1,Y3#)", 78U}, {"=OFFSET(AZ1,AZ1,AZ1,Y3#)", 78U}, {"=OFFSET(AZ1,AZ1,AZ1,AZ1,Y3#)", 78U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  // The propagated detail's iftab at (row, col); -1 when there is no propagated detail.
  const auto propagated_iftab = [&wb](std::uint32_t row, std::uint32_t col) -> std::int64_t {
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).spill_element_detail_at(row, col);
    return detail.has_value() && detail->shape == Shape::kPropagated ? std::int64_t{detail->iftab} : -1;
  };
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, 11U, col), ErrorCode::Value);
    EXPECT_EQ(propagated_iftab(11U, col), std::int64_t{rows[i].iftab});
    EXPECT_EQ(ErrorAt(wb, 12U, col), ErrorCode::Value);
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(12U, col).has_value());
    EXPECT_EQ(ErrorAt(wb, 13U, col), ErrorCode::Name);
    EXPECT_EQ(propagated_iftab(13U, col), 0);
  }
}

// INDEX's selectors and a lookup's range_lookup, read element by element from a spill, stamp their own id on each
// received #VALUE! element and pass a received #NAME? with its detail: M3:M6 holds 2, a received #VALUE!, a plain
// #VALUE! and a received #NAME?.
TEST(SpillElementDetail, IndexAndLookupSelectorsStampTheirElements) {
  struct Row {
    const char* formula;
    ErrorCode first;
    std::uint32_t iftab;
  };
  const Row rows[] = {
      {"=INDEX(1,Y3#)", ErrorCode::Ref, 29U},       {"=INDEX(1,1,Y3#)", ErrorCode::Ref, 29U},
      {"=INDEX(1,1,1,Y3#)", ErrorCode::Ref, 29U},   {"=HLOOKUP(1,1,1,Y3#)", ErrorCode::NA, 101U},
      {"=VLOOKUP(1,1,1,Y3#)", ErrorCode::NA, 102U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  // The propagated detail's iftab at (row, col); -1 when there is no propagated detail.
  const auto propagated_iftab = [&wb](std::uint32_t row, std::uint32_t col) -> std::int64_t {
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).spill_element_detail_at(row, col);
    return detail.has_value() && detail->shape == Shape::kPropagated ? std::int64_t{detail->iftab} : -1;
  };
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, 10U, col), rows[i].first);
    EXPECT_EQ(ErrorAt(wb, 11U, col), ErrorCode::Value);
    EXPECT_EQ(propagated_iftab(11U, col), std::int64_t{rows[i].iftab});
    EXPECT_EQ(ErrorAt(wb, 12U, col), ErrorCode::Value);
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(12U, col).has_value());
    EXPECT_EQ(ErrorAt(wb, 13U, col), ErrorCode::Name);
    EXPECT_EQ(propagated_iftab(13U, col), 0);
  }
}

// A REGEX function maps its text argument element by element and stamps its own id on each received #VALUE!
// element it reads there, passing a received #NAME? with its detail: M3:M6 holds 2, a received #VALUE!, a plain
// #VALUE! and a received #NAME?.
TEST(SpillElementDetail, RegexTextArgumentStampsItsElements) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;
  };
  const Row rows[] = {
      {"=REGEXEXTRACT(Y3#,1)", 678U},
      {"=REGEXREPLACE(Y3#,1,1)", 677U},
      {"=REGEXTEST(Y3#,1)", 676U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  // The propagated detail's iftab at (row, col); -1 when there is no propagated detail.
  const auto propagated_iftab = [&wb](std::uint32_t row, std::uint32_t col) -> std::int64_t {
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).spill_element_detail_at(row, col);
    return detail.has_value() && detail->shape == Shape::kPropagated ? std::int64_t{detail->iftab} : -1;
  };
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, 11U, col), ErrorCode::Value);
    EXPECT_EQ(propagated_iftab(11U, col), std::int64_t{rows[i].iftab});
    EXPECT_EQ(ErrorAt(wb, 12U, col), ErrorCode::Value);
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(12U, col).has_value());
    EXPECT_EQ(ErrorAt(wb, 13U, col), ErrorCode::Name);
    EXPECT_EQ(propagated_iftab(13U, col), 0);
  }
}

// The first element of a lifted REGEX call whose own argument check fails saves its #VALUE! with that check's
// subType: an out-of-range case flag 0, a capture-group extraction from a pattern with no group 133. Capture:
// lazy_positions.xlsx.
TEST(SpillElementDetail, RegexArgumentChecksSaveTheirSubtype) {
  struct Row {
    const char* formula;
    std::uint32_t sub_type;
  };
  const Row rows[] = {
      {"=REGEXEXTRACT(1,1,Y3#)", 133U},
      {"=REGEXEXTRACT(1,1,1,Y3#)", 0U},
      {"=REGEXREPLACE(1,1,1,1,Y3#)", 0U},
      {"=REGEXTEST(1,1,Y3#)", 0U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    ExpectDetail(wb, 10U, col, ErrorCode::Value, Shape::kSubType, rows[i].sub_type);
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(12U, col).has_value());
  }
}

// A REGEX call's own argument check saves its #VALUE! with the check's subType: 0 for an out-of-range case flag
// or return mode, 133 for a capture-group extraction from a pattern with no group, checked before the match.
// Capture: nextlock_na.xlsx.
TEST(ErrorDetail, RegexArgumentChecksSaveTheirSubtype) {
  struct Row {
    const char* formula;
    std::uint32_t sub_type;
  };
  const Row rows[] = {
      {"=REGEXTEST(\"1\",\"1\",2)", 0U},
      {"=REGEXEXTRACT(\"1\",\"1\",2)", 133U},
      {"=REGEXEXTRACT(\"2\",\"1\",2)", 133U},
      {"=REGEXEXTRACT(\"1\",\"1\",0,2)", 0U},
      {"=REGEXREPLACE(\"1\",\"1\",\"1\",0,2)", 0U},
      {"=REGEXEXTRACT(\"1\",\"1\",3)", 0U},
  };
  Workbook wb = Book();
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U + static_cast<std::uint32_t>(i), 3U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    ExpectDetail(wb, 10U + static_cast<std::uint32_t>(i), 3U, ErrorCode::Value, Shape::kSubType, rows[i].sub_type);
  }
}

// A REGEX extraction that finds no match saves its #N/A with subType 7, in every return mode and as the first element
// of a lifted call; a read of it carries the #N/A on with no function or operator id. Every other #N/A is plain.
// Captures: nextlock_na.xlsx, naconfirm.xlsx, lazy_positions.xlsx.
TEST(ErrorDetail, RegexNoMatchNaAndItsReads) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 8U, 1U, Value::number(1.0))));
  Set(wb, 9U, 1U, "=REGEXEXTRACT(\"2\",\"1\")");
  Set(wb, 10U, 1U, "=REGEXEXTRACT(\"2\",\"1\",1)");
  Set(wb, 11U, 1U, "=REGEXEXTRACT(\"2\",\"(1)\",2)");
  const char* const received[] = {"=B10",       "=ABS(B10)",       "=B10+1",        "=-B10",
                                  "=SUM(B10)",  "=SUM(B9:B10)",    "=IF(B10,1,2)",  "=IF(TRUE,B10)",
                                  "=SORT(B10)", "=TRANSPOSE(B10)", "=VSTACK(B10,1)"};
  const char* const plain[] = {"=NA()", "=MATCH(5,H1:H3,0)", "=VLOOKUP(5,H1:I3,2,FALSE)", "=XLOOKUP(5,H1:H3,I1:I3)",
                               "=#N/A", "=ABS(NA())"};
  for (std::size_t i = 0; i < std::size(received); ++i) {
    Set(wb, 20U + static_cast<std::uint32_t>(i), 2U, received[i]);
  }
  for (std::size_t i = 0; i < std::size(plain); ++i) {
    Set(wb, 20U + static_cast<std::uint32_t>(i), 4U, plain[i]);
  }
  Set(wb, 40U, 2U, "=G41");
  Set(wb, 40U, 6U, "=B10");
  Set(wb, 40U, 8U, "=ABS(B9:B10)");
  Set(wb, 40U, 10U, "=REGEXEXTRACT({\"2\";\"1\"},\"1\")");
  Recalc(wb);
  for (std::uint32_t row = 9U; row <= 11U; ++row) {
    ExpectDetail(wb, row, 1U, ErrorCode::NA, Shape::kSubType, 7U);
  }
  const auto expect_received = [&wb](std::uint32_t row, std::uint32_t col, bool element) {
    SCOPED_TRACE("row " + std::to_string(row) + " col " + std::to_string(col));
    EXPECT_EQ(ErrorAt(wb, row, col), ErrorCode::NA);
    const std::optional<CellErrorDetail> detail =
        element ? wb.sheet(0U).spill_element_detail_at(row, col) : wb.sheet(0U).error_detail_at(row, col);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->code, ErrorCode::NA);
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, 0U);
    EXPECT_EQ(detail->ptg, 0U);
    EXPECT_EQ(detail->binop, 0U);
  };
  for (std::size_t i = 0; i < std::size(received); ++i) {
    SCOPED_TRACE(received[i]);
    expect_received(20U + static_cast<std::uint32_t>(i), 2U, false);
  }
  for (std::size_t i = 0; i < std::size(plain); ++i) {
    SCOPED_TRACE(plain[i]);
    ExpectPlain(wb, 20U + static_cast<std::uint32_t>(i), 4U, ErrorCode::NA);
  }
  expect_received(40U, 2U, false);
  expect_received(41U, 8U, true);
  ExpectDetail(wb, 40U, 10U, ErrorCode::NA, Shape::kSubType, 7U);
}

// The first element of a REGEXEXTRACT lifted over a spill saves its no-match #N/A with subType 7, whichever argument
// carries the spill. Capture: lazy_positions.xlsx.
TEST(SpillElementDetail, RegexNoMatchAnchorSavesItsSubtype) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  Set(wb, 10U, 30U, "=REGEXEXTRACT(Y3#,1)");
  Set(wb, 10U, 32U, "=REGEXEXTRACT(1,Y3#)");
  Recalc(wb);
  ExpectDetail(wb, 10U, 30U, ErrorCode::NA, Shape::kSubType, 7U);
  ExpectDetail(wb, 10U, 32U, ErrorCode::NA, Shape::kSubType, 7U);
}

// A lookup into a real table lifts over an array range_lookup, element by element: M3:M6 holds 2, a received
// #VALUE!, a plain #VALUE! and a received #NAME?, and Excel shows the match, the #VALUE! with the lookup's own id,
// the plain #VALUE! and the #NAME? passed with its detail.
TEST(SpillElementDetail, TableLookupLiftsOverRangeLookup) {
  struct Row {
    const char* formula;
    double first;
    std::uint32_t iftab;
  };
  const Row rows[] = {
      {"=VLOOKUP(2,H1:I3,2,Y3#)", 20.0, 102U},
      {"=HLOOKUP(2,H1:I3,1,Y3#)", 1.0, 101U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    const Value first = wb.sheet(0U).resolve_cell_value(10U, col);
    ASSERT_TRUE(first.is_number());
    EXPECT_EQ(first.as_number(), rows[i].first);
    EXPECT_EQ(ErrorAt(wb, 11U, col), ErrorCode::Value);
    const std::optional<CellErrorDetail> stamped = wb.sheet(0U).spill_element_detail_at(11U, col);
    ASSERT_TRUE(stamped.has_value());
    EXPECT_EQ(stamped->shape, Shape::kPropagated);
    EXPECT_EQ(stamped->iftab, rows[i].iftab);
    EXPECT_EQ(ErrorAt(wb, 12U, col), ErrorCode::Value);
    EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(12U, col).has_value());
    EXPECT_EQ(ErrorAt(wb, 13U, col), ErrorCode::Name);
    const std::optional<CellErrorDetail> name = wb.sheet(0U).spill_element_detail_at(13U, col);
    ASSERT_TRUE(name.has_value());
    EXPECT_EQ(name->shape, Shape::kPropagated);
    EXPECT_EQ(name->iftab, 0U);
  }
}

// Shapes Excel shows that need no lift: a lookup into a lone-value table answers one plain #N/A whatever its index
// (HLOOKUP(1,1,Y3#)); an INDEX area pick over an array is a value array, so ISREF is one FALSE and TYPE 64; OFFSET
// over an array of offsets is all plain #VALUE!; a spill reference to a blocked anchor reads as a propagated #SPILL!,
// as the anchor itself does.
TEST(SpillElementDetail, NonLiftingShapesOverASpill) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  Set(wb, 0U, 16U, "=VSTACK(1,2)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 16U, Value::number(5.0))));
  Set(wb, 9U, 7U, "=HLOOKUP(1,1,Y3#)");
  Set(wb, 9U, 9U, "=VLOOKUP(1,1,Y3#)");
  Set(wb, 9U, 5U, "=ISREF(INDEX((H1,I1),1,1,{1,2}))");
  Set(wb, 10U, 5U, "=TYPE(INDEX((H1,I1),1,1,{1,2}))");
  Set(wb, 11U, 5U, "=INDEX((H1,I1),1,1,{1,2})");
  Set(wb, 9U, 17U, "=OFFSET(M4,{0;1;2},0)");
  Set(wb, 9U, 21U, "=VSTACK(Q1#)");
  Set(wb, 10U, 21U, "=Q1");
  Recalc(wb);
  const Sheet& sheet = wb.sheet(0U);
  for (const std::uint32_t col : {7U, 9U}) {
    ExpectPlain(wb, 9U, col, ErrorCode::NA);
    EXPECT_TRUE(sheet.resolve_cell_value(10U, col).is_blank());
  }
  const Value isref = sheet.resolve_cell_value(9U, 5U);
  ASSERT_TRUE(isref.is_boolean());
  EXPECT_FALSE(isref.as_boolean());
  EXPECT_TRUE(sheet.resolve_cell_value(9U, 6U).is_blank());
  EXPECT_EQ(sheet.resolve_cell_value(10U, 5U).as_number(), 64.0);
  EXPECT_EQ(sheet.resolve_cell_value(11U, 5U).as_number(), 1.0);
  EXPECT_EQ(sheet.resolve_cell_value(11U, 6U).as_number(), 10.0);
  ExpectPlain(wb, 9U, 17U, ErrorCode::Value);
  for (std::uint32_t row = 10U; row <= 11U; ++row) {
    EXPECT_EQ(ErrorAt(wb, row, 17U), ErrorCode::Value);
    EXPECT_FALSE(sheet.spill_element_detail_at(row, 17U).has_value());
  }
  ExpectDetail(wb, 9U, 21U, ErrorCode::Spill, Shape::kPropagated);
  ExpectDetail(wb, 10U, 21U, ErrorCode::Spill, Shape::kPropagated);
}

// OFFSET takes a spill reference as its base and reads the shifted cells: over M3:M6 (2, a received #VALUE!, a plain
// #VALUE!, a received #NAME?), OFFSET(Y3#,1,0) shows the received #VALUE!, the plain #VALUE! and the #NAME?, each as
// read.
TEST(SpillElementDetail, OffsetOverASpillReadsTheShiftedCells) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  Set(wb, 2U, 24U, "=M3:M6");
  Set(wb, 9U, 19U, "=OFFSET(Y3#,1,0)");
  Recalc(wb);
  ExpectDetail(wb, 9U, 19U, ErrorCode::Value, Shape::kPropagated);
  EXPECT_EQ(ErrorAt(wb, 10U, 19U), ErrorCode::Value);
  EXPECT_FALSE(wb.sheet(0U).spill_element_detail_at(10U, 19U).has_value());
  EXPECT_EQ(ErrorAt(wb, 11U, 19U), ErrorCode::Name);
  const std::optional<CellErrorDetail> name = wb.sheet(0U).spill_element_detail_at(11U, 19U);
  ASSERT_TRUE(name.has_value());
  EXPECT_EQ(name->shape, Shape::kPropagated);
}

// A reference consumer over a failing INDIRECT answers the error INDIRECT produced, stamp and all; a `:` with a
// failing endpoint answers a plain #VALUE!.
TEST(ErrorDetail, AFailingReferenceKeepsItsDetailThroughItsConsumer) {
  struct Row {
    const char* formula;
    ErrorCode code;
    bool rich;
    std::uint32_t iftab;
  };
  constexpr ErrorCode V = ErrorCode::Value;
  const Row rows[] = {
      {"=INDIRECT(M4)", V, true, 148U},
      {"=AREAS(INDIRECT(M4))", V, true, 148U},
      {"=SHEET(INDIRECT(M4))", V, true, 148U},
      {"=ROW(A1:nmi)", V, false, 0U},
      {"=COLUMN(A1:nmi)", V, false, 0U},
      {"=ROW(A1:INDIRECT(M4))", V, false, 0U},
      {"=ISFORMULA(INDIRECT(M4))", V, true, 148U},
      {"=FORMULATEXT(INDIRECT(M4))", V, true, 148U},
      {"=INDIRECT(M4)#", V, true, 148U},
      {"=AREAS(INDIRECT(M5))", V, false, 0U},
      {"=AREAS(INDIRECT(M6))", ErrorCode::Name, true, 0U},
      {"=ROW(A1:nmp)", V, false, 0U},
      {"=INDIRECT(M5)#", V, false, 0U},
      {"=OFFSET(INDIRECT(M4),0,0)", V, true, 148U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmi", "INDIRECT(Sheet1!$M$4)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmp", "INDIRECT(Sheet1!$M$5)")));
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 39U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    if (!rows[i].rich) {
      ExpectPlain(wb, 39U, col, rows[i].code);
      continue;
    }
    EXPECT_EQ(ErrorAt(wb, 39U, col), rows[i].code);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(39U, col);
    EXPECT_TRUE(detail.has_value());
    if (detail.has_value()) {
      EXPECT_EQ(detail->shape, Shape::kPropagated);
      EXPECT_EQ(detail->iftab, rows[i].iftab);
    }
  }
}

// An intersection or union with a failing operand answers a plain error, as a failing range endpoint does; a spill
// reference over a failing INDIRECT keeps INDIRECT's stamp through SUM and ROWS; a LET-bound base passes its received
// error on.
TEST(ErrorDetail, ReferenceOperatorsAndBoundBasesOverAFailingReference) {
  struct Row {
    const char* formula;
    ErrorCode code;
    bool rich;
    std::uint32_t iftab;
  };
  constexpr ErrorCode V = ErrorCode::Value;
  constexpr ErrorCode N = ErrorCode::Name;
  const Row rows[] = {
      {"=SHEET(Z1#)", ErrorCode::Ref, false, 0U},
      {"=A1:C3 INDIRECT(M4)", V, false, 0U},
      {"=A1:C3 INDIRECT(M5)", V, false, 0U},
      {"=A1:C3 INDIRECT(M6)", N, false, 0U},
      {"=ROWS(A1:C3 INDIRECT(M4))", V, false, 0U},
      {"=AREAS((A1,INDIRECT(M4)))", V, false, 0U},
      {"=AREAS((A1,INDIRECT(M5)))", V, false, 0U},
      {"=AREAS((A1,INDIRECT(M6)))", N, false, 0U},
      {"=SUM((A1,INDIRECT(M4)))", V, false, 0U},
      {"=INDEX((A1,INDIRECT(M4)),1,1,1)", V, false, 0U},
      {"=SUM(A1:INDIRECT(M4))", V, false, 0U},
      {"=SUM(INDIRECT(M4)#)", V, true, 148U},
      {"=ROWS(INDIRECT(M4)#)", V, true, 148U},
      {"=SUM(INDIRECT(M5)#)", V, false, 0U},
      {"=OFFSET(LET(x,M4,x),0,0)", V, true, 0U},
      {"=SORT(LET(x,M4,x))", V, true, 615U},
      {"=LET(x,M4,x)", V, true, 0U},
      {"=OFFSET(LET(x,M5,x),0,0)", V, false, 0U},
  };
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 12U, Value::number(2.0))));
  Set(wb, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)");
  Set(wb, 4U, 12U, "=\"a\"+1");
  Set(wb, 5U, 12U, "=_xlfn.R1C1(1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 25U, Value::number(5.0))));
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 39U, 30U + 2U * static_cast<std::uint32_t>(i), rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t col = 30U + 2U * static_cast<std::uint32_t>(i);
    if (!rows[i].rich) {
      ExpectPlain(wb, 39U, col, rows[i].code);
      continue;
    }
    EXPECT_EQ(ErrorAt(wb, 39U, col), rows[i].code);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(39U, col);
    EXPECT_TRUE(detail.has_value());
    if (detail.has_value()) {
      EXPECT_EQ(detail->shape, Shape::kPropagated);
      EXPECT_EQ(detail->iftab, rows[i].iftab);
    }
  }
}

// A paired statistic reads a one-cell error as a value and stamps its own id on it; Z.TEST's and ZTEST's array
// argument passes it unstamped.
TEST(SpillElementDetail, PairedStatisticsStampAOneCellError) {
  struct Row {
    const char* formula;
    std::uint32_t iftab;  // 0: returned unstamped
  };
  const Row rows[] = {
      {"=SUMX2MY2(C5,1)", 304U},
      {"=SUMX2MY2(1,C5)", 304U},
      {"=SUMX2PY2(C5,1)", 305U},
      {"=SUMX2PY2(1,C5)", 305U},
      {"=SUMXMY2(C5,1)", 303U},
      {"=SUMXMY2(1,C5)", 303U},
      {"=CORREL(C5,1)", 307U},
      {"=CORREL(1,C5)", 307U},
      {"=PEARSON(C5,1)", 312U},
      {"=PEARSON(1,C5)", 312U},
      {"=RSQ(C5,1)", 313U},
      {"=RSQ(1,C5)", 313U},
      {"=SLOPE(C5,1)", 315U},
      {"=SLOPE(1,C5)", 315U},
      {"=INTERCEPT(C5,1)", 311U},
      {"=INTERCEPT(1,C5)", 311U},
      {"=STEYX(C5,1)", 314U},
      {"=STEYX(1,C5)", 314U},
      {"=COVAR(C5,1)", 308U},
      {"=COVAR(1,C5)", 308U},
      {"=COVARIANCE.P(C5,1)", 492U},
      {"=COVARIANCE.P(1,C5)", 492U},
      {"=COVARIANCE.S(C5,1)", 493U},
      {"=COVARIANCE.S(1,C5)", 493U},
      {"=FORECAST(C5,1,1)", 309U},
      {"=FORECAST(1,C5,1)", 309U},
      {"=FORECAST(1,1,C5)", 309U},
      {"=FORECAST.LINEAR(C5,1,1)", 601U},
      {"=FORECAST.LINEAR(1,C5,1)", 601U},
      {"=FORECAST.LINEAR(1,1,C5)", 601U},
      {"=PROB(C5,1,1)", 317U},
      {"=PROB(1,C5,1)", 317U},
      {"=PROB(1,1,C5)", 317U},
      {"=PROB(1,1,1,C5)", 317U},
      {"=CHISQ.TEST(C5,1)", 490U},
      {"=CHISQ.TEST(1,C5)", 490U},
      {"=CHITEST(C5,1)", 306U},
      {"=CHITEST(1,C5)", 306U},
      {"=F.TEST(C5,1)", 491U},
      {"=F.TEST(1,C5)", 491U},
      {"=FTEST(C5,1)", 310U},
      {"=FTEST(1,C5)", 310U},
      {"=T.TEST(C5,1,1,1)", 541U},
      {"=T.TEST(1,C5,1,1)", 541U},
      {"=T.TEST(1,1,C5,1)", 541U},
      {"=T.TEST(1,1,1,C5)", 541U},
      {"=TTEST(C5,1,1,1)", 316U},
      {"=TTEST(1,C5,1,1)", 316U},
      {"=TTEST(1,1,C5,1)", 316U},
      {"=TTEST(1,1,1,C5)", 316U},
      {"=Z.TEST(C5,1)", 0U},
      {"=Z.TEST(1,C5)", 542U},
      {"=Z.TEST(1,1,C5)", 542U},
      {"=ZTEST(C5,1)", 0U},
      {"=ZTEST(1,C5)", 324U},
      {"=ZTEST(1,1,C5)", 324U},
  };
  Workbook wb = Book();
  // C5 holds #VALUE!: 1 is not a function.
  Set(wb, 4U, 2U, "=GROUPBY(H1:H3,I1:I3,1)");
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U + static_cast<std::uint32_t>(i), 0U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t row = 10U + static_cast<std::uint32_t>(i);
    EXPECT_EQ(ErrorAt(wb, row, 0U), ErrorCode::Value);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row, 0U);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, rows[i].iftab);
  }
}

// A grid parameter stamps a one-element argument that is a reference or a scalar, and passes the element of a
// one-element array unstamped: INDEX picks a scalar from a one-row array and keeps a one-row slice of a taller one,
// `@` reads a scalar, TAKE keeps a reference, and CHOOSEROWS, VSTACK and HSTACK build arrays even over a reference.
TEST(SpillElementDetail, OneElementArrayThroughAGridParameterPassesUnstamped) {
  struct Form {
    const char* argument;
    bool stamped;
  };
  const Form forms[] = {
      {"VSTACK(P3)", false},
      {"IF(TRUE,P3)", true},
      {"IF({1;1},P3)", false},
      {"LET(x,P3,x)", true},
      {"INDEX(Z1#,1)", true},
      {"INDEX(VSTACK(P3,P4),1)", false},
      {"INDEX(VSTACK(P3),1)", true},
      {"INDEX(SORT(P3:P4),1)", false},
      {"INDEX(UNIQUE(P3:P4),1)", true},
      {"INDEX(TRANSPOSE(P3:P4),1)", true},
      {"INDEX(IF({1;1},P3),1)", false},
      {"TAKE(P3:P4,1)", true},
      {"TAKE(VSTACK(P3,P4),1)", false},
      {"TAKE(X1#,-1)", true},
      {"CHOOSEROWS(P3,1)", false},
      {"CHOOSEROWS(P3:P4,1)", false},
      {"@VSTACK(P3,P4)", true},
      {"@SORT(P3:P4)", true},
      {"@IF({1;1},P3)", true},
      {"VSTACK(Z1#)", false},
      {"HSTACK(P3)", false},
  };
  struct Outer {
    const char* pattern;
    std::uint32_t iftab;
  };
  const Outer outers[] = {
      {"=SORT(%s)", 615U},        {"=TRANSPOSE(%s)", 83U},   {"=UNIQUE(%s)", 616U},
      {"=TEXTSPLIT(1,%s)", 625U}, {"=EXPAND(%s,2,2)", 659U},
  };
  Workbook wb = ElementBook();
  // Z1 spills one element, P3's error.
  Set(wb, 0U, kX + 2U, "=VSTACK(P3)");
  std::vector<std::string> formulas;
  std::vector<std::uint32_t> expected;
  for (const Outer& outer : outers) {
    for (const Form& form : forms) {
      std::string formula = outer.pattern;
      formula.replace(formula.find("%s"), 2U, form.argument);
      formulas.push_back(formula);
      expected.push_back(form.stamped ? outer.iftab : 0U);
    }
  }
  // Each result takes three rows and three columns, clear of its neighbours' spills.
  const std::size_t per_outer = std::size(forms);
  const auto cell = [](std::size_t i) {
    return std::pair<std::uint32_t, std::uint32_t>(10U + 3U * static_cast<std::uint32_t>(i % per_outer),
                                                   30U + 3U * static_cast<std::uint32_t>(i / per_outer));
  };
  for (std::size_t i = 0; i < formulas.size(); ++i) {
    Set(wb, cell(i).first, cell(i).second, formulas[i].c_str());
  }
  Recalc(wb);
  for (std::size_t i = 0; i < formulas.size(); ++i) {
    SCOPED_TRACE(formulas[i]);
    const auto [row, col] = cell(i);
    EXPECT_EQ(ErrorAt(wb, row, col), ErrorCode::Value);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(row, col);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, Shape::kPropagated);
    EXPECT_EQ(detail->iftab, expected[i]);
  }
}

// A condition read as a value is evaluated once: the error IF stamps is the one-cell argument it read, never an
// element of the array a second evaluation would have drawn.
TEST(SpillElementDetail, ValueReadArgumentIsEvaluatedOncePerCall) {
  Workbook wb = ElementBook();
  Set(wb, 10U, 0U, "=IF(IF(RAND()<0.5,P3,{TRUE;TRUE}),1)");
  for (int draw = 0; draw < 40; ++draw) {
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    const Value v = wb.sheet(0U).resolve_cell_value(10U, 0U);
    if (!v.is_error()) {
      EXPECT_EQ(v.as_number(), 1.0) << "draw " << draw;
      continue;
    }
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(10U, 0U);
    ASSERT_TRUE(detail.has_value()) << "draw " << draw;
    EXPECT_EQ(detail->iftab, 1U) << "draw " << draw;
  }
}

// A whole column or row derived for a value-read parameter is many elements: the call reads it as it reads the
// written argument, never as one element.
TEST(SpillElementDetail, WholeAxisValueReadArgumentIsNotOneElement) {
  struct Row {
    const char* formula;
    Value result;
  };
  const Row rows[] = {
      {"=ROWS(SORT(A:A&\"\"))", Value::error(ErrorCode::Num)},
      {"=ROWS(UNIQUE(A:A&\"\",,FALSE))", Value::error(ErrorCode::Num)},
      {"=COLUMNS(TRANSPOSE(A:A&\"\"))", Value::error(ErrorCode::Num)},
      {"=ROWS(WRAPROWS(A:A&\"\",2))", Value::error(ErrorCode::Num)},
      {"=ROWS(IF(A:A=\"\",1,2))", Value::number(1048576.0)},
      {"=COLUMNS(SORT(1:1&\"\",,,TRUE))", Value::number(9.0)},
  };
  Workbook wb = Book();
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 2U + static_cast<std::uint32_t>(i), 3U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const Value v = wb.sheet(0U).resolve_cell_value(2U + static_cast<std::uint32_t>(i), 3U);
    if (rows[i].result.is_error()) {
      ASSERT_TRUE(v.is_error());
      EXPECT_EQ(v.as_error(), rows[i].result.as_error());
    } else {
      ASSERT_TRUE(v.is_number());
      EXPECT_EQ(v.as_number(), rows[i].result.as_number());
    }
  }
}

// Over a received error element, a parameter that passes elements into the call's array leaves the element as it
// arrived, while a lifted parameter stamps the call's own id on it. The pass list is exactly the stamping positions
// Excel was measured to pass through; every other stamping position was measured to stamp per element.
TEST(SpillElementDetail, PassThroughPositionsLeaveElementsUnstamped) {
  struct Row {
    const char* formula;
    std::uint32_t row;  // the received element's offset in the result
    std::uint32_t col;
    std::uint32_t iftab;  // 0: passed through
  };
  const Row rows[] = {
      {"=SORT(X1#)", 1U, 0U, 0U},       {"=SORTBY(X1#,{1;2})", 1U, 0U, 0U}, {"=UNIQUE(X1#)", 1U, 0U, 0U},
      {"=TRANSPOSE(X1#)", 0U, 1U, 0U},  {"=EXPAND(X1#,3)", 1U, 0U, 0U},     {"=WRAPROWS(X1#,1)", 1U, 0U, 0U},
      {"=WRAPCOLS(X1#,2)", 1U, 0U, 0U}, {"=IF(X1#,1)", 1U, 0U, 0U},         {"=YEAR(X1#)", 1U, 0U, 69U},
      {"=VALUE(X1#)", 1U, 0U, 33U},     {"=TEXT(X1#,\"0\")", 1U, 0U, 48U},  {"=XLOOKUP(X1#,H1:H3,H1:H3)", 1U, 0U, 629U},
  };
  Workbook wb = ElementBook();
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    Set(wb, 10U + 5U * static_cast<std::uint32_t>(i), 0U, rows[i].formula);
  }
  Recalc(wb);
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].formula);
    const std::uint32_t row = 10U + 5U * static_cast<std::uint32_t>(i) + rows[i].row;
    EXPECT_EQ(ErrorAt(wb, row, rows[i].col), ErrorCode::Value);
    const std::optional<CellErrorDetail> element = wb.sheet(0U).spill_element_detail_at(row, rows[i].col);
    ASSERT_TRUE(element.has_value());
    EXPECT_EQ(element->shape, Shape::kPropagated);
    EXPECT_EQ(element->iftab, rows[i].iftab);
  }
  // The rule and the table annotations cannot drift: a stamping position passes elements iff it was measured to.
  const std::vector<std::pair<std::string, std::uint32_t>> measured{
      {"EXPAND", 0U},    {"IF", 0U},        {"SORT", 0U},   {"SORTBY", 0U},   {"TEXTSPLIT", 1U},
      {"TEXTSPLIT", 2U}, {"TRANSPOSE", 0U}, {"UNIQUE", 0U}, {"WRAPCOLS", 0U}, {"WRAPROWS", 0U}};
  for (const char* const* name = eval::lazy_table_names(); *name != nullptr; ++name) {
    const eval::LazyEntry* entry = eval::find_lazy_entry(*name);
    const std::uint32_t arity = entry->max_arity == eval::kLazyVariadic ? 8U : entry->max_arity;
    for (std::uint32_t index = 0; index < arity; ++index) {
      if (eval::received_error_iftab(*name, index + 1U, true).value_or(0U) == 0U) {
        continue;
      }
      const bool listed =
          std::find(measured.begin(), measured.end(), std::make_pair(std::string(*name), index)) != measured.end();
      EXPECT_EQ(eval::passes_error_elements(*entry, index), listed) << *name << " " << index;
    }
  }
}

// A region keeps a detail only for an error element of the detail's code, so a saved element never carries a
// detail its value contradicts.
TEST(SpillElementDetail, KeepsOnlyADetailOfItsElementsCode) {
  Workbook wb = Book();
  Sheet& sheet = wb.sheet(0U);
  const SpillElementDetailSource every_value{+[](void*, std::uint32_t, const Value&) -> std::optional<CellErrorDetail> {
    return CellErrorDetail{ErrorCode::Value, Shape::kPropagated, 0U, 0U};
  }};
  std::vector<Value> cells{Value::error(ErrorCode::Value), Value::error(ErrorCode::Value), Value::error(ErrorCode::NA),
                           Value::number(1.0)};
  ASSERT_TRUE(sheet.commit_spill(10U, 10U, 4U, 1U, std::move(cells), every_value));
  EXPECT_FALSE(sheet.spill_element_detail_at(10U, 10U).has_value());
  EXPECT_TRUE(sheet.spill_element_detail_at(11U, 10U).has_value());
  EXPECT_FALSE(sheet.spill_element_detail_at(12U, 10U).has_value());
  EXPECT_FALSE(sheet.spill_element_detail_at(13U, 10U).has_value());
  EXPECT_EQ(sheet.spill_element_detail_count(), 1U);
}

// A read of an element sees its detail, one at a time or in a range, and a stored-cell snapshot never holds it.
TEST(SpillElementDetail, ReadsSeeTheElement) {
  constexpr std::uint32_t kK = 10U;
  Workbook wb = ElementBook();
  Set(wb, 0U, kK, "=ABS(X2)");
  Set(wb, 1U, kK, "=SUM(X1:X2)");
  Set(wb, 2U, kK, "=SUM(X1#)");
  Recalc(wb);
  ExpectDetail(wb, 0U, kK, ErrorCode::Value, Shape::kPropagated);
  EXPECT_EQ(wb.sheet(0U).error_detail_at(0U, kK)->iftab, 24U);
  ExpectDetail(wb, 1U, kK, ErrorCode::Value, Shape::kPropagated);
  ExpectDetail(wb, 2U, kK, ErrorCode::Value, Shape::kPropagated);
  EXPECT_TRUE(wb.sheet(0U).has_error_detail_in(1U, kX, 1U, kX));
  for (const auto& [address, detail] : wb.sheet(0U).error_details()) {
    EXPECT_FALSE(address.row == 1U && address.col == kX);
  }
}

// A spill of plain errors stores nothing per element and mints nothing; a range read that misses every detail
// region mints nothing either.
TEST(SpillElementDetail, PlainSpillsAndMissingReadsDoNoWork) {
  constexpr std::uint32_t kK = 10U;
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::error(ErrorCode::NA))));
  Set(wb, 3U, 15U, "=\"a\"+1");
  Set(wb, 0U, kE, "=SEQUENCE(3)/{1;0;1}");
  Set(wb, 4U, kE, "=VSTACK(P4,P4,A1)");
  eval::reset_error_handle_mints();
  Recalc(wb);
  EXPECT_EQ(wb.sheet(0U).spill_element_detail_count(), 0U);
  EXPECT_EQ(eval::error_handle_mints(), 0U);

  Workbook rich = ElementBook();
  Set(rich, 0U, kK, "=SUM(H1:I3,A1:A2)");
  eval::reset_error_handle_mints();
  Recalc(rich);
  EXPECT_EQ(eval::error_handle_mints(), 0U);
  EXPECT_EQ(rich.sheet(0U).spill_element_detail_count(), 1U);
}

struct CellLayoutMirror {
  std::string formula_text;
  Value cached_value = Value::blank();
  std::unique_ptr<std::string> cached_text_owned;
  std::unique_ptr<FormulaTree> tree;
  std::unique_ptr<CellTextRuns> text_runs;
  std::uint32_t xf_index = 0;
  PhoneticProperties phonetic_props;
  bool dynamic_array : 1;
  bool has_explicit_xf : 1;
  bool show_phonetic : 1;
  bool phonetic_present : 1;
  std::uint16_t array_block_cols = 0;
  std::uint32_t array_block_rows = 0;
};
static_assert(sizeof(Cell) == sizeof(CellLayoutMirror), "Cell gained a member");

/// The cell as it was with its annotation runs stored in place.
struct CellWithRunsInPlace : CellLayoutMirror {
  std::vector<PhoneticRun> phonetic_runs;
};
static_assert(sizeof(Cell) < sizeof(CellWithRunsInPlace), "Annotation runs moved back into the cell");
static_assert(sizeof(Value) <= 24U, "Value grew");

}  // namespace
}  // namespace formulon
