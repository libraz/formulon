//
// Which error a function returns when its array arguments hold error cells, a
// spill reference `Y3#` included, against Mac Excel 16.118: the order of the
// error scan against the shape check, and the order within the scan. Every
// case is a formula Excel evaluated over the same cells.

#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <utility>

#include "eval/function_registry.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// J1:J3 = 1, 2, 4      K1:K2 = 2, 3          L1:L3 = #VALUE!, 2, 5
// P1:P3 = 1, #N/A, 3   Q1:Q3 = #VALUE!, 2, 3  M3:M6 = 2, #VALUE!, #VALUE!, #NAME?, spilled again by Y3
// Z1:AA2 = [1, 2; #N/A, 4]  AC1:AD2 = [1, #VALUE!; 3, 4]
// N1:N3 = 2, #VALUE!, 5  O1:O2 = 2, #VALUE!  R1:T1 = 1, 2, 3  U1:U3 = 2, 5, #VALUE!
// W1:W3 = #N/A, 2, 3     X1:X3 = #VALUE!, 2, 3  V1:V2 = 0.5, 0.5
// AY1:AY2 = "a", "b"     BG1 = TRUE             AZ1:AZ2 stay blank
// BK1 = a GROUPBY #VALUE! of sub-type 37          BM1:BM3 = BK1:BK3, spilled
constexpr std::pair<const char*, const char*> kCells[] = {
    {"J1", "=1"},       {"J2", "=2"},       {"J3", "=4"},          {"K1", "=2"},       {"K2", "=3"},
    {"L1", "=\"a\"+1"}, {"L2", "=2"},       {"L3", "=5"},          {"P1", "=1"},       {"P2", "=NA()"},
    {"P3", "=3"},       {"Q1", "=\"a\"+1"}, {"Q2", "=2"},          {"Q3", "=3"},       {"M3", "=2"},
    {"M4", "=\"a\"+1"}, {"M5", "=\"b\"+1"}, {"M6", "=NOSUCHFN()"}, {"Y3", "=M3:M6"},   {"Z1", "=1"},
    {"AA1", "=2"},      {"Z2", "=NA()"},    {"AA2", "=4"},         {"AC1", "=1"},      {"AD1", "=\"a\"+1"},
    {"AC2", "=3"},      {"AD2", "=4"},      {"N1", "=2"},          {"N2", "=\"a\"+1"}, {"N3", "=5"},
    {"O1", "=2"},       {"O2", "=\"a\"+1"}, {"R1", "=1"},          {"S1", "=2"},       {"T1", "=3"},
    {"U1", "=2"},       {"U2", "=5"},       {"U3", "=\"a\"+1"},    {"W1", "=NA()"},    {"W2", "=2"},
    {"W3", "=3"},       {"X1", "=\"a\"+1"}, {"X2", "=2"},          {"X3", "=3"},       {"V1", "=0.5"},
    {"V2", "=0.5"},     {"AY1", "=\"a\""},  {"AY2", "=\"b\""},     {"BG1", "=TRUE"},
};
// Cells holding a rich error.
constexpr std::pair<const char*, const char*> kRichErrorCells[] = {
    {"BK1", "=GROUPBY(J1:J3,K1:K3,1)"},
    {"BM1", "=BK1:BK3"},
};

constexpr std::uint32_t kOutCol = 40U;  // AO: below and right of every input
constexpr std::uint32_t kOutStep = 6U;  // a 4x1 result spills clear of the next case

std::pair<std::uint32_t, std::uint32_t> At(const std::string& a1) {
  std::uint32_t col = 0;
  std::size_t i = 0;
  for (; i < a1.size() && a1[i] >= 'A' && a1[i] <= 'Z'; ++i) {
    col = col * 26U + static_cast<std::uint32_t>(a1[i] - 'A' + 1);
  }
  return {static_cast<std::uint32_t>(std::stoul(a1.substr(i))) - 1U, col - 1U};
}

struct Case {
  const char* formula;
  ErrorCode code;
  // -1 leaves the detail unchecked, 0 is a plain error, else the #VALUE! sub-type.
  int sub_type = -1;
};

// Writes every case into one book over kCells and recalculates once.
template <typename C, std::size_t N>
void Calculate(Workbook& wb, const C (&cases)[N]) {
  for (const auto& [a1, formula] : kCells) {
    const auto [row, col] = At(a1);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, formula))) << a1;
  }
  for (const auto& [a1, formula] : kRichErrorCells) {
    const auto [row, col] = At(a1);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, formula))) << a1;
  }
  for (std::uint32_t i = 0; i < N; ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, kOutStep * i, kOutCol, cases[i].formula)))
        << cases[i].formula;
  }
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
}

template <std::size_t N>
void ExpectErrors(const Case (&cases)[N]) {
  Workbook wb = Workbook::create();
  ASSERT_NO_FATAL_FAILURE(Calculate(wb, cases));
  for (std::uint32_t i = 0; i < N; ++i) {
    SCOPED_TRACE(cases[i].formula);
    const Value v = wb.sheet(0U).resolve_cell_value(kOutStep * i, kOutCol);
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), cases[i].code);
    if (cases[i].sub_type < 0) {
      continue;
    }
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(kOutStep * i, kOutCol);
    if (cases[i].sub_type == 0) {
      EXPECT_FALSE(detail.has_value());
      continue;
    }
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kSubType);
    EXPECT_EQ(detail->sub_type, static_cast<std::uint32_t>(cases[i].sub_type));
  }
}

struct NumberCase {
  const char* formula;
  double value;
};

template <std::size_t N>
void ExpectNumbers(const NumberCase (&cases)[N]) {
  Workbook wb = Workbook::create();
  ASSERT_NO_FATAL_FAILURE(Calculate(wb, cases));
  for (std::uint32_t i = 0; i < N; ++i) {
    SCOPED_TRACE(cases[i].formula);
    const Value v = wb.sheet(0U).resolve_cell_value(kOutStep * i, kOutCol);
    ASSERT_TRUE(v.is_number());
    EXPECT_DOUBLE_EQ(v.as_number(), cases[i].value);
  }
}

constexpr ErrorCode kV = ErrorCode::Value;
constexpr ErrorCode kNa = ErrorCode::NA;
constexpr ErrorCode kDiv0 = ErrorCode::Div0;
constexpr ErrorCode kNum = ErrorCode::Num;

// SUMPRODUCT scans every argument in turn, each row-major, before it compares
// shapes; a spill reference is read as its cells.
TEST(ArrayErrorOrder, SumproductScansArgumentsBeforeShapes) {
  const Case cases[] = {
      {"=SUMPRODUCT(Y3#)", kV},
      {"=SUMPRODUCT(1,Y3#)", kV},
      {"=SUMPRODUCT(Y3#,Y3#)", kV},
      {"=SUMPRODUCT(Y3#,J1)", kV},
      {"=SUMPRODUCT(M3:M6)", kV},
      {"=SUMPRODUCT(1,P1:P3)", kNa},
      {"=SUMPRODUCT(P1:P3,J1:J3,K1:K2)", kNa},
      {"=SUMPRODUCT(L1:L3,P1:P3)", kV},
      {"=SUMPRODUCT(P1:P3,L1:L3)", kNa},
      {"=SUMPRODUCT(P1:P3,Q1:Q3)", kNa},
      {"=SUMPRODUCT(Q1:Q3,P1:P3)", kV},
      {"=SUMPRODUCT(Z1:AA2,AC1:AD2)", kNa},
      {"=SUMPRODUCT(AC1:AD2,Z1:AA2)", kV},
      {"=SUMPRODUCT(J1:J3,K1:K2)", kV},
  };
  ExpectErrors(cases);
}

// MMULT, MDETERM and MINVERSE scan their arguments for an error cell, row-major
// and argument by argument, before the shape check.
TEST(ArrayErrorOrder, MatrixFunctionsScanErrorsBeforeShapes) {
  const Case cases[] = {
      {"=MMULT(P1:P3,P1:P3)", kNa},    {"=MMULT(Y3#,J1)", kV},         {"=MMULT(1,Y3#)", kV},
      {"=MMULT(L1:L3,P1:P3)", kV},     {"=MMULT(P1:P3,L1:L3)", kNa},   {"=MMULT(P1:P3,Q1:Q3)", kNa},
      {"=MMULT(Z1:AA2,AC1:AD2)", kNa}, {"=MMULT(AC1:AD2,Z1:AA2)", kV}, {"=MMULT(J1:J3,K1:K2)", kV},
      {"=MDETERM(P1:P3)", kNa},        {"=MDETERM(P1:Q3)", kV},        {"=MDETERM(Z1:AA2)", kNa},
      {"=MDETERM(L1:L3)", kV},         {"=MDETERM(J1:J3)", kV},        {"=MDETERM(Y3#)", kV},
      {"=MINVERSE(P1:P3)", kNa},       {"=MINVERSE(Z1:AA2)", kNa},     {"=MINVERSE(L1:L3)", kV},
      {"=MINVERSE(Y3#)", kV},
  };
  ExpectErrors(cases);
}

// GROUPBY / PIVOTBY: a values argument that is one error cell gives that error,
// then a function argument that is no callable gives sub-type 37, then a field
// whose row count differs from the values' gives sub-type 32. A key field that
// is one error cell is only a row mismatch.
TEST(ArrayErrorOrder, GroupByChecksValuesThenFunctionThenRows) {
  const Case cases[] = {
      {"=GROUPBY(J1:J3,K1:K2,SUM)", kV, 32},
      {"=GROUPBY(J1:J3,K1:K2,1)", kV, 37},
      {"=GROUPBY(J1:J3,M4,1)", kV, 0},
      {"=GROUPBY(J1:J3,M4,SUM)", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1)", kV, 37},
      {"=GROUPBY(M4,J1:J3,1)", kV, 37},
      {"=GROUPBY(M4,J1:J3,SUM)", kV, 32},
      {"=GROUPBY(J1:J3,P1:P3,1)", kV, 37},
      {"=GROUPBY(1,Y3#,1)", kV, 37},
      {"=PIVOTBY(J1:J3,J1:J3,K1:K2,SUM)", kV, 32},
      {"=PIVOTBY(J1:J3,J1:J3,K1:K2,1)", kV, 37},
      {"=PIVOTBY(J1:J3,J1:J3,M4,1)", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,M4,SUM)", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,1)", kV, 37},
      {"=PIVOTBY(J1:J3,K1:K2,J1:J3,1)", kV, 37},
      {"=PIVOTBY(M4,J1:J3,J1:J3,1)", kV, 37},
      {"=PIVOTBY(J1:J3,M4,J1:J3,1)", kV, 37},
      {"=PIVOTBY(J1:J3,J1:J3,P1:P3,1)", kV, 37},
      {"=PIVOTBY(1,1,Y3#,1)", kV, 37},
  };
  ExpectErrors(cases);
}

// Paired-array functions: a one-element argument holding an error answers
// first; then element counts that differ are #N/A whatever the errors; then
// the error scan runs in the order each function declares, pairwise for the
// statistics and T.TEST, argument by argument for SUMX2MY2, SUMXMY2,
// CHISQ.TEST and PROB. A lone value is a one-element argument.
TEST(ArrayErrorOrder, PairedStatisticsScanInDeclaredOrder) {
  const Case cases[] = {
      {"=CORREL(L1:L3,K1:K2)", kNa},
      {"=CORREL(L1:L3,J1)", kNa},
      {"=CORREL(N1:N3,K1:K2)", kNa},
      {"=CORREL(U1:U3,K1:K2)", kNa},
      {"=CORREL(J1:J3,O1:O2)", kNa},
      {"=CORREL(P1:P3,Q1:Q3)", kV},
      {"=CORREL(Q1:Q3,P1:P3)", kV},
      {"=CORREL(J1:J3,K1:K2)", kNa},
      {"=CORREL(R1:T1,L1:L3)", kV},
      {"=CORREL(L1:L3,J1:J3)", kV},
      {"=CORREL(M4,J1:J3)", kV},
      {"=CORREL(K1:K2,L1:L3)", kNa},
      {"=CORREL(O1:O2,J1:J3)", kNa},
      {"=CORREL(J1,L1:L3)", kNa},
      {"=CORREL(Y3#,J1)", kNa},
      {"=CORREL(Y3#,J1:J3)", kNa},
      {"=CORREL(Y3#,J1:J4)", kV},
      {"=CORREL(J1,M4)", kV},
      {"=PEARSON(L1:L3,K1:K2)", kNa},
      {"=PEARSON(L1:L3,J1)", kNa},
      {"=PEARSON(N1:N3,K1:K2)", kNa},
      {"=PEARSON(U1:U3,K1:K2)", kNa},
      {"=PEARSON(J1:J3,O1:O2)", kNa},
      {"=PEARSON(P1:P3,Q1:Q3)", kV},
      {"=PEARSON(Q1:Q3,P1:P3)", kV},
      {"=PEARSON(J1:J3,K1:K2)", kNa},
      {"=PEARSON(R1:T1,L1:L3)", kV},
      {"=PEARSON(L1:L3,J1:J3)", kV},
      {"=PEARSON(M4,J1:J3)", kV},
      {"=PEARSON(K1:K2,L1:L3)", kNa},
      {"=PEARSON(O1:O2,J1:J3)", kNa},
      {"=PEARSON(J1,L1:L3)", kNa},
      {"=PEARSON(Y3#,J1)", kNa},
      {"=PEARSON(Y3#,J1:J3)", kNa},
      {"=PEARSON(Y3#,J1:J4)", kV},
      {"=PEARSON(J1,M4)", kV},
      {"=RSQ(L1:L3,K1:K2)", kNa},
      {"=RSQ(L1:L3,J1)", kNa},
      {"=RSQ(N1:N3,K1:K2)", kNa},
      {"=RSQ(U1:U3,K1:K2)", kNa},
      {"=RSQ(J1:J3,O1:O2)", kNa},
      {"=RSQ(P1:P3,Q1:Q3)", kV},
      {"=RSQ(Q1:Q3,P1:P3)", kV},
      {"=RSQ(J1:J3,K1:K2)", kNa},
      {"=RSQ(R1:T1,L1:L3)", kV},
      {"=RSQ(L1:L3,J1:J3)", kV},
      {"=RSQ(M4,J1:J3)", kV},
      {"=RSQ(K1:K2,L1:L3)", kNa},
      {"=RSQ(O1:O2,J1:J3)", kNa},
      {"=RSQ(J1,L1:L3)", kNa},
      {"=RSQ(Y3#,J1)", kNa},
      {"=RSQ(Y3#,J1:J3)", kNa},
      {"=RSQ(Y3#,J1:J4)", kV},
      {"=RSQ(J1,M4)", kV},
      {"=SLOPE(L1:L3,K1:K2)", kNa},
      {"=SLOPE(L1:L3,J1)", kNa},
      {"=SLOPE(N1:N3,K1:K2)", kNa},
      {"=SLOPE(U1:U3,K1:K2)", kNa},
      {"=SLOPE(J1:J3,O1:O2)", kNa},
      {"=SLOPE(P1:P3,Q1:Q3)", kV},
      {"=SLOPE(Q1:Q3,P1:P3)", kV},
      {"=SLOPE(J1:J3,K1:K2)", kNa},
      {"=SLOPE(R1:T1,L1:L3)", kV},
      {"=SLOPE(L1:L3,J1:J3)", kV},
      {"=SLOPE(M4,J1:J3)", kV},
      {"=SLOPE(K1:K2,L1:L3)", kNa},
      {"=SLOPE(O1:O2,J1:J3)", kNa},
      {"=SLOPE(J1,L1:L3)", kNa},
      {"=SLOPE(Y3#,J1)", kNa},
      {"=SLOPE(Y3#,J1:J3)", kNa},
      {"=SLOPE(Y3#,J1:J4)", kV},
      {"=SLOPE(J1,M4)", kV},
      {"=INTERCEPT(L1:L3,K1:K2)", kNa},
      {"=INTERCEPT(L1:L3,J1)", kNa},
      {"=INTERCEPT(N1:N3,K1:K2)", kNa},
      {"=INTERCEPT(U1:U3,K1:K2)", kNa},
      {"=INTERCEPT(J1:J3,O1:O2)", kNa},
      {"=INTERCEPT(P1:P3,Q1:Q3)", kV},
      {"=INTERCEPT(Q1:Q3,P1:P3)", kV},
      {"=INTERCEPT(J1:J3,K1:K2)", kNa},
      {"=INTERCEPT(R1:T1,L1:L3)", kV},
      {"=INTERCEPT(L1:L3,J1:J3)", kV},
      {"=INTERCEPT(M4,J1:J3)", kV},
      {"=INTERCEPT(K1:K2,L1:L3)", kNa},
      {"=INTERCEPT(O1:O2,J1:J3)", kNa},
      {"=INTERCEPT(J1,L1:L3)", kNa},
      {"=INTERCEPT(Y3#,J1)", kNa},
      {"=INTERCEPT(Y3#,J1:J3)", kNa},
      {"=INTERCEPT(Y3#,J1:J4)", kV},
      {"=INTERCEPT(J1,M4)", kV},
      {"=STEYX(L1:L3,K1:K2)", kNa},
      {"=STEYX(L1:L3,J1)", kNa},
      {"=STEYX(N1:N3,K1:K2)", kNa},
      {"=STEYX(U1:U3,K1:K2)", kNa},
      {"=STEYX(J1:J3,O1:O2)", kNa},
      {"=STEYX(P1:P3,Q1:Q3)", kV},
      {"=STEYX(Q1:Q3,P1:P3)", kV},
      {"=STEYX(J1:J3,K1:K2)", kNa},
      {"=STEYX(R1:T1,L1:L3)", kV},
      {"=STEYX(L1:L3,J1:J3)", kV},
      {"=STEYX(M4,J1:J3)", kV},
      {"=STEYX(K1:K2,L1:L3)", kNa},
      {"=STEYX(O1:O2,J1:J3)", kNa},
      {"=STEYX(J1,L1:L3)", kNa},
      {"=STEYX(Y3#,J1)", kNa},
      {"=STEYX(Y3#,J1:J3)", kNa},
      {"=STEYX(Y3#,J1:J4)", kV},
      {"=STEYX(J1,M4)", kV},
      {"=COVAR(L1:L3,K1:K2)", kNa},
      {"=COVAR(L1:L3,J1)", kNa},
      {"=COVAR(N1:N3,K1:K2)", kNa},
      {"=COVAR(U1:U3,K1:K2)", kNa},
      {"=COVAR(J1:J3,O1:O2)", kNa},
      {"=COVAR(P1:P3,Q1:Q3)", kV},
      {"=COVAR(Q1:Q3,P1:P3)", kV},
      {"=COVAR(J1:J3,K1:K2)", kNa},
      {"=COVAR(R1:T1,L1:L3)", kV},
      {"=COVAR(L1:L3,J1:J3)", kV},
      {"=COVAR(M4,J1:J3)", kV},
      {"=COVAR(K1:K2,L1:L3)", kNa},
      {"=COVAR(O1:O2,J1:J3)", kNa},
      {"=COVAR(J1,L1:L3)", kNa},
      {"=COVAR(Y3#,J1)", kNa},
      {"=COVAR(Y3#,J1:J3)", kNa},
      {"=COVAR(Y3#,J1:J4)", kV},
      {"=COVAR(J1,M4)", kV},
      {"=COVARIANCE.S(L1:L3,K1:K2)", kNa},
      {"=COVARIANCE.S(L1:L3,J1)", kNa},
      {"=COVARIANCE.S(N1:N3,K1:K2)", kNa},
      {"=COVARIANCE.S(U1:U3,K1:K2)", kNa},
      {"=COVARIANCE.S(J1:J3,O1:O2)", kNa},
      {"=COVARIANCE.S(P1:P3,Q1:Q3)", kV},
      {"=COVARIANCE.S(Q1:Q3,P1:P3)", kV},
      {"=COVARIANCE.S(J1:J3,K1:K2)", kNa},
      {"=COVARIANCE.S(R1:T1,L1:L3)", kV},
      {"=COVARIANCE.S(L1:L3,J1:J3)", kV},
      {"=COVARIANCE.S(M4,J1:J3)", kV},
      {"=COVARIANCE.S(K1:K2,L1:L3)", kNa},
      {"=COVARIANCE.S(O1:O2,J1:J3)", kNa},
      {"=COVARIANCE.S(J1,L1:L3)", kNa},
      {"=COVARIANCE.S(Y3#,J1)", kNa},
      {"=COVARIANCE.S(Y3#,J1:J3)", kNa},
      {"=COVARIANCE.S(Y3#,J1:J4)", kV},
      {"=COVARIANCE.S(J1,M4)", kV},
      {"=FORECAST(1,L1:L3,K1:K2)", kNa},
      {"=FORECAST(1,L1:L3,J1)", kNa},
      {"=FORECAST(1,N1:N3,K1:K2)", kNa},
      {"=FORECAST(1,U1:U3,K1:K2)", kNa},
      {"=FORECAST(1,J1:J3,O1:O2)", kNa},
      {"=FORECAST(1,P1:P3,Q1:Q3)", kV},
      {"=FORECAST(1,Q1:Q3,P1:P3)", kV},
      {"=FORECAST(1,J1:J3,K1:K2)", kNa},
      {"=FORECAST(1,R1:T1,L1:L3)", kV},
      {"=FORECAST(1,L1:L3,J1:J3)", kV},
      {"=FORECAST(1,M4,J1:J3)", kV},
      {"=FORECAST(1,K1:K2,L1:L3)", kNa},
      {"=FORECAST(1,O1:O2,J1:J3)", kNa},
      {"=FORECAST(1,J1,L1:L3)", kNa},
      {"=FORECAST(1,Y3#,J1)", kNa},
      {"=FORECAST(1,Y3#,J1:J3)", kNa},
      {"=FORECAST(1,Y3#,J1:J4)", kV},
      {"=FORECAST(1,J1,M4)", kV},
      {"=SUMX2MY2(L1:L3,K1:K2)", kNa},
      {"=SUMX2MY2(L1:L3,J1)", kNa},
      {"=SUMX2MY2(N1:N3,K1:K2)", kNa},
      {"=SUMX2MY2(U1:U3,K1:K2)", kNa},
      {"=SUMX2MY2(J1:J3,O1:O2)", kNa},
      {"=SUMX2MY2(P1:P3,Q1:Q3)", kNa},
      {"=SUMX2MY2(Q1:Q3,P1:P3)", kV},
      {"=SUMX2MY2(J1:J3,K1:K2)", kNa},
      {"=SUMX2MY2(R1:T1,L1:L3)", kV},
      {"=SUMX2MY2(L1:L3,J1:J3)", kV},
      {"=SUMX2MY2(M4,J1:J3)", kV},
      {"=SUMX2MY2(K1:K2,L1:L3)", kNa},
      {"=SUMX2MY2(O1:O2,J1:J3)", kNa},
      {"=SUMX2MY2(J1,L1:L3)", kNa},
      {"=SUMX2MY2(Y3#,J1)", kNa},
      {"=SUMX2MY2(Y3#,J1:J3)", kNa},
      {"=SUMX2MY2(Y3#,J1:J4)", kV},
      {"=SUMX2MY2(J1,M4)", kV},
      {"=SUMXMY2(L1:L3,K1:K2)", kNa},
      {"=SUMXMY2(L1:L3,J1)", kNa},
      {"=SUMXMY2(N1:N3,K1:K2)", kNa},
      {"=SUMXMY2(U1:U3,K1:K2)", kNa},
      {"=SUMXMY2(J1:J3,O1:O2)", kNa},
      {"=SUMXMY2(P1:P3,Q1:Q3)", kNa},
      {"=SUMXMY2(Q1:Q3,P1:P3)", kV},
      {"=SUMXMY2(J1:J3,K1:K2)", kNa},
      {"=SUMXMY2(R1:T1,L1:L3)", kV},
      {"=SUMXMY2(L1:L3,J1:J3)", kV},
      {"=SUMXMY2(M4,J1:J3)", kV},
      {"=SUMXMY2(K1:K2,L1:L3)", kNa},
      {"=SUMXMY2(O1:O2,J1:J3)", kNa},
      {"=SUMXMY2(J1,L1:L3)", kNa},
      {"=SUMXMY2(Y3#,J1)", kNa},
      {"=SUMXMY2(Y3#,J1:J3)", kNa},
      {"=SUMXMY2(Y3#,J1:J4)", kV},
      {"=SUMXMY2(J1,M4)", kV},
      {"=T.TEST(L1:L3,K1:K2,2,1)", kNa},
      {"=T.TEST(L1:L3,J1,2,1)", kNa},
      {"=T.TEST(N1:N3,K1:K2,2,1)", kNa},
      {"=T.TEST(U1:U3,K1:K2,2,1)", kNa},
      {"=T.TEST(J1:J3,O1:O2,2,1)", kNa},
      {"=T.TEST(P1:P3,Q1:Q3,2,1)", kV},
      {"=T.TEST(Q1:Q3,P1:P3,2,1)", kV},
      {"=T.TEST(J1:J3,K1:K2,2,1)", kNa},
      {"=T.TEST(R1:T1,L1:L3,2,1)", kV},
      {"=T.TEST(L1:L3,J1:J3,2,1)", kV},
      {"=T.TEST(M4,J1:J3,2,1)", kV},
      {"=T.TEST(K1:K2,L1:L3,2,1)", kNa},
      {"=T.TEST(O1:O2,J1:J3,2,1)", kNa},
      {"=T.TEST(J1,L1:L3,2,1)", kNa},
      {"=T.TEST(Y3#,J1,2,1)", kNa},
      {"=T.TEST(Y3#,J1:J3,2,1)", kNa},
      {"=T.TEST(Y3#,J1:J4,2,1)", kV},
      {"=T.TEST(J1,M4,2,1)", kV},
      {"=CHISQ.TEST(L1:L3,K1:K2)", kNa},
      {"=CHISQ.TEST(L1:L3,J1)", kNa},
      {"=CHISQ.TEST(N1:N3,K1:K2)", kNa},
      {"=CHISQ.TEST(U1:U3,K1:K2)", kNa},
      {"=CHISQ.TEST(J1:J3,O1:O2)", kNa},
      {"=CHISQ.TEST(P1:P3,Q1:Q3)", kNa},
      {"=CHISQ.TEST(Q1:Q3,P1:P3)", kV},
      {"=CHISQ.TEST(J1:J3,K1:K2)", kNa},
      {"=CHISQ.TEST(R1:T1,L1:L3)", kV},
      {"=CHISQ.TEST(L1:L3,J1:J3)", kV},
      {"=CHISQ.TEST(M4,J1:J3)", kV},
      {"=CHISQ.TEST(K1:K2,L1:L3)", kNa},
      {"=CHISQ.TEST(O1:O2,J1:J3)", kNa},
      {"=CHISQ.TEST(J1,L1:L3)", kNa},
      {"=CHISQ.TEST(Y3#,J1)", kNa},
      {"=CHISQ.TEST(Y3#,J1:J3)", kNa},
      {"=CHISQ.TEST(Y3#,J1:J4)", kV},
      {"=CHISQ.TEST(J1,M4)", kV},
      {"=PROB(L1:L3,K1:K2,1)", kNa},
      {"=PROB(L1:L3,J1,1)", kNa},
      {"=PROB(N1:N3,K1:K2,1)", kNa},
      {"=PROB(U1:U3,K1:K2,1)", kNa},
      {"=PROB(J1:J3,O1:O2,1)", kNa},
      {"=PROB(P1:P3,Q1:Q3,1)", kNa},
      {"=PROB(Q1:Q3,P1:P3,1)", kV},
      {"=PROB(J1:J3,K1:K2,1)", kNa},
      {"=PROB(R1:T1,J1:J3,1)", kNum},
      {"=PROB(R1:T1,L1:L3,1)", kV},
      {"=PROB(L1:L3,J1:J3,1)", kV},
      {"=PROB(M4,J1:J3,1)", kV},
      {"=PROB(K1:K2,L1:L3,1)", kNa},
      {"=PROB(O1:O2,J1:J3,1)", kNa},
      {"=PROB(J1,L1:L3,1)", kNa},
      {"=PROB(Y3#,J1,1)", kNa},
      {"=PROB(Y3#,J1:J3,1)", kNa},
      {"=PROB(Y3#,J1:J4,1)", kV},
      {"=PROB(J1,M4,1)", kV},
      {"=CORREL(1,2)", kDiv0},
      {"=CORREL(J1,K1)", kDiv0},
      {"=CORREL(1,K1)", kDiv0},
      {"=CORREL(3,3)", kDiv0},
      {"=PEARSON(1,2)", kDiv0},
      {"=PEARSON(J1,K1)", kDiv0},
      {"=PEARSON(1,K1)", kDiv0},
      {"=PEARSON(3,3)", kDiv0},
      {"=RSQ(1,2)", kDiv0},
      {"=RSQ(J1,K1)", kDiv0},
      {"=RSQ(1,K1)", kDiv0},
      {"=RSQ(3,3)", kDiv0},
      {"=SLOPE(1,2)", kDiv0},
      {"=SLOPE(J1,K1)", kDiv0},
      {"=SLOPE(1,K1)", kDiv0},
      {"=SLOPE(3,3)", kDiv0},
      {"=INTERCEPT(1,2)", kDiv0},
      {"=INTERCEPT(J1,K1)", kDiv0},
      {"=INTERCEPT(1,K1)", kDiv0},
      {"=INTERCEPT(3,3)", kDiv0},
      {"=STEYX(1,2)", kDiv0},
      {"=STEYX(J1,K1)", kDiv0},
      {"=STEYX(1,K1)", kDiv0},
      {"=STEYX(3,3)", kDiv0},
      {"=COVARIANCE.S(1,2)", kDiv0},
      {"=COVARIANCE.S(J1,K1)", kDiv0},
      {"=COVARIANCE.S(1,K1)", kDiv0},
      {"=COVARIANCE.S(3,3)", kDiv0},
      {"=FORECAST(1,1,2)", kDiv0},
      {"=FORECAST(1,J1,K1)", kDiv0},
      {"=FORECAST(1,1,K1)", kDiv0},
      {"=FORECAST(1,3,3)", kDiv0},
      {"=T.TEST(1,2,2,1)", kDiv0},
      {"=T.TEST(J1,K1,2,1)", kDiv0},
      {"=T.TEST(1,K1,2,1)", kDiv0},
      {"=T.TEST(3,3,2,1)", kDiv0},
      {"=CHISQ.TEST(1,2)", kNa},
      {"=CHISQ.TEST(J1,K1)", kNa},
      {"=CHISQ.TEST(1,K1)", kNa},
      {"=CHISQ.TEST(3,3)", kNa},
      {"=PROB(1,2,1)", kNum},
      {"=PROB(J1,K1,1)", kNum},
      {"=PROB(1,K1,1)", kNum},
      {"=PROB(3,3,1)", kNum},
      {"=FORECAST(1,1,1)", kDiv0},
      {"=CORREL(W1:W3,X1:X3)", kNa},
      {"=CORREL(X1:X3,W1:W3)", kV},
      {"=CORREL(Z1:AA2,AC1:AD2)", kV},
      {"=CORREL(AC1:AD2,Z1:AA2)", kV},
      {"=CORREL(P1:P3,K1:K2)", kNa},
      {"=CORREL(K1:K2,P1:P3)", kNa},
      {"=CORREL(P1:P3,J1)", kNa},
      {"=PEARSON(W1:W3,X1:X3)", kNa},
      {"=PEARSON(X1:X3,W1:W3)", kV},
      {"=PEARSON(Z1:AA2,AC1:AD2)", kV},
      {"=PEARSON(AC1:AD2,Z1:AA2)", kV},
      {"=PEARSON(P1:P3,K1:K2)", kNa},
      {"=PEARSON(K1:K2,P1:P3)", kNa},
      {"=PEARSON(P1:P3,J1)", kNa},
      {"=RSQ(W1:W3,X1:X3)", kNa},
      {"=RSQ(X1:X3,W1:W3)", kV},
      {"=RSQ(Z1:AA2,AC1:AD2)", kV},
      {"=RSQ(AC1:AD2,Z1:AA2)", kV},
      {"=RSQ(P1:P3,K1:K2)", kNa},
      {"=RSQ(K1:K2,P1:P3)", kNa},
      {"=RSQ(P1:P3,J1)", kNa},
      {"=SLOPE(W1:W3,X1:X3)", kNa},
      {"=SLOPE(X1:X3,W1:W3)", kV},
      {"=SLOPE(Z1:AA2,AC1:AD2)", kV},
      {"=SLOPE(AC1:AD2,Z1:AA2)", kV},
      {"=SLOPE(P1:P3,K1:K2)", kNa},
      {"=SLOPE(K1:K2,P1:P3)", kNa},
      {"=SLOPE(P1:P3,J1)", kNa},
      {"=INTERCEPT(W1:W3,X1:X3)", kNa},
      {"=INTERCEPT(X1:X3,W1:W3)", kV},
      {"=INTERCEPT(Z1:AA2,AC1:AD2)", kV},
      {"=INTERCEPT(AC1:AD2,Z1:AA2)", kV},
      {"=INTERCEPT(P1:P3,K1:K2)", kNa},
      {"=INTERCEPT(K1:K2,P1:P3)", kNa},
      {"=INTERCEPT(P1:P3,J1)", kNa},
      {"=STEYX(W1:W3,X1:X3)", kNa},
      {"=STEYX(X1:X3,W1:W3)", kV},
      {"=STEYX(Z1:AA2,AC1:AD2)", kV},
      {"=STEYX(AC1:AD2,Z1:AA2)", kV},
      {"=STEYX(P1:P3,K1:K2)", kNa},
      {"=STEYX(K1:K2,P1:P3)", kNa},
      {"=STEYX(P1:P3,J1)", kNa},
      {"=COVAR(W1:W3,X1:X3)", kNa},
      {"=COVAR(X1:X3,W1:W3)", kV},
      {"=COVAR(Z1:AA2,AC1:AD2)", kV},
      {"=COVAR(AC1:AD2,Z1:AA2)", kV},
      {"=COVAR(P1:P3,K1:K2)", kNa},
      {"=COVAR(K1:K2,P1:P3)", kNa},
      {"=COVAR(P1:P3,J1)", kNa},
      {"=COVARIANCE.S(W1:W3,X1:X3)", kNa},
      {"=COVARIANCE.S(X1:X3,W1:W3)", kV},
      {"=COVARIANCE.S(Z1:AA2,AC1:AD2)", kV},
      {"=COVARIANCE.S(AC1:AD2,Z1:AA2)", kV},
      {"=COVARIANCE.S(P1:P3,K1:K2)", kNa},
      {"=COVARIANCE.S(K1:K2,P1:P3)", kNa},
      {"=COVARIANCE.S(P1:P3,J1)", kNa},
      {"=FORECAST(1,W1:W3,X1:X3)", kNa},
      {"=FORECAST(1,X1:X3,W1:W3)", kV},
      {"=FORECAST(1,Z1:AA2,AC1:AD2)", kV},
      {"=FORECAST(1,AC1:AD2,Z1:AA2)", kV},
      {"=FORECAST(1,P1:P3,K1:K2)", kNa},
      {"=FORECAST(1,K1:K2,P1:P3)", kNa},
      {"=FORECAST(1,P1:P3,J1)", kNa},
      {"=SUMX2MY2(W1:W3,X1:X3)", kNa},
      {"=SUMX2MY2(X1:X3,W1:W3)", kV},
      {"=SUMX2MY2(Z1:AA2,AC1:AD2)", kNa},
      {"=SUMX2MY2(AC1:AD2,Z1:AA2)", kV},
      {"=SUMX2MY2(P1:P3,K1:K2)", kNa},
      {"=SUMX2MY2(K1:K2,P1:P3)", kNa},
      {"=SUMX2MY2(P1:P3,J1)", kNa},
      {"=SUMXMY2(W1:W3,X1:X3)", kNa},
      {"=SUMXMY2(X1:X3,W1:W3)", kV},
      {"=SUMXMY2(Z1:AA2,AC1:AD2)", kNa},
      {"=SUMXMY2(AC1:AD2,Z1:AA2)", kV},
      {"=SUMXMY2(P1:P3,K1:K2)", kNa},
      {"=SUMXMY2(K1:K2,P1:P3)", kNa},
      {"=SUMXMY2(P1:P3,J1)", kNa},
      {"=T.TEST(W1:W3,X1:X3,2,1)", kNa},
      {"=T.TEST(X1:X3,W1:W3,2,1)", kV},
      {"=T.TEST(Z1:AA2,AC1:AD2,2,1)", kV},
      {"=T.TEST(AC1:AD2,Z1:AA2,2,1)", kV},
      {"=T.TEST(P1:P3,K1:K2,2,1)", kNa},
      {"=T.TEST(K1:K2,P1:P3,2,1)", kNa},
      {"=T.TEST(P1:P3,J1,2,1)", kNa},
      {"=CHISQ.TEST(W1:W3,X1:X3)", kNa},
      {"=CHISQ.TEST(X1:X3,W1:W3)", kV},
      {"=CHISQ.TEST(Z1:AA2,AC1:AD2)", kNa},
      {"=CHISQ.TEST(AC1:AD2,Z1:AA2)", kV},
      {"=CHISQ.TEST(P1:P3,K1:K2)", kNa},
      {"=CHISQ.TEST(K1:K2,P1:P3)", kNa},
      {"=CHISQ.TEST(P1:P3,J1)", kNa},
      {"=PROB(W1:W3,X1:X3,1)", kNa},
      {"=PROB(X1:X3,W1:W3,1)", kV},
      {"=PROB(Z1:AA2,AC1:AD2,1)", kNa},
      {"=PROB(AC1:AD2,Z1:AA2,1)", kV},
      {"=PROB(P1:P3,K1:K2,1)", kNa},
      {"=PROB(K1:K2,P1:P3,1)", kNa},
      {"=PROB(P1:P3,J1,1)", kNa},
  };
  ExpectErrors(cases);
}

// A row pairs with a column of the same count, and two lone values are a
// one-pair sample.
TEST(ArrayErrorOrder, PairedStatisticsPairRowsWithColumnsAndLoneValues) {
  const NumberCase cases[] = {
      {"=CORREL(R1:T1,J1:J3)", 0.9819805060619659},
      {"=PEARSON(R1:T1,J1:J3)", 0.9819805060619659},
      {"=RSQ(R1:T1,J1:J3)", 0.9642857142857145},
      {"=SLOPE(R1:T1,J1:J3)", 0.6428571428571429},
      {"=INTERCEPT(R1:T1,J1:J3)", 0.4999999999999998},
      {"=STEYX(R1:T1,J1:J3)", 0.2672612419124239},
      {"=COVAR(R1:T1,J1:J3)", 1.0},
      {"=COVARIANCE.S(R1:T1,J1:J3)", 1.5},
      {"=FORECAST(1,R1:T1,J1:J3)", 1.1428571428571428},
      {"=SUMX2MY2(R1:T1,J1:J3)", -7.0},
      {"=SUMXMY2(R1:T1,J1:J3)", 1.0},
      {"=T.TEST(R1:T1,J1:J3,2,1)", 0.42264973081037394},
      {"=CHISQ.TEST(R1:T1,J1:J3)", 0.8824969025845955},
      {"=COVAR(1,2)", 0.0},
      {"=COVAR(J1,K1)", 0.0},
      {"=COVAR(1,K1)", 0.0},
      {"=COVAR(3,3)", 0.0},
      {"=SUMX2MY2(1,2)", -3.0},
      {"=SUMX2MY2(J1,K1)", -3.0},
      {"=SUMX2MY2(1,K1)", -3.0},
      {"=SUMX2MY2(3,3)", 0.0},
      {"=SUMXMY2(1,2)", 1.0},
      {"=SUMXMY2(J1,K1)", 1.0},
      {"=SUMXMY2(1,K1)", 1.0},
      {"=SUMXMY2(3,3)", 0.0},
      {"=PROB(1,1,1,1)", 1.0},
      {"=PROB(J1:J2,V1:V2,1)", 0.5},
  };
  ExpectNumbers(cases);
}

// A one-element argument is read first, the first argument ahead of the
// second: an error as held, a blank cell as #VALUE!, both ahead of the extent
// comparison. Any other one-element value (text, a Boolean, a lone literal) is
// a dropped pair, and a sample with no pair left is #DIV/0!, the SUMX*
// functions included.
TEST(ArrayErrorOrder, PairedOneElementArgumentsReadFirst) {
  const Case cases[] = {
      {"=SUMX2PY2(L1:L3,K1:K2)", kNa},
      {"=SUMX2PY2(L1:L3,J1)", kNa},
      {"=SUMX2PY2(N1:N3,K1:K2)", kNa},
      {"=SUMX2PY2(U1:U3,K1:K2)", kNa},
      {"=SUMX2PY2(J1:J3,O1:O2)", kNa},
      {"=SUMX2PY2(P1:P3,Q1:Q3)", kNa},
      {"=SUMX2PY2(Q1:Q3,P1:P3)", kV},
      {"=SUMX2PY2(J1:J3,K1:K2)", kNa},
      {"=SUMX2PY2(R1:T1,L1:L3)", kV},
      {"=SUMX2PY2(L1:L3,J1:J3)", kV},
      {"=SUMX2PY2(M4,J1:J3)", kV},
      {"=SUMX2PY2(K1:K2,L1:L3)", kNa},
      {"=SUMX2PY2(O1:O2,J1:J3)", kNa},
      {"=SUMX2PY2(J1,L1:L3)", kNa},
      {"=SUMX2PY2(Y3#,J1)", kNa},
      {"=SUMX2PY2(Y3#,J1:J3)", kNa},
      {"=SUMX2PY2(Y3#,J1:J4)", kV},
      {"=SUMX2PY2(J1,M4)", kV},
      {"=SUMX2PY2(W1:W3,X1:X3)", kNa},
      {"=SUMX2PY2(X1:X3,W1:W3)", kV},
      {"=SUMX2PY2(Z1:AA2,AC1:AD2)", kNa},
      {"=SUMX2PY2(AC1:AD2,Z1:AA2)", kV},
      {"=SUMX2PY2(P1:P3,K1:K2)", kNa},
      {"=SUMX2PY2(K1:K2,P1:P3)", kNa},
      {"=SUMX2PY2(P1:P3,J1)", kNa},
      {"=CORREL(AZ1,2)", kV},
      {"=CORREL(2,AZ1)", kV},
      {"=CORREL(AZ1,K1)", kV},
      {"=CORREL(K1,AZ1)", kV},
      {"=CORREL(AZ1,AZ2)", kV},
      {"=CORREL(AY1,2)", kDiv0},
      {"=CORREL(2,AY1)", kDiv0},
      {"=CORREL(AZ1,TRUE)", kV},
      {"=CORREL(AZ1:AZ2,{2;3})", kDiv0},
      {"=PEARSON(AZ1,2)", kV},
      {"=PEARSON(2,AZ1)", kV},
      {"=PEARSON(AZ1,K1)", kV},
      {"=PEARSON(K1,AZ1)", kV},
      {"=PEARSON(AZ1,AZ2)", kV},
      {"=PEARSON(AY1,2)", kDiv0},
      {"=PEARSON(2,AY1)", kDiv0},
      {"=PEARSON(AZ1,TRUE)", kV},
      {"=PEARSON(AZ1:AZ2,{2;3})", kDiv0},
      {"=RSQ(AZ1,2)", kV},
      {"=RSQ(2,AZ1)", kV},
      {"=RSQ(AZ1,K1)", kV},
      {"=RSQ(K1,AZ1)", kV},
      {"=RSQ(AZ1,AZ2)", kV},
      {"=RSQ(AY1,2)", kDiv0},
      {"=RSQ(2,AY1)", kDiv0},
      {"=RSQ(AZ1,TRUE)", kV},
      {"=RSQ(AZ1:AZ2,{2;3})", kDiv0},
      {"=SLOPE(AZ1,2)", kV},
      {"=SLOPE(2,AZ1)", kV},
      {"=SLOPE(AZ1,K1)", kV},
      {"=SLOPE(K1,AZ1)", kV},
      {"=SLOPE(AZ1,AZ2)", kV},
      {"=SLOPE(AY1,2)", kDiv0},
      {"=SLOPE(2,AY1)", kDiv0},
      {"=SLOPE(AZ1,TRUE)", kV},
      {"=SLOPE(AZ1:AZ2,{2;3})", kDiv0},
      {"=INTERCEPT(AZ1,2)", kV},
      {"=INTERCEPT(2,AZ1)", kV},
      {"=INTERCEPT(AZ1,K1)", kV},
      {"=INTERCEPT(K1,AZ1)", kV},
      {"=INTERCEPT(AZ1,AZ2)", kV},
      {"=INTERCEPT(AY1,2)", kDiv0},
      {"=INTERCEPT(2,AY1)", kDiv0},
      {"=INTERCEPT(AZ1,TRUE)", kV},
      {"=INTERCEPT(AZ1:AZ2,{2;3})", kDiv0},
      {"=STEYX(AZ1,2)", kV},
      {"=STEYX(2,AZ1)", kV},
      {"=STEYX(AZ1,K1)", kV},
      {"=STEYX(K1,AZ1)", kV},
      {"=STEYX(AZ1,AZ2)", kV},
      {"=STEYX(AY1,2)", kDiv0},
      {"=STEYX(2,AY1)", kDiv0},
      {"=STEYX(AZ1,TRUE)", kV},
      {"=STEYX(AZ1:AZ2,{2;3})", kDiv0},
      {"=COVAR(AZ1,2)", kV},
      {"=COVAR(2,AZ1)", kV},
      {"=COVAR(AZ1,K1)", kV},
      {"=COVAR(K1,AZ1)", kV},
      {"=COVAR(AZ1,AZ2)", kV},
      {"=COVAR(AY1,2)", kDiv0},
      {"=COVAR(2,AY1)", kDiv0},
      {"=COVAR(AZ1,TRUE)", kV},
      {"=COVAR(AZ1:AZ2,{2;3})", kDiv0},
      {"=COVARIANCE.P(AZ1,2)", kV},
      {"=COVARIANCE.P(2,AZ1)", kV},
      {"=COVARIANCE.P(AZ1,K1)", kV},
      {"=COVARIANCE.P(K1,AZ1)", kV},
      {"=COVARIANCE.P(AZ1,AZ2)", kV},
      {"=COVARIANCE.P(AY1,2)", kDiv0},
      {"=COVARIANCE.P(2,AY1)", kDiv0},
      {"=COVARIANCE.P(AZ1,TRUE)", kV},
      {"=COVARIANCE.P(AZ1:AZ2,{2;3})", kDiv0},
      {"=COVARIANCE.S(AZ1,2)", kV},
      {"=COVARIANCE.S(2,AZ1)", kV},
      {"=COVARIANCE.S(AZ1,K1)", kV},
      {"=COVARIANCE.S(K1,AZ1)", kV},
      {"=COVARIANCE.S(AZ1,AZ2)", kV},
      {"=COVARIANCE.S(AY1,2)", kDiv0},
      {"=COVARIANCE.S(2,AY1)", kDiv0},
      {"=COVARIANCE.S(AZ1,TRUE)", kV},
      {"=COVARIANCE.S(AZ1:AZ2,{2;3})", kDiv0},
      {"=FORECAST(1,AZ1,2)", kV},
      {"=FORECAST(1,2,AZ1)", kV},
      {"=FORECAST(1,AZ1,K1)", kV},
      {"=FORECAST(1,K1,AZ1)", kV},
      {"=FORECAST(1,AZ1,AZ2)", kV},
      {"=FORECAST(1,AY1,2)", kDiv0},
      {"=FORECAST(1,2,AY1)", kDiv0},
      {"=FORECAST(1,AZ1,TRUE)", kV},
      {"=FORECAST(1,AZ1:AZ2,{2;3})", kDiv0},
      {"=SUMX2MY2(AZ1,2)", kV},
      {"=SUMX2MY2(2,AZ1)", kV},
      {"=SUMX2MY2(AZ1,K1)", kV},
      {"=SUMX2MY2(K1,AZ1)", kV},
      {"=SUMX2MY2(AZ1,AZ2)", kV},
      {"=SUMX2MY2(AY1,2)", kDiv0},
      {"=SUMX2MY2(2,AY1)", kDiv0},
      {"=SUMX2MY2(AZ1,TRUE)", kV},
      {"=SUMX2MY2(AZ1:AZ2,{2;3})", kDiv0},
      {"=SUMXMY2(AZ1,2)", kV},
      {"=SUMXMY2(2,AZ1)", kV},
      {"=SUMXMY2(AZ1,K1)", kV},
      {"=SUMXMY2(K1,AZ1)", kV},
      {"=SUMXMY2(AZ1,AZ2)", kV},
      {"=SUMXMY2(AY1,2)", kDiv0},
      {"=SUMXMY2(2,AY1)", kDiv0},
      {"=SUMXMY2(AZ1,TRUE)", kV},
      {"=SUMXMY2(AZ1:AZ2,{2;3})", kDiv0},
      {"=SUMX2PY2(AZ1,2)", kV},
      {"=SUMX2PY2(2,AZ1)", kV},
      {"=SUMX2PY2(AZ1,K1)", kV},
      {"=SUMX2PY2(K1,AZ1)", kV},
      {"=SUMX2PY2(AZ1,AZ2)", kV},
      {"=SUMX2PY2(AY1,2)", kDiv0},
      {"=SUMX2PY2(2,AY1)", kDiv0},
      {"=SUMX2PY2(AZ1,TRUE)", kV},
      {"=SUMX2PY2(AZ1:AZ2,{2;3})", kDiv0},
      {"=T.TEST(AZ1,2,2,1)", kV},
      {"=T.TEST(2,AZ1,2,1)", kV},
      {"=T.TEST(AZ1,K1,2,1)", kV},
      {"=T.TEST(K1,AZ1,2,1)", kV},
      {"=T.TEST(AZ1,AZ2,2,1)", kV},
      {"=T.TEST(AY1,2,2,1)", kDiv0},
      {"=T.TEST(2,AY1,2,1)", kDiv0},
      {"=T.TEST(AZ1,TRUE,2,1)", kV},
      {"=T.TEST(AZ1:AZ2,{2;3},2,1)", kDiv0},
      {"=CHISQ.TEST(AZ1,2)", kV},
      {"=CHISQ.TEST(2,AZ1)", kV},
      {"=CHISQ.TEST(AZ1,K1)", kV},
      {"=CHISQ.TEST(K1,AZ1)", kV},
      {"=CHISQ.TEST(AZ1,AZ2)", kV},
      {"=CHISQ.TEST(AY1,2)", kNa},
      {"=CHISQ.TEST(2,AY1)", kNa},
      {"=CHISQ.TEST(AZ1,TRUE)", kV},
      {"=CHISQ.TEST(AZ1:AZ2,{2;3})", kDiv0},
      {"=PROB(AZ1,2,1)", kV},
      {"=PROB(2,AZ1,1)", kV},
      {"=PROB(AZ1,K1,1)", kV},
      {"=PROB(K1,AZ1,1)", kV},
      {"=PROB(AZ1,AZ2,1)", kV},
      {"=PROB(AY1,2,1)", kDiv0},
      {"=PROB(2,AY1,1)", kDiv0},
      {"=PROB(AZ1,TRUE,1)", kV},
      {"=PROB(AZ1:AZ2,{2;3},1)", kDiv0},
      {"=CORREL(AZ1,J1:J3)", kV},
      {"=CORREL(J1:J3,AZ1)", kV},
      {"=CORREL(AZ1,M4)", kV},
      {"=CORREL(M4,AZ1)", kV},
      {"=CORREL(AZ1,P2)", kV},
      {"=CORREL(P2,AZ1)", kNa},
      {"=CORREL(AZ1,L1:L3)", kV},
      {"=CORREL(L1:L3,AZ1)", kV},
      {"=CORREL(AZ1,K1:K2)", kV},
      {"=CORREL(AZ1:AZ1,2)", kV},
      {"=CORREL(INDEX(AZ1:AZ2,1),2)", kV},
      {"=CORREL(TRUE,2)", kDiv0},
      {"=CORREL(2,TRUE)", kDiv0},
      {"=CORREL(\"a\",2)", kDiv0},
      {"=CORREL(2,\"a\")", kDiv0},
      {"=CORREL(\"3\",2)", kDiv0},
      {"=CORREL(BG1,2)", kDiv0},
      {"=CORREL(BG1,K1)", kDiv0},
      {"=CORREL(AY1,J1:J3)", kNa},
      {"=CORREL(AY1,AZ1)", kV},
      {"=CORREL(AZ1,AY1)", kV},
      {"=CORREL(AY1:AY2,K1:K2)", kDiv0},
      {"=SUMX2MY2(AZ1,J1:J3)", kV},
      {"=SUMX2MY2(J1:J3,AZ1)", kV},
      {"=SUMX2MY2(AZ1,M4)", kV},
      {"=SUMX2MY2(M4,AZ1)", kV},
      {"=SUMX2MY2(AZ1,P2)", kV},
      {"=SUMX2MY2(P2,AZ1)", kNa},
      {"=SUMX2MY2(AZ1,L1:L3)", kV},
      {"=SUMX2MY2(L1:L3,AZ1)", kV},
      {"=SUMX2MY2(AZ1,K1:K2)", kV},
      {"=SUMX2MY2(AZ1:AZ1,2)", kV},
      {"=SUMX2MY2(INDEX(AZ1:AZ2,1),2)", kV},
      {"=SUMX2MY2(TRUE,2)", kDiv0},
      {"=SUMX2MY2(2,TRUE)", kDiv0},
      {"=SUMX2MY2(\"a\",2)", kDiv0},
      {"=SUMX2MY2(2,\"a\")", kDiv0},
      {"=SUMX2MY2(\"3\",2)", kDiv0},
      {"=SUMX2MY2(BG1,2)", kDiv0},
      {"=SUMX2MY2(BG1,K1)", kDiv0},
      {"=SUMX2MY2(AY1,J1:J3)", kNa},
      {"=SUMX2MY2(AY1,AZ1)", kV},
      {"=SUMX2MY2(AZ1,AY1)", kV},
      {"=SUMX2MY2(AY1:AY2,K1:K2)", kDiv0},
  };
  ExpectErrors(cases);
}

// Each argument is resolved and, holding one element, read before the next is resolved, so a lone error ahead of a
// union answers. An error read from a cell, a GROUPBY sub-type or one received through a spill, comes back plain.
TEST(ArrayErrorOrder, PairedArgumentsResolveInTurnAndReturnHeldErrorsPlain) {
  const Case cases[] = {
      {"=CORREL(P2,(J1:J2,K1:K2))", kNa, 0},   {"=CORREL((J1:J2,K1:K2),P2)", kV, 0},
      {"=CORREL(J1:J3,(J1:J2,K1:K2))", kV, 0}, {"=CORREL(BK1:BK3,J1:J3)", kV, 0},
      {"=CORREL(J1:J3,BK1:BK3)", kV, 0},       {"=CORREL(BM1#,J1:J3)", kV, 0},
      {"=CHISQ.TEST(BK1:BK3,J1:J3)", kV, 0},
  };
  ExpectErrors(cases);
}

TEST(ArrayErrorOrder, PairedSumsOfSquaresPairLoneValuesAndLiterals) {
  const NumberCase cases[] = {
      {"=SUMX2PY2(R1:T1,J1:J3)", 35.0},   {"=SUMX2PY2(1,2)", 5.0},  {"=SUMX2PY2(J1,K1)", 5.0},
      {"=SUMX2PY2(1,K1)", 5.0},           {"=SUMX2PY2(3,3)", 18.0}, {"=CORREL({1;2;3},J1:J3)", 0.9819805060619659},
      {"=SUMX2MY2({1;2;3},J1:J3)", -7.0},
  };
  ExpectNumbers(cases);
}

// GROUPBY / PIVOTBY with a filter: a lone error in the values answers first,
// then a function argument that is no callable (sub-type 37), then the row
// agreement. A fields-vs-values row mismatch is sub-type 32 when the filter is
// absent or a lone value, and a plain #VALUE! when the filter is an array, as
// is any filter whose row count differs. The filter must be a column of
// Booleans (numbers read as such); text, an error entry or a filter keeping no
// row is a plain #VALUE!, and a lone TRUE keeps every row.
TEST(ArrayErrorOrder, GroupByFilterJoinsTheRowAgreement) {
  const Case cases[] = {
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,1,{FALSE;FALSE;FALSE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1,,,1,{FALSE;FALSE;FALSE})", kV, 37},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,1,{TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1,,,1,{TRUE;TRUE})", kV, 37},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,1,{TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,1,{TRUE;TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,1,{TRUE;#N/A;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1,,,1,{TRUE;#N/A;TRUE})", kV, 37},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,1,{TRUE;#N/A;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,M4,SUM,,,1,{TRUE;TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,1,P1:P3)", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,1,M4)", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{FALSE;FALSE;FALSE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1,,,,{FALSE;FALSE;FALSE})", kV, 37},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1,,,,{TRUE;TRUE})", kV, 37},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,{TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,{TRUE;TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;#N/A;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,1,,,,{TRUE;#N/A;TRUE})", kV, 37},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,{TRUE;#N/A;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,M4,SUM,,,,{TRUE;TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,P1:P3)", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,M4)", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,1,,1,{FALSE;FALSE;FALSE})", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,1,,,1,,1,{FALSE;FALSE;FALSE})", kV, 37},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,1,,1,{TRUE;TRUE})", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,1,,,1,,1,{TRUE;TRUE})", kV, 37},
      {"=PIVOTBY(J1:J3,J1:J3,K1:K2,SUM,,,1,,1,{TRUE;TRUE})", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,1,,1,{TRUE;#N/A;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,)", kV, 32},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,TRUE)", kV, 32},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,FALSE)", kV, 0},
      {"=GROUPBY(J1:J3,P2,SUM,,,,{TRUE;TRUE;TRUE})", kNa, 0},
      {"=GROUPBY(J1:J3,P2,SUM,,,,{TRUE;TRUE})", kNa, 0},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,{TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,{TRUE;TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE,TRUE,TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{\"a\";\"b\";\"c\"})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;TRUE})", kV, 0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;TRUE;TRUE;TRUE})", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,K1:K2,SUM,,,,,,)", kV, 32},
      {"=PIVOTBY(J1:J3,J1:J3,K1:K2,SUM,,,,,,{TRUE;TRUE})", kV, 0},
      {"=PIVOTBY(J1:J3,J1:J3,K1:K2,SUM,,,,,,{TRUE;TRUE;TRUE})", kV, 0},
  };
  ExpectErrors(cases);
}

TEST(ArrayErrorOrder, GroupByFilterKeepsRows) {
  const NumberCase cases[] = {
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,1,{TRUE;TRUE;TRUE})", 1.0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;TRUE;TRUE})", 1.0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,TRUE)", 1.0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{1;0;1})", 1.0},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;FALSE;TRUE})", 1.0},
      {"=INDEX(GROUPBY(J1:J3,J1:J3,SUM,,,,TRUE),2,1)", 2.0},
      {"=INDEX(GROUPBY(J1:J3,J1:J3,SUM,,,,{1;0;1}),2,1)", 4.0},
      {"=INDEX(GROUPBY(J1:J3,J1:J3,SUM,,,,{TRUE;FALSE;TRUE}),2,1)", 4.0},
  };
  ExpectNumbers(cases);
}

}  // namespace
}  // namespace formulon
