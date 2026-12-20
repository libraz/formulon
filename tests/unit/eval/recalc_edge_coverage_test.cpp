//
// One serial recalc after an edit equals the converged value when a formula
// reaches a cell through a shape whose extent is computed: a SUMIF /
// AVERAGEIF value range resized to the criteria range, a `:` endpoint that
// is a LET, a LAMBDA parameter or inline call, TRIMRANGE or `@`, and a LET
// name bound to a named LAMBDA. Z1 goes 1 -> 2 and D2 = Z1*10 is
// read only through the shape; `+Z1*0` puts the reader in D2's layer.

#include <string>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

struct Cell {
  std::uint32_t row;
  std::uint32_t col;
  const char* formula;
};

constexpr std::uint32_t kA = 0U;
constexpr std::uint32_t kC = 2U;
constexpr std::uint32_t kD = 3U;
constexpr std::uint32_t kZ = 25U;

// The kind of `v`, with the error code for an error, for a failure message.
std::string Describe(const Value& v) {
  std::string out = "kind " + std::to_string(static_cast<int>(v.kind()));
  if (v.is_error()) {
    out += " error " + std::to_string(static_cast<int>(v.as_error()));
  }
  return out;
}

// Builds C1:C2 = "x", D1 = 1, D2 = Z1*10 and the reader in A1 under `names`,
// recalculates fully at Z1 = 1, sets Z1 = 2 and runs one serial recalc.
Value SerialAfterEdit(const char* reader, std::vector<std::pair<const char*, const char*>> names = {}) {
  Workbook wb = Workbook::create();
  for (const auto& [name, body] : names) {
    EXPECT_TRUE(static_cast<bool>(wb.set_defined_name(name, body))) << name;
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(1.0))));
  const std::vector<Cell> setup = {
      {0U, kC, "=\"x\""}, {1U, kC, "=\"x\""}, {0U, kD, "=1"}, {1U, kD, "=Z1*10"}, {0U, kA, reader}};
  for (const Cell& c : setup) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, c.row, c.col, c.formula))) << c.formula;
  }
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  const Value before = wb.sheet(0).resolve_cell_value(0U, kA);
  EXPECT_TRUE(before.is_number()) << reader << " before the edit: " << Describe(before);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(2.0))));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  return wb.sheet(0).resolve_cell_value(0U, kA);
}

void ExpectNumber(const char* reader, double want, std::vector<std::pair<const char*, const char*>> names = {}) {
  const Value got = SerialAfterEdit(reader, std::move(names));
  ASSERT_TRUE(got.is_number()) << reader << ": " << Describe(got);
  EXPECT_EQ(got.as_number(), want) << reader;
}

TEST(RecalcEdgeCoverage, SumifValueRangeResizedToTheCriteria) {
  ExpectNumber("=SUMIF(C1:C2,\"x\",D1)", 21.0);
  ExpectNumber("=SUMIF(C1:C2,\"x\",D1)+Z1*0", 21.0);
  ExpectNumber("=LET(b,D1,SUMIF(C1:C2,\"x\",b))", 21.0);
  ExpectNumber("=SUMIF(C1:C2,\"x\",INDEX(D1:D1,1))", 21.0);
}

TEST(RecalcEdgeCoverage, AverageifValueRangeResizedToTheCriteria) {
  ExpectNumber("=AVERAGEIF(C1:C2,\"x\",D1)", 10.5);
  ExpectNumber("=AVERAGEIF(C1:C2,\"x\",D1)+Z1*0", 10.5);
}

TEST(RecalcEdgeCoverage, LetEndpoint) {
  ExpectNumber("=SUM(LET(r,D1,r):D3)", 21.0);
  ExpectNumber("=SUM(LET(r,D1,r):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, LambdaParameterEndpoint) {
  ExpectNumber("=LAMBDA(x,SUM(x:D3))(D1)", 21.0);
  ExpectNumber("=LAMBDA(x,SUM(x:D3))(D1)+Z1*0", 21.0);
  ExpectNumber("=LAMBDA(x,SUM(x:D3))(INDEX(D1:D1,1))+Z1*0", 21.0);
  ExpectNumber("=LET(f,LAMBDA(x,SUM(x:D3)),f(D1))+Z1*0", 21.0);
  ExpectNumber("=SumTo(D1,D3)+Z1*0", 21.0, {{"SumTo", "=LAMBDA(x,y,SUM(x:y))"}});
}

TEST(RecalcEdgeCoverage, LambdaCallEndpoint) {
  ExpectNumber("=SUM(LAMBDA(x,x)(D1):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, TrimrangeEndpoint) {
  ExpectNumber("=SUM(TRIMRANGE(D1:D1):D3)", 21.0);
  ExpectNumber("=SUM(TRIMRANGE(D1:D1):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, ImplicitIntersectionEndpoint) {
  ExpectNumber("=SUM((@D1:D1):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, ReferenceReturningEndpoints) {
  ExpectNumber("=SUM(D1:INDEX(D3:D4,1))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:CHOOSE(1,D3,D4))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:IF(TRUE,D3,D4))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:XLOOKUP(1,{1;2},D3:D4))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:TAKE(D3:D4,1))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:DROP(D3:D4,1))+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, LetNameBoundToANamedLambda) {
  const std::vector<std::pair<const char*, const char*>> names = {{"MyFn", "=LAMBDA(x,x+Sheet1!$D$2)"}};
  ExpectNumber("=LET(f,MyFn,f(1))", 21.0, names);
  ExpectNumber("=LET(f,MyFn,f(1))+Z1*0", 21.0, names);
  ExpectNumber("=LET(f,MyFn,g,f,g(1))+Z1*0", 21.0, names);
  ExpectNumber("=LET(f,MyFn,SUM(MAP({1},f)))+Z1*0", 21.0, names);
}

// A value range wider than the criteria range is read only in the criteria's
// shape, so a formula below that part is no circular reference.
TEST(RecalcEdgeCoverage, ResizedValueRangeAddsNoCycleBelowTheReadPart) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
  }
  for (std::uint32_t r = 0; r < 5U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 11U, 1U, "=SUMIF(A1:A10,\"x\",B1:B5)")));
  const auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  const Value got = wb.sheet(0).resolve_cell_value(11U, 1U);
  ASSERT_TRUE(got.is_number());
  EXPECT_EQ(got.as_number(), 5.0);
}

}  // namespace
}  // namespace formulon
