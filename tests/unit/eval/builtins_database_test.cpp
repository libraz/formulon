//
// End-to-end tests for the database-aggregation family: DSUM, DCOUNT,
// DCOUNTA, DAVERAGE, DMAX, DMIN, DPRODUCT, DSTDEV, DSTDEVP, DVAR, DVARP,
// DGET. These route through the lazy dispatch table in `tree_walker.cpp`
// because both the `database` and `criteria` arguments must be seen as
// two-dimensional RangeOp / Ref shapes (header row distinguishable from
// data rows) and because field lookup by header name requires inspecting
// the header row's string values.

#include <cmath>
#include <cstdint>
#include <limits>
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
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Evaluates `src` against `wb`/`current`. Each call resets the shared
// arenas so tests do not contaminate each other.
Value EvalIn(std::string_view src, const Workbook& wb, const Sheet& current) {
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
  const EvalContext ctx(wb, current, state);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// Builds a canonical 4-row × 3-column fruit-sales database in A1:C4 on
// sheet 0. Layout:
//   A1=Fruit     B1=Region    C1=Sales
//   A2=Apple     B2=East      C2=100
//   A3=Apple     B3=West      C3=200
//   A4=Pear      B4=East      C4=50
//   A5=Banana    B5=West      C5=300
Workbook MakeFruitWorkbook() {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::text("Fruit"));
  s.set_cell_value(0, 1, Value::text("Region"));
  s.set_cell_value(0, 2, Value::text("Sales"));
  s.set_cell_value(1, 0, Value::text("Apple"));
  s.set_cell_value(1, 1, Value::text("East"));
  s.set_cell_value(1, 2, Value::number(100.0));
  s.set_cell_value(2, 0, Value::text("Apple"));
  s.set_cell_value(2, 1, Value::text("West"));
  s.set_cell_value(2, 2, Value::number(200.0));
  s.set_cell_value(3, 0, Value::text("Pear"));
  s.set_cell_value(3, 1, Value::text("East"));
  s.set_cell_value(3, 2, Value::number(50.0));
  s.set_cell_value(4, 0, Value::text("Banana"));
  s.set_cell_value(4, 1, Value::text("West"));
  s.set_cell_value(4, 2, Value::number(300.0));
  return wb;
}

// Writes a single-criterion block at E1:E2 matching `Fruit == needle`.
// `needle` must point at storage whose lifetime exceeds the workbook —
// `Value::text` does not copy, so callers should pass a string literal
// or a string held in test-scope storage.
void SetSingleFruitCriterion(Workbook& wb, const char* needle) {
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text(needle));
}

// ---------------------------------------------------------------------------
// DSUM
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DSumSimpleHeaderMatch) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 300.0);
}

TEST(BuiltinsDatabase, DSumFieldHeaderHalfwidthKanaFollowsHostFolding) {
  struct ProfileCase {
    ExcelProfile profile;
    bool folds_halfwidth_kana;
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
    auto& sheet = wb.sheet(0);
    sheet.set_cell_value(0, 0, Value::text("フルーツ"));
    sheet.set_cell_value(0, 1, Value::text("ウリアゲ"));
    sheet.set_cell_value(1, 0, Value::text("アップル"));
    sheet.set_cell_value(1, 1, Value::number(100.0));
    sheet.set_cell_value(2, 0, Value::text("アップル"));
    sheet.set_cell_value(2, 1, Value::number(200.0));
    sheet.set_cell_value(0, 3, Value::text("フルーツ"));
    sheet.set_cell_value(1, 3, Value::text("アップル"));

    const Value v = EvalIn("=DSUM(A1:B3, \"ｳﾘｱｹﾞ\", D1:D2)", wb, wb.sheet(0));
    if (test_case.folds_halfwidth_kana) {
      ASSERT_TRUE(v.is_number());
      EXPECT_EQ(v.as_number(), 300.0);
    } else {
      ASSERT_TRUE(v.is_error());
      EXPECT_EQ(v.as_error(), ErrorCode::Value);
    }
  }
}

TEST(BuiltinsDatabase, DSumCriteriaHeaderHalfwidthKanaUsesLocaleRule) {
  struct ProfileCase {
    ExcelProfile profile;
    double expected;
  };
  const ProfileCase cases[] = {
      {mac_365_ja_jp_profile(), 0.0},
      {mac_365_en_us_profile(), 300.0},
      {win_365_ja_jp_profile(), 0.0},
      {win_365_en_us_profile(), 0.0},
  };

  for (const ProfileCase& test_case : cases) {
    SCOPED_TRACE(excel_profile_id(test_case.profile));
    Workbook wb = Workbook::create();
    wb.set_excel_profile(test_case.profile);
    auto& sheet = wb.sheet(0);
    sheet.set_cell_value(0, 0, Value::text("フルーツ"));
    sheet.set_cell_value(0, 1, Value::text("売上"));
    sheet.set_cell_value(1, 0, Value::text("アップル"));
    sheet.set_cell_value(1, 1, Value::number(100.0));
    sheet.set_cell_value(2, 0, Value::text("アップル"));
    sheet.set_cell_value(2, 1, Value::number(200.0));
    sheet.set_cell_value(0, 3, Value::text("ﾌﾙｰﾂ"));
    sheet.set_cell_value(1, 3, Value::text("アップル"));

    const Value v = EvalIn("=DSUM(A1:B3, \"売上\", D1:D2)", wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number());
    EXPECT_EQ(v.as_number(), test_case.expected);
  }
}

TEST(BuiltinsDatabase, DSumNumericFieldSelector) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  // Field 3 == "Sales"
  const Value v = EvalIn("=DSUM(A1:C5, 3, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 300.0);
}

TEST(BuiltinsDatabase, DSumFieldHeaderCaseInsensitive) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, \"sAlEs\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 300.0);
}

TEST(BuiltinsDatabase, DSumEmptyMatchReturnsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");  // nothing matches
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DSumAllBlankCriterionRowMatchesEveryRecord) {
  Workbook wb = MakeFruitWorkbook();
  auto& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 4, Value::text("Fruit"));
  sheet.set_cell_value(1, 4, Value::blank());

  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 650.0);
}

TEST(BuiltinsDatabase, HeaderOnlyDatabaseReturnsValueError) {
  // A database range that contains only the header row (no data rows)
  // surfaces `#VALUE!` — Mac Excel 365 treats the record-less range as
  // malformed rather than as "0 matches". The check short-circuits before
  // field / criteria resolution, so every D-function behaves the same way.
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  for (const char* fn : {"DSUM", "DMIN", "DMAX", "DAVERAGE", "DPRODUCT"}) {
    const std::string src = std::string("=") + fn + "(A1:C1, \"Sales\", E1:E2)";
    const Value v = EvalIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << "function: " << fn;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << "function: " << fn;
  }
}

TEST(BuiltinsDatabase, AWholeColumnWithHeadersAloneHasNoRecords) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("k"));
  sheet.set_cell_value(0, 1, Value::text("v"));
  sheet.set_cell_value(0, 3, Value::text("k"));
  sheet.set_cell_value(1, 3, Value::text("<>x"));
  for (const char* src : {"=DSUM(A:B,2,D1:D2)", "=DSUM(A1:B1048576,2,D1:D2)"}) {
    const Value v = EvalIn(src, wb, sheet);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.0) << src;
  }
  // A criterion formula has no record to move to.
  sheet.set_cell_value(0, 3, Value::blank());
  sheet.set_cell_formula(1, 3, "=B2>1");
  const Value v = EvalIn("=DSUM(A:B,2,D1:D2)", wb, sheet);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DSumFieldOutOfRangeReturnsValueError) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, 4, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DSumFieldNotFoundReturnsValueError) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, \"Nonexistent\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DSumBoolFieldCoercesToOneAndZero) {
  // Mac Excel coerces a Bool field selector to its numeric counterpart
  // (TRUE -> 1, FALSE -> 0) just like CHOOSE / INDEX / DCOUNT. Field 1 is
  // the "Fruit" column whose data cells are all Text — DSUM of a text-only
  // column is 0, not #VALUE!. FALSE selects field 0 which doesn't exist
  // (1-based indexing) so #VALUE! is returned.
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v_true = EvalIn("=DSUM(A1:C5, TRUE, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v_true.is_number()) << "TRUE should coerce to field 1 (Fruit)";
  EXPECT_EQ(v_true.as_number(), 0.0);

  const Value v_false = EvalIn("=DSUM(A1:C5, FALSE, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v_false.is_error());
  EXPECT_EQ(v_false.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DSumComparatorCriterion) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("Sales"));
  s.set_cell_value(1, 4, Value::text(">=100"));
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 600.0);
}

TEST(BuiltinsDatabase, DSumWildcardCriterion) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("App*"));
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 300.0);
}

TEST(BuiltinsDatabase, DSumMultiColumnAndCriterion) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(0, 5, Value::text("Region"));
  s.set_cell_value(1, 4, Value::text("Apple"));
  s.set_cell_value(1, 5, Value::text("East"));
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:F2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 100.0);
}

TEST(BuiltinsDatabase, DSumMultiRowOrCriterion) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("Apple"));
  s.set_cell_value(2, 4, Value::text("Pear"));
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 350.0);
}

TEST(BuiltinsDatabase, DSumCriteriaHeaderOnlyReturnsValueError) {
  // Mac Excel 365 (16.108.1, ja-JP) rejects a criteria block with only a
  // header row (no criterion rows beneath it) by surfacing #VALUE!. The
  // shape is malformed: the contract requires at least one criterion row.
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("Fruit"));
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, ErrorInAMatchedRecordPropagates) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  // An error cell in the Sales column of a matched record.
  s.set_cell_value(2, 2, Value::error(ErrorCode::Div0));
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
  // DCOUNT skips it as COUNT does.
  const Value count = EvalIn("=DCOUNT(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 1.0);
}

TEST(BuiltinsDatabase, ErrorInAnUnmatchedRecordIsIgnored) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(2, 2, Value::error(ErrorCode::Div0));
  SetSingleFruitCriterion(wb, "Pear");
  const Value v = EvalIn("=DMAX(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
}

TEST(BuiltinsDatabase, DSumNonNumericCellsSilentlySkipped) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  // Make one Sales cell text that cannot parse to a number.
  s.set_cell_value(2, 2, Value::text("not a number"));
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 100.0);
}

// ---------------------------------------------------------------------------
// DCOUNT / DCOUNTA
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DCountCountsNumericOnly) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  // Replace one Sales with text; it should NOT be counted by DCOUNT.
  s.set_cell_value(4, 2, Value::text("tbd"));
  // Wildcard "*" matches every non-blank Fruit -> every data row.
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("*"));
  const Value v = EvalIn("=DCOUNT(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsDatabase, DCountEmptyMatchIsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DCOUNT(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DCountSkipsBoolFieldCells) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  // Replace one Sales with a Bool; DCOUNT skips non-Number cells in the
  // field column (matches SUM / COUNT's range-argument rule and IronCalc
  // oracle `DCOUNT_DCOUNTA B54`).
  s.set_cell_value(1, 2, Value::boolean(true));
  // Wildcard "*" criterion matches every non-blank Fruit -> every record.
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("*"));
  const Value v = EvalIn("=DCOUNT(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsDatabase, DCountAIncludesTextAndBool) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(1, 2, Value::text("pending"));
  s.set_cell_value(2, 2, Value::boolean(true));
  // Wildcard "*" criterion matches every non-blank Fruit -> every record.
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("*"));
  const Value v = EvalIn("=DCOUNTA(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  // All four data rows have a non-blank Sales cell.
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsDatabase, DCountACountsErrorCells) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(2, 2, Value::error(ErrorCode::NA));
  // Wildcard "*" criterion matches every non-blank Fruit -> every record.
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("*"));
  const Value v = EvalIn("=DCOUNTA(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsDatabase, DCountASkipsBlank) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(3, 2, Value::blank());
  // Wildcard "*" criterion matches every non-blank Fruit -> every record.
  s.set_cell_value(0, 4, Value::text("Fruit"));
  s.set_cell_value(1, 4, Value::text("*"));
  const Value v = EvalIn("=DCOUNTA(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// ---------------------------------------------------------------------------
// DAVERAGE
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DAverageHappyPath) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DAVERAGE(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 150.0);
}

// Database `v` in A1:A3 with criteria `v` / `<>x` in F1:F2, so every record matches.
Workbook MakeNumberColumnWorkbook(double a2, double a3) {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::text("v"));
  s.set_cell_value(1, 0, Value::number(a2));
  s.set_cell_value(2, 0, Value::number(a3));
  s.set_cell_value(0, 5, Value::text("v"));
  s.set_cell_value(1, 5, Value::text("<>x"));
  return wb;
}

constexpr double kSubnormal = 5e-309;

TEST(BuiltinsDatabase, DAverageKeepsSumResidue) {
  // Unlike AVERAGE, the sum is not snapped: 1 + (-0.99999999999999911) leaves 8.88e-16.
  Workbook wb = MakeNumberColumnWorkbook(1.0, -0.99999999999999911);
  const Value v = EvalIn("=DAVERAGE(A1:A3,1,F1:F2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), (1.0 + -0.99999999999999911) / 2.0);
}

TEST(BuiltinsDatabase, DAverageFlushesSubnormalQuotient) {
  Workbook wb = MakeNumberColumnWorkbook(kSubnormal, kSubnormal);
  const Value v = EvalIn("=DAVERAGE(A1:A3,1,F1:F2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DProductFlushesSubnormalStep) {
  Workbook wb = MakeNumberColumnWorkbook(kSubnormal, 1.0);
  const Value v = EvalIn("=DPRODUCT(A1:A3,1,F1:F2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DProductFlushesSubnormalProduct) {
  Workbook wb = MakeNumberColumnWorkbook(1E-160, 1E-150);
  const Value v = EvalIn("=DPRODUCT(A1:A3,1,F1:F2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DAverageEmptyMatchIsDiv0) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DAVERAGE(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// DMAX / DMIN
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DMaxHappyPath) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DMAX(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 200.0);
}

TEST(BuiltinsDatabase, DMaxEmptyMatchIsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DMAX(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DMinHappyPath) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DMIN(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 100.0);
}

TEST(BuiltinsDatabase, DMinEmptyMatchIsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DMIN(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// DPRODUCT
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DProductHappyPath) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DPRODUCT(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 100.0 * 200.0);
}

TEST(BuiltinsDatabase, DProductEmptyMatchIsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DPRODUCT(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// DSTDEV / DSTDEVP / DVAR / DVARP
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DStdevOneMatchIsDiv0) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Pear");  // exactly one match
  const Value v = EvalIn("=DSTDEV(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsDatabase, DStdevTwoMatches) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");  // 100 and 200
  const Value v = EvalIn("=DSTDEV(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  // Sample SD of {100, 200} with divisor n-1=1: sqrt((50^2 + 50^2)/1) = sqrt(5000).
  EXPECT_NEAR(v.as_number(), std::sqrt(5000.0), 1e-9);
}

TEST(BuiltinsDatabase, DStdevPOneMatchIsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Pear");  // exactly one match
  const Value v = EvalIn("=DSTDEVP(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DStdevPEmptyMatchIsDiv0) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DSTDEVP(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsDatabase, DVarOneMatchIsDiv0) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Pear");
  const Value v = EvalIn("=DVAR(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsDatabase, DVarTwoMatches) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DVAR(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  // Sample variance of {100, 200}: ((100-150)^2 + (200-150)^2)/(2-1) = 5000.
  EXPECT_NEAR(v.as_number(), 5000.0, 1e-9);
}

TEST(BuiltinsDatabase, DVarPOneMatchIsZero) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Pear");
  const Value v = EvalIn("=DVARP(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, DVarPTwoMatches) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DVARP(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  // Population variance of {100, 200}: ((100-150)^2 + (200-150)^2)/2 = 2500.
  EXPECT_NEAR(v.as_number(), 2500.0, 1e-9);
}

// ---------------------------------------------------------------------------
// DGET
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DGetExactlyOneMatch) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Pear");
  const Value v = EvalIn("=DGET(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 50.0);
}

TEST(BuiltinsDatabase, DGetZeroMatchesIsValueError) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Mango");
  const Value v = EvalIn("=DGET(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DGetMultipleMatchesIsNumError) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");  // two matches
  const Value v = EvalIn("=DGET(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsDatabase, DGetLeavesOutMatchingRecordsWithABlankField) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("k"));
  sheet.set_cell_value(0, 1, Value::text("v"));
  sheet.set_cell_value(1, 0, Value::text("a"));
  sheet.set_cell_value(1, 1, Value::number(5.0));
  sheet.set_cell_value(0, 3, Value::text("k"));
  for (const Value& criterion : {Value::text("<>x"), Value::blank()}) {
    sheet.set_cell_value(1, 3, criterion);
    for (const char* src : {"=DGET(A1:B5,2,D1:D2)", "=DGET(A:B,2,D1:D2)", "=DGET(A1:B1048576,2,D1:D2)"}) {
      const Value v = EvalIn(src, wb, sheet);
      ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
      EXPECT_EQ(v.as_number(), 5.0) << src;
    }
  }
  sheet.set_cell_value(3, 1, Value::number(6.0));
  const Value v = EvalIn("=DGET(A1:B5,2,D1:D2)", wb, sheet);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
  // Without a filled field among the matches there is no match.
  sheet.set_cell_value(1, 1, Value::blank());
  sheet.set_cell_value(3, 1, Value::blank());
  for (const char* criterion : {"a", "<>x"}) {
    sheet.set_cell_value(1, 3, Value::text(criterion));
    const Value none = EvalIn("=DGET(A1:B5,2,D1:D2)", wb, sheet);
    ASSERT_TRUE(none.is_error()) << criterion << " " << none.debug_to_string();
    EXPECT_EQ(none.as_error(), ErrorCode::Value) << criterion;
  }
}

TEST(BuiltinsDatabase, DGetReturnsTextValue) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Pear");
  // Ask for the "Region" column of the matching row.
  const Value v = EvalIn("=DGET(A1:C5, \"Region\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "East");
}

// ---------------------------------------------------------------------------
// Argument-shape errors
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, DatabaseLiteralArgReturnsValue) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, CriteriaLiteralArgReturnsValue) {
  Workbook wb = MakeFruitWorkbook();
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, ArityWrongReturnsValue) {
  Workbook wb = MakeFruitWorkbook();
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  // Pratt parser rejects arity-2 DSUM at call time through lazy dispatch
  // returning #VALUE!.
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Criterion header not present in database header row
// ---------------------------------------------------------------------------

TEST(BuiltinsDatabase, CriterionHeaderNotFoundDisjunctFails) {
  Workbook wb = MakeFruitWorkbook();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 4, Value::text("NotAColumn"));
  s.set_cell_value(1, 4, Value::text("anything"));
  // The criterion's header does not match any database header, and its
  // cell is non-blank -> disjunct unsatisfiable -> zero matches.
  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsDatabase, UnknownNonblankCriterionRowDoesNotHideLaterOrRows) {
  Workbook wb = MakeFruitWorkbook();
  auto& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 4, Value::text("Fruit"));
  sheet.set_cell_value(0, 5, Value::text("NotAColumn"));
  sheet.set_cell_value(0, 6, Value::text("Region"));
  // The first OR row is impossible because its nonblank criterion refers
  // to a missing database header. The second row is still evaluated and
  // matches the East records (Apple 100 + Pear 50).
  sheet.set_cell_value(1, 4, Value::text("Apple"));
  sheet.set_cell_value(1, 5, Value::text("x"));
  sheet.set_cell_value(2, 6, Value::text("East"));

  const Value v = EvalIn("=DSUM(A1:C5, \"Sales\", E1:G3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 150.0);
}

TEST(BuiltinsDatabase, DuplicateCriterionHeaderUsesFirstDatabaseColumn) {
  Workbook wb = Workbook::create();
  auto& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("Tag"));
  sheet.set_cell_value(0, 1, Value::text("Tag"));
  sheet.set_cell_value(0, 2, Value::text("Sales"));
  sheet.set_cell_value(1, 0, Value::text("Alpha"));
  sheet.set_cell_value(1, 1, Value::text("Beta"));
  sheet.set_cell_value(1, 2, Value::number(10.0));
  sheet.set_cell_value(2, 0, Value::text("Beta"));
  sheet.set_cell_value(2, 1, Value::text("Alpha"));
  sheet.set_cell_value(2, 2, Value::number(20.0));
  sheet.set_cell_value(0, 4, Value::text("Tag"));
  sheet.set_cell_value(1, 4, Value::text("Alpha"));

  // Both database columns share the same label. Excel resolves the
  // criteria header to the first matching column, whose Alpha row is 10.
  const Value v = EvalIn("=DSUM(A1:C3, \"Sales\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsDatabase, NumericFieldSelectorRejectsHugeAndNonFiniteValues) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  auto& sheet = wb.sheet(0);
  const double invalid_selectors[] = {std::numeric_limits<double>::max(), -std::numeric_limits<double>::max(),
                                      std::numeric_limits<double>::infinity(), -std::numeric_limits<double>::infinity(),
                                      std::numeric_limits<double>::quiet_NaN()};

  for (const double selector : invalid_selectors) {
    SCOPED_TRACE(selector);
    sheet.set_cell_value(0, 5, Value::number(selector));
    const Value v = EvalIn("=DSUM(A1:C5, F1, E1:E2)", wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), ErrorCode::Value);
  }
}

TEST(BuiltinsDatabase, NumericFieldSelectorPreservesNearIntegerSnapping) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  auto& sheet = wb.sheet(0);

  // A value just below 1 snaps to the first database column.
  sheet.set_cell_value(0, 5, Value::number(0.9999999));
  const Value first_column = EvalIn("=DCOUNTA(A1:C5, F1, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(first_column.is_number());
  EXPECT_EQ(first_column.as_number(), 2.0);

  // Just below 3 snaps upward to the Sales column. A value outside the
  // snap tolerance truncates to column 2, which contains only text.
  sheet.set_cell_value(0, 5, Value::number(2.9999999));
  const Value snapped = EvalIn("=DSUM(A1:C5, F1, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(snapped.is_number());
  EXPECT_EQ(snapped.as_number(), 300.0);

  sheet.set_cell_value(0, 5, Value::number(2.999999));
  const Value unsnapped = EvalIn("=DSUM(A1:C5, F1, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(unsnapped.is_number());
  EXPECT_EQ(unsnapped.as_number(), 0.0);
}

TEST(BuiltinsDatabase, NumericFieldSelectorAllowsFractionalLastColumn) {
  Workbook wb = Workbook::create();
  auto& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("Tag"));
  sheet.set_cell_value(0, 1, Value::text("Sales"));
  sheet.set_cell_value(1, 0, Value::text("Alpha"));
  sheet.set_cell_value(1, 1, Value::number(10.0));
  sheet.set_cell_value(2, 0, Value::text("Beta"));
  sheet.set_cell_value(2, 1, Value::number(20.0));
  sheet.set_cell_value(0, 3, Value::text("Tag"));
  sheet.set_cell_value(1, 3, Value::text("Alpha"));
  sheet.set_cell_value(0, 5, Value::number(2.9));

  const Value v = EvalIn("=DSUM(A1:B3, F1, D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

// ---------------------------------------------------------------------------
// Field evaluation error propagation
// ---------------------------------------------------------------------------

// Mac Excel 365: an error computed in the field argument propagates, while
// one read from a cell is #VALUE!.
TEST(BuiltinsDatabase, ComputedFieldErrorPropagates) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value div0 = EvalIn("=DSUM(A1:C5, 1/0, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(div0.is_error());
  EXPECT_EQ(div0.as_error(), ErrorCode::Div0);
  const Value na = EvalIn("=DSUM(A1:C5, NA(), E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(na.is_error());
  EXPECT_EQ(na.as_error(), ErrorCode::NA);
}

TEST(BuiltinsDatabase, FieldErrorCellIsValue) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  wb.sheet(0).set_cell_value(0, 6, Value::error(ErrorCode::Div0));
  const Value v = EvalIn("=DSUM(A1:C5, G1, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// A multi-cell reference returned by a call is #VALUE! like a typed one; a
// one-cell one reads its cell.
TEST(BuiltinsDatabase, FieldReferenceFromACall) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  wb.sheet(0).set_cell_value(0, 6, Value::number(3.0));
  wb.sheet(0).set_cell_value(0, 7, Value::number(3.0));
  const Value multi = EvalIn("=DSUM(A1:C5, INDIRECT(\"G1:H1\"), E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(multi.is_error()) << multi.debug_to_string();
  EXPECT_EQ(multi.as_error(), ErrorCode::Value);
  const Value one = EvalIn("=DSUM(A1:C5, INDIRECT(\"G1\"), E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(one.is_number()) << one.debug_to_string();
  EXPECT_EQ(one.as_number(), 300.0);
}

TEST(BuiltinsDatabase, ArrayFieldLiftsTheCall) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  const Value v = EvalIn("=DSUM(A1:C5, {3,1}, E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_cols(), 2U);
  EXPECT_TRUE(v.as_array_cells()[0].is_number());
  ASSERT_TRUE(v.as_array_cells()[1].is_number());
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// Field-arg shape rejection (multi-cell RangeOp)
//
// Mac Excel 365 surfaces `#VALUE!` when the `field` argument is a multi-
// cell range (e.g. `$E$1:$F$1`), rather than projecting it through dynamic-
// array spill semantics to the top-left cell. These guards live in
// `resolve_common`; the regression they protect against came from the
// `RangeOp` evaluator now returning a spill anchor instead of `#VALUE!`.
//
// The shared layout for these tests:
//   A1 = "Fruit"  B1 = "Region"  C1 = "Sales"  D1 = "Qty"  E1 = "Year"
//   A2 = "Apple"  B2 = "East"    C2 = 100      D2 = 5      E2 = 2024
//   ... (4 data rows)
//   A14 = "Fruit"
//   A15 = "Apple"
// This puts the criterion block at A14:A15 and lets `$E$1:$F$1` denote
// the multi-cell field range used in the oracle case.
Workbook MakeFruitWorkbookWide() {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::text("Fruit"));
  s.set_cell_value(0, 1, Value::text("Region"));
  s.set_cell_value(0, 2, Value::text("Sales"));
  s.set_cell_value(0, 3, Value::text("Qty"));
  s.set_cell_value(0, 4, Value::text("Year"));
  s.set_cell_value(1, 0, Value::text("Apple"));
  s.set_cell_value(1, 1, Value::text("East"));
  s.set_cell_value(1, 2, Value::number(100.0));
  s.set_cell_value(1, 3, Value::number(5.0));
  s.set_cell_value(1, 4, Value::number(2024.0));
  s.set_cell_value(2, 0, Value::text("Apple"));
  s.set_cell_value(2, 1, Value::text("West"));
  s.set_cell_value(2, 2, Value::number(200.0));
  s.set_cell_value(2, 3, Value::number(8.0));
  s.set_cell_value(2, 4, Value::number(2024.0));
  s.set_cell_value(3, 0, Value::text("Pear"));
  s.set_cell_value(3, 1, Value::text("East"));
  s.set_cell_value(3, 2, Value::number(50.0));
  s.set_cell_value(3, 3, Value::number(3.0));
  s.set_cell_value(3, 4, Value::number(2023.0));
  s.set_cell_value(4, 0, Value::text("Banana"));
  s.set_cell_value(4, 1, Value::text("West"));
  s.set_cell_value(4, 2, Value::number(300.0));
  s.set_cell_value(4, 3, Value::number(10.0));
  s.set_cell_value(4, 4, Value::number(2025.0));
  // Criterion block at A14:A15 (Fruit == Apple).
  s.set_cell_value(13, 0, Value::text("Fruit"));
  s.set_cell_value(14, 0, Value::text("Apple"));
  return wb;
}

TEST(BuiltinsDatabase, DCountFieldMultiCellRangeRejectsWithValue) {
  Workbook wb = MakeFruitWorkbookWide();
  // `$E$1:$F$1` spans two cells horizontally — Mac rejects with #VALUE!.
  const Value v = EvalIn("=DCOUNT(A1:E11, $E$1:$F$1, A14:A15)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DGetFieldMultiCellRangeRejectsWithValue) {
  Workbook wb = MakeFruitWorkbookWide();
  const Value v = EvalIn("=DGET(A1:F11, $E$1:$F$1, A14:A15)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DSumFieldMultiCellRangeRejectsWithValue) {
  Workbook wb = MakeFruitWorkbookWide();
  const Value v = EvalIn("=DSUM(A1:F11, $E$1:$F$1, A14:A15)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDatabase, DCountFieldSingleCellRangeWorksAsScalarRef) {
  Workbook wb = MakeFruitWorkbookWide();
  // 1x1 RangeOp `$E$1:$E$1` must pass through as the scalar header "Year".
  // Two Apple rows; both have numeric Year values -> count is 2.
  const Value v = EvalIn("=DCOUNT(A1:E11, $E$1:$E$1, A14:A15)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsDatabase, DCountFieldSingleScalarWorksAsScalarRef) {
  Workbook wb = MakeFruitWorkbookWide();
  // Plain Ref `$E$1` (no RangeOp) — canonical case, regression guard.
  const Value v = EvalIn("=DCOUNT(A1:E11, $E$1, A14:A15)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 2.0);
}

// ---------------------------------------------------------------------------
// Excel's documented "begins-with" semantics for plain text criteria
//
// Per Microsoft Support "Examples of criteria":
//   - "Sm" finds rows that begin with "Sm" such as "Smith" and "Smithfield".
//   - "Davolio" finds rows that contain "Davolio", "DAVOLIO", "davolio".
// Formulon's D-functions therefore interpret a plain-text criterion as a
// case-insensitive prefix match. An explicit "=Sm" opts out and requests
// exact equality (Excel strips the "="). Wildcards / comparators / numeric
// criteria keep their existing semantics.
//
// Shared layout (sheet 0):
//   A1=Tag    B1=Sales
//   A2=b      B2=10
//   A3=B      B3=20
//   A4=BB     B4=30
//   A5=balpha B5=40
//   A6=cherry B6=50
//   D1=Tag   (criterion header reused for every test)
//   D2=<per-test criterion cell>
Workbook MakeBeginsWithWorkbook() {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::text("Tag"));
  s.set_cell_value(0, 1, Value::text("Sales"));
  s.set_cell_value(1, 0, Value::text("b"));
  s.set_cell_value(1, 1, Value::number(10.0));
  s.set_cell_value(2, 0, Value::text("B"));
  s.set_cell_value(2, 1, Value::number(20.0));
  s.set_cell_value(3, 0, Value::text("BB"));
  s.set_cell_value(3, 1, Value::number(30.0));
  s.set_cell_value(4, 0, Value::text("balpha"));
  s.set_cell_value(4, 1, Value::number(40.0));
  s.set_cell_value(5, 0, Value::text("cherry"));
  s.set_cell_value(5, 1, Value::number(50.0));
  s.set_cell_value(0, 3, Value::text("Tag"));
  return wb;
}

TEST(BuiltinsDatabase, DCountPlainTextIsPrefixMatch) {
  Workbook wb = MakeBeginsWithWorkbook();
  wb.sheet(0).set_cell_value(1, 3, Value::text("b"));
  // Prefix "b" matches b, B, BB, balpha (case-insensitive): 4 rows.
  const Value v = EvalIn("=DCOUNT(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsDatabase, DSumPlainTextIsPrefixMatch) {
  Workbook wb = MakeBeginsWithWorkbook();
  wb.sheet(0).set_cell_value(1, 3, Value::text("b"));
  // 10 + 20 + 30 + 40 = 100 over the four prefix-matching rows.
  const Value v = EvalIn("=DSUM(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 100.0);
}

TEST(BuiltinsDatabase, DMinPlainTextIsPrefixMatch) {
  Workbook wb = MakeBeginsWithWorkbook();
  wb.sheet(0).set_cell_value(1, 3, Value::text("b"));
  const Value v = EvalIn("=DMIN(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsDatabase, DMaxPlainTextIsPrefixMatch) {
  Workbook wb = MakeBeginsWithWorkbook();
  wb.sheet(0).set_cell_value(1, 3, Value::text("b"));
  const Value v = EvalIn("=DMAX(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 40.0);
}

TEST(BuiltinsDatabase, DSumExplicitEqualsIsExactMatch) {
  Workbook wb = MakeBeginsWithWorkbook();
  // `="b"` escapes to exact equality (case-insensitive): matches "b" and
  // "B" only (10 + 20 = 30), not "BB" or "balpha".
  wb.sheet(0).set_cell_value(1, 3, Value::text("=b"));
  const Value v = EvalIn("=DSUM(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(BuiltinsDatabase, DSumWildcardIsUnchanged) {
  Workbook wb = MakeBeginsWithWorkbook();
  // "B*" is a wildcard pattern: same four prefix-matching rows as plain "b".
  wb.sheet(0).set_cell_value(1, 3, Value::text("B*"));
  const Value v = EvalIn("=DSUM(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 100.0);
}

TEST(BuiltinsDatabase, DSumLongerPrefixDoesNotMatchShorterCells) {
  Workbook wb = MakeBeginsWithWorkbook();
  // Prefix "ba" matches only "balpha" (cells "b" and "B" are shorter than
  // the prefix and cannot begin with "ba").
  wb.sheet(0).set_cell_value(1, 3, Value::text("ba"));
  const Value v = EvalIn("=DSUM(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 40.0);
}

TEST(BuiltinsDatabase, DSumNotEqualComparatorIsExact) {
  Workbook wb = MakeBeginsWithWorkbook();
  // `<>b` is a NotEq comparator — NOT a prefix test. Only "cherry" is
  // textually unequal to "b"; the other four ("b", "B", "BB", "balpha")
  // are compared exactly, and "b" / "B" are case-insensitively equal to
  // "b" so they fail the predicate. "BB" and "balpha" are unequal though,
  // so they pass.
  //   cherry (50) + BB (30) + balpha (40) = 120.
  wb.sheet(0).set_cell_value(1, 3, Value::text("<>b"));
  const Value v = EvalIn("=DSUM(A1:B6, \"Sales\", D1:D2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "got error code " << static_cast<int>(v.as_error());
  EXPECT_EQ(v.as_number(), 120.0);
}

TEST(BuiltinsDatabase, HeadersMatchWithoutCaseBeyondAscii) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  wb.sheet(0).set_cell_value(0, 0, Value::text("Vari\xC3\xA9t\xC3\xA9"));  // Variété
  wb.sheet(0).set_cell_value(0, 2, Value::text("Qt\xC3\xA9"));             // Qté
  wb.sheet(0).set_cell_value(0, 4, Value::text("VARI\xC3\x89T\xC3\x89"));  // VARIÉTÉ
  const Value v = EvalIn("=DSUM(A1:C5, \"QT\xC3\x89\", E1:E2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 300.0);
}

TEST(BuiltinsDatabase, AnOmittedFieldCountsTheMatchingRecords) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  for (const char* src : {"=DCOUNT(A1:C5,,E1:E2)", "=DCOUNTA(A1:C5,,E1:E2)"}) {
    const Value v = EvalIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << src;
    EXPECT_EQ(v.as_number(), 2.0) << src;
  }
  for (const char* src : {"=DSUM(A1:C5,,E1:E2)", "=DCOUNT(A1:C5,H9,E1:E2)"}) {
    const Value v = EvalIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

TEST(BuiltinsDatabase, AnOmittedFieldCountsRecordsToTheLastUsedRow) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_sheet("Sheet2"));
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("k"));
  sheet.set_cell_value(0, 1, Value::text("v"));
  sheet.set_cell_value(1, 0, Value::text("a"));
  sheet.set_cell_value(1, 1, Value::number(5.0));
  sheet.set_cell_value(0, 3, Value::text("k"));
  const auto count = [&](const char* src, const Sheet& home) {
    const Value v = EvalIn(src, wb, home);
    EXPECT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    return v.is_number() ? v.as_number() : -1.0;
  };
  EXPECT_EQ(count("=DCOUNT(Sheet1!A1:B5,,Sheet1!D1:D2)", wb.sheet(1)), 1.0);
  sheet.set_cell_formula(40, 7, "=1");
  EXPECT_EQ(count("=DCOUNT(A1:B5,,D1:D2)", sheet), 4.0);
  EXPECT_EQ(count("=DCOUNTA(A1:B5,,D1:D2)", sheet), 4.0);
  EXPECT_EQ(count("=DCOUNTA(A1:B5,1,D1:D2)", sheet), 1.0);
  for (const char* src : {"=DCOUNT(A:B,,D1:D2)", "=DCOUNT(A1:B1048576,,D1:D2)", "=DCOUNTA(A:B,,D1:D2)"}) {
    EXPECT_EQ(count(src, sheet), 40.0) << src;
  }
}

TEST(BuiltinsDatabase, ABlankFormattedCellIsUsedByAnOmittedField) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t r = 0; r < 3U; ++r) {
    sheet.set_cell_value(r, 0, r == 0U ? Value::text("n") : Value::number(r));
    sheet.set_cell_value(r, 1, r == 0U ? Value::text("v") : Value::number(r * 10.0));
  }
  sheet.set_cell_value(0, 3, Value::text("n"));
  const auto expect_count = [&](const char* src, double want) {
    const Value v = EvalIn(src, wb, sheet);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), want) << src;
  };
  expect_count("=DCOUNT(A:B,,D1:D2)", 2.0);
  sheet.set_cell_xf_index(39, 0, 1U);
  expect_count("=DCOUNT(A:B,,D1:D2)", 39.0);
  expect_count("=DCOUNTA(A:B,,D1:D2)", 39.0);
}

TEST(BuiltinsDatabase, ARowWithNoContentIsUsedByAnOmittedField) {
  const auto count = [](const auto& change) {
    Workbook wb = Workbook::create();
    Sheet& sheet = wb.sheet(0);
    for (std::uint32_t r = 0; r < 3U; ++r) {
      sheet.set_cell_value(r, 0, r == 0U ? Value::text("n") : Value::number(r));
      sheet.set_cell_value(r, 1, r == 0U ? Value::text("v") : Value::number(r * 10.0));
    }
    sheet.set_cell_value(0, 3, Value::text("n"));
    change(sheet);
    const Value v = EvalIn("=DCOUNT(A:B,,D1:D2)", wb, sheet);
    return v.is_number() ? v.as_number() : -1.0;
  };
  RowLayout row;
  row.row = 39;
  RowLayout styled = row;
  styled.has_style = true;
  styled.style_xf = 1U;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(styled); }), 39.0);
  RowLayout tall = row;
  tall.has_height = true;
  tall.custom_height = true;
  tall.height = 30.0;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(tall); }), 39.0);
  RowLayout default_style = row;
  default_style.has_style = true;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(default_style); }), 39.0);
  RowLayout hidden = row;
  hidden.hidden = true;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(hidden); }), 39.0);
  for (const MergeRange& merge :
       {MergeRange{38, 0, 39, 1}, MergeRange{38, 3, 39, 4}, MergeRange{38, 0, 39, Sheet::kMaxCols - 1U}}) {
    EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_merges().push_back(merge); }), 39.0);
  }
  CellComment note;
  note.row = 39;
  note.col = 25;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_comments().push_back(note); }), 39.0);
  ThreadedComment thread;
  thread.row = 39;
  thread.col = 25;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_threaded_comments().push_back(thread); }), 39.0);
  // An outlined row runs the database on to the row after it, up to the sheet's last row.
  RowLayout outlined = row;
  outlined.outline_level = 1;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(outlined); }), 40.0);
  outlined.outline_level = 2;
  outlined.hidden = true;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(outlined); }), 40.0);
  outlined.row = Sheet::kMaxRows - 1U;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().row_overrides.push_back(outlined); }),
            static_cast<double>(Sheet::kMaxRows - 1U));
  // A validation, a merge of whole columns, a column format and an outlined column do not extend the database.
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_merges().push_back(MergeRange{0, 3, Sheet::kMaxRows - 1U, 4}); }),
            2.0);
  DataValidation validation;
  validation.ranges = {MergeRange{39, 0, 39, 0}};
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_validations().push_back(validation); }), 2.0);
  ColumnLayout column;
  column.has_style = true;
  column.style_xf = 1U;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().columns.push_back(column); }), 2.0);
  ColumnLayout outlined_column;
  outlined_column.first = 3;
  outlined_column.last = 3;
  outlined_column.outline_level = 1;
  EXPECT_EQ(count([&](Sheet& sheet) { sheet.mutable_layout().columns.push_back(outlined_column); }), 2.0);
}

TEST(BuiltinsDatabase, ADatabaseWithNoRecordCountsNothing) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_sheet("Head"));
  ASSERT_TRUE(wb.add_sheet("Empty"));
  Sheet& crit = wb.sheet(0);
  crit.set_cell_value(0, 0, Value::text("n"));
  crit.set_cell_value(0, 1, Value::text("n"));
  crit.set_cell_value(1, 1, Value::text(">0"));
  wb.sheet(1).set_cell_value(0, 0, Value::text("n"));
  wb.sheet(1).set_cell_value(0, 1, Value::text("v"));
  for (const char* src : {"=DSUM(Empty!A:B,1,A1:A2)", "=DCOUNT(Empty!A:B,,A1:A2)", "=DCOUNTA(Empty!A:B,1,A1:A2)",
                          "=DSUM(Head!A:B,2,A1:A2)", "=DCOUNT(Head!A:B,,A1:A2)", "=DCOUNTA(Head!A:B,,A1:A2)",
                          "=DCOUNT(Head!A:B,,B1:B2)"}) {
    const Value v = EvalIn(src, wb, crit);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.0) << src;
  }
  for (const char* src : {"=DGET(Empty!A:B,1,A1:A2)", "=DGET(Head!A:B,2,A1:A2)"}) {
    const Value v = EvalIn(src, wb, crit);
    ASSERT_TRUE(v.is_error()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

// ---------------------------------------------------------------------------
// Computed criteria: a formula under a header naming no database column
// ---------------------------------------------------------------------------

double DsumWith(const Workbook& wb, std::string_view src) {
  const Value v = EvalIn(src, wb, wb.sheet(0));
  EXPECT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
  return v.is_number() ? v.as_number() : -1.0;
}

TEST(BuiltinsDatabase, AFormulaUnderABlankHeaderTestsEachRecord) {
  Workbook wb = MakeFruitWorkbook();
  // The average sale is 162.5; the absolute range stays put while C2 moves.
  wb.sheet(0).set_cell_formula(1, 4, "=C2>AVERAGE($C$2:$C$5)");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,\"Sales\",E1:E2)"), 500.0);
  EXPECT_EQ(DsumWith(wb, "=DCOUNT(A1:C5,,E1:E2)"), 2.0);
  EXPECT_EQ(DsumWith(wb, "=SUM(DSUM(A1:C5,{3,3},E1:E2))"), 1000.0);
}

TEST(BuiltinsDatabase, ARandomCriterionIsDrawnAgainForEachField) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("Weight"));
  double weight = 1.0;
  for (std::uint32_t r = 1; r <= 50U; ++r) {
    sheet.set_cell_value(r, 0, Value::number(weight));
    weight *= 2.0;
  }
  sheet.set_cell_formula(1, 4, "=AND(A2>0,RAND()<0.5)");
  // Each sum names its set of records, so equal sums mean one draw served both fields.
  const Value v = EvalIn("=DSUM(A1:A51,{1,1},E1:E2)", wb, sheet);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_cols(), 2U);
  EXPECT_NE(v.as_array_cells()[0].as_number(), v.as_array_cells()[1].as_number());
}

TEST(BuiltinsDatabase, AComputedCriterionTakesALabelThatNamesNoColumn) {
  Workbook wb = MakeFruitWorkbook();
  wb.sheet(0).set_cell_value(0, 4, Value::text("Large"));
  wb.sheet(0).set_cell_formula(1, 4, "=C2>=100");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 600.0);
}

TEST(BuiltinsDatabase, AComputedCriterionJoinsItsRowAndItsAlternatives) {
  Workbook wb = MakeFruitWorkbook();
  SetSingleFruitCriterion(wb, "Apple");
  wb.sheet(0).set_cell_formula(1, 5, "=C2>100");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:F2)"), 200.0);
  wb.sheet(0).set_cell_formula(2, 5, "=C2<100");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:F3)"), 250.0);
}

TEST(BuiltinsDatabase, AComputedCriterionReadsItsOwnSheet) {
  Workbook wb = MakeFruitWorkbook();
  ASSERT_EQ(wb.add_sheet("Crit"), 1U);
  wb.sheet(1).set_cell_value(0, 1, Value::number(150.0));
  wb.sheet(1).set_cell_formula(1, 0, "=Sheet1!C2>$B$1");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,Crit!A1:A2)"), 500.0);
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,OFFSET(Crit!A1,0,0,2,1))"), 500.0);
}

TEST(BuiltinsDatabase, AFormulaUnderAColumnNameStaysAValueCriterion) {
  Workbook wb = MakeFruitWorkbook();
  wb.sheet(0).set_cell_value(0, 4, Value::text("Sales"));
  wb.sheet(0).set_cell_formula(1, 4, "=\">\"&C2");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 500.0);
}

TEST(BuiltinsDatabase, AConstantUnderABlankHeaderHoldsForEveryRecordOrNone) {
  Workbook wb = MakeFruitWorkbook();
  wb.sheet(0).set_cell_value(1, 4, Value::boolean(true));
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 650.0);
  wb.sheet(0).set_cell_value(1, 4, Value::boolean(false));
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 0.0);
  wb.sheet(0).set_cell_value(1, 4, Value::text("x"));
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 0.0);
}

TEST(BuiltinsDatabase, AComputedCriterionReadsAColumnByItsHeader) {
  Workbook wb = MakeFruitWorkbook();
  wb.sheet(0).set_cell_formula(1, 4, "=Sales>=100");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 600.0);
  wb.sheet(0).set_cell_formula(1, 4, "=AND(sales>=100,REGION=\"West\")");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 500.0);
  // The label of no column stays an unknown name.
  wb.sheet(0).set_cell_formula(1, 4, "=Cost>=100");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 0.0);
}

TEST(BuiltinsDatabase, AHeaderLabelHidesADefinedNameOfItsSpelling) {
  Workbook wb = MakeFruitWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Sales", "0")));
  wb.sheet(0).set_cell_formula(1, 4, "=Sales>=100");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 600.0);
}

TEST(BuiltinsDatabase, ACriterionMovingBesideTheDatabaseMatchesNothing) {
  Workbook wb = MakeFruitWorkbook();
  wb.sheet(0).set_cell_value(0, 3, Value::text("Flag"));
  for (std::uint32_t r = 1; r < 5; ++r) {
    wb.sheet(0).set_cell_value(r, 3, Value::number(1.0));
  }
  wb.sheet(0).set_cell_formula(1, 4, "=D2=1");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 0.0);
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:D5,3,E1:E2)"), 650.0);
  wb.sheet(0).set_cell_formula(1, 4, "=$D$2=1");
  EXPECT_EQ(DsumWith(wb, "=DSUM(A1:C5,3,E1:E2)"), 650.0);
}

// The blank rows below a whole-column criteria range match every record, as those of the bounded spelling do.
TEST(BuiltinsDatabase, AWholeColumnOfCriteriaMatchesEveryRecord) {
  Workbook wb = MakeFruitWorkbook();
  wb.sheet(0).set_cell_value(0, 4, Value::text("Region"));
  wb.sheet(0).set_cell_value(1, 4, Value::text("West"));
  wb.sheet(0).set_cell_value(0, 5, Value::text("Region"));
  for (const char* formula : {"=DSUM(A1:C5,3,E:E)", "=DSUM(A1:C5,3,F:F)", "=DSUM(A1:C5,3,INDIRECT(\"E:E\"))",
                              "=DSUM(A1:C5,3,E1:E1048576)", "=DSUM(A1:C5,3,F1:F1048576)"}) {
    EXPECT_EQ(DsumWith(wb, formula), 650.0) << formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
