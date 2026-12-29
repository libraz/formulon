//
// Unit + integration tests for cross-sheet reference evaluation. Exercises
// `Workbook::sheet_by_name`, the `Workbook`-aware `EvalContext` constructor,
// and the full tree-walker pipeline against formulas that cross sheet
// boundaries — including the cross-sheet cycle detection case.

#include <cstdint>
#include <string>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/parser.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Builds a local A1 reference at (row, col). Defaults match the parser's
// output for a plain, unqualified, not-absolute A1 lexeme.
parser::Reference MakeLocalRef(std::uint32_t row, std::uint32_t col) {
  parser::Reference ref;
  ref.row = row;
  ref.col = col;
  return ref;
}

// Builds a qualified A1 reference whose `sheet` names `sheet_name`. The
// view is borrowed from the caller — pass a stable string literal or a
// named `std::string` whose lifetime outlasts the test body.
parser::Reference MakeSheetRef(std::string_view sheet_name, std::uint32_t row, std::uint32_t col) {
  parser::Reference ref;
  ref.sheet = sheet_name;
  ref.row = row;
  ref.col = col;
  return ref;
}

// Minimal two-sheet workbook: `Workbook::create()` seeds `Sheet1`, and we
// append `Sheet2` for cross-sheet targets.
Workbook MakeTwoSheetWorkbook() {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  return wb;
}

// ---------------------------------------------------------------------------
// Workbook::sheet_by_name
// ---------------------------------------------------------------------------

TEST(WorkbookSheetLookup, ExactMatch) {
  Workbook wb = MakeTwoSheetWorkbook();
  const Sheet* s = wb.sheet_by_name("Sheet2");
  ASSERT_NE(s, nullptr);
  EXPECT_EQ(s->name(), "Sheet2");
}

TEST(WorkbookSheetLookup, CaseInsensitiveMatch) {
  Workbook wb = MakeTwoSheetWorkbook();
  const Sheet* upper = wb.sheet_by_name("SHEET2");
  const Sheet* mixed = wb.sheet_by_name("sHeEt2");
  ASSERT_NE(upper, nullptr);
  ASSERT_NE(mixed, nullptr);
  EXPECT_EQ(upper, mixed);
  EXPECT_EQ(upper->name(), "Sheet2");
}

TEST(WorkbookSheetLookup, MissingReturnsNull) {
  Workbook wb = MakeTwoSheetWorkbook();
  EXPECT_EQ(wb.sheet_by_name("Sheet3"), nullptr);
  EXPECT_EQ(wb.sheet_by_name(""), nullptr);
}

TEST(WorkbookSheetLookup, AfterAddSheetIsFound) {
  Workbook wb = MakeTwoSheetWorkbook();
  EXPECT_EQ(wb.sheet_by_name("Data"), nullptr);
  wb.add_sheet("Data");
  ASSERT_NE(wb.sheet_by_name("Data"), nullptr);
  EXPECT_EQ(wb.sheet_by_name("DATA")->name(), "Data");
}

TEST(WorkbookSheetLookup, Default_create_HasSheet1) {
  Workbook wb = Workbook::create();
  const Sheet* s = wb.sheet_by_name("Sheet1");
  ASSERT_NE(s, nullptr);
  EXPECT_EQ(s->name(), "Sheet1");
}

TEST(WorkbookSheetLookup, AddSheetReturnsReference) {
  Workbook wb = Workbook::create();
  Sheet& added = wb.sheet(wb.add_sheet("Extra"));
  added.set_cell_value(0, 0, Value::number(7.0));
  // Same mutation observed via sheet_by_name.
  const Sheet* via_lookup = wb.sheet_by_name("Extra");
  ASSERT_NE(via_lookup, nullptr);
  const Cell* c = via_lookup->cell_at(0, 0);
  ASSERT_NE(c, nullptr);
  ASSERT_TRUE(c->cached_value.is_number());
  EXPECT_EQ(c->cached_value.as_number(), 7.0);
}

// ---------------------------------------------------------------------------
// EvalContext cross-sheet single-reference resolution
// ---------------------------------------------------------------------------

TEST(EvalContextCrossSheet, QualifiedRefToOtherSheetResolves) {
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(1).set_cell_value(0, 0, Value::number(42.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeSheetRef("Sheet2", 0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(EvalContextCrossSheet, QualifiedRefCaseInsensitive) {
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(1).set_cell_value(2, 3, Value::number(100.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeSheetRef("SHEET2", 2, 3), arena, default_registry());
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 100.0);
}

TEST(EvalContextCrossSheet, QualifiedRefMissingSheetReturnsRef) {
  Workbook wb = MakeTwoSheetWorkbook();
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeSheetRef("NoSuchSheet", 0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextCrossSheet, QualifiedRefWithoutWorkbookReturnsRef) {
  // 2-arg (Sheet-only) constructor leaves `workbook_ == nullptr`, so a
  // qualified reference cannot be resolved and surfaces as #REF!.
  Sheet sheet("Sheet1");
  EvalState state;
  Arena arena;
  const EvalContext ctx(sheet, state);
  const Value v = ctx.resolve_ref(MakeSheetRef("Sheet2", 0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextCrossSheet, SelfQualifiedRefMatchesLocal) {
  // `=Sheet1!A1` from Sheet1 is equivalent to `=A1` — the resolved target
  // is the current sheet.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(0).set_cell_value(0, 0, Value::number(9.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeSheetRef("Sheet1", 0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 9.0);
}

TEST(EvalContextCrossSheet, QuotedSheetNameResolves) {
  // sheet_quoted is a round-trip format hint only; lookup uses the bare
  // unquoted name either way.
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet 1");  // name with a space — parser would quote on output.
  wb.sheet(1).set_cell_value(0, 0, Value::number(11.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  parser::Reference ref = MakeSheetRef("Sheet 1", 0, 0);
  ref.sheet_quoted = true;
  const Value v = ctx.resolve_ref(ref, arena, default_registry());
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 11.0);
}

TEST(EvalContextCrossSheet, CrossSheetFormulaCellEvaluates) {
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(1).set_cell_formula(0, 0, "=1+2");
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeSheetRef("Sheet2", 0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(EvalContextCrossSheet, CrossSheetCycleDirectReturnsZero) {
  // Sheet1!A1 = =Sheet1!A1 — direct self-cycle via qualifier. The
  // `(target_sheet, row, col)` key catches it, and a cell that is its own
  // only cycle member is 0.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(0).set_cell_formula(0, 0, "=Sheet1!A1");
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(EvalContextCrossSheet, CrossSheetCycleIndirectReturnsRef) {
  // Sheet1!A1 = =Sheet2!A1; Sheet2!A1 = =Sheet1!A1 — indirect cross-sheet
  // cycle.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(0).set_cell_formula(0, 0, "=Sheet2!A1");
  wb.sheet(1).set_cell_formula(0, 0, "=Sheet1!A1");
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextCrossSheet, ChainAcrossSheets) {
  // Sheet1!A1 = 5 (literal)
  // Sheet2!A1 = =Sheet1!A1 + 1 (= 6)
  // Sheet1!B1 = =Sheet2!A1 * 2 (= 12)
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(1).set_cell_formula(0, 0, "=Sheet1!A1+1");
  wb.sheet(0).set_cell_formula(0, 1, "=Sheet2!A1*2");
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 1), arena, default_registry());
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

// ---------------------------------------------------------------------------
// EvalContext cross-sheet range expansion
// ---------------------------------------------------------------------------

TEST(EvalContextCrossSheetRange, QualifiedRangeOnOtherSheet) {
  // Sheet2!A1:A3 expands across Sheet2; LHS carries the qualifier, RHS
  // inherits (as the parser emits).
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(1).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(1).set_cell_value(2, 0, Value::number(3.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  parser::Reference lhs = MakeSheetRef("Sheet2", 0, 0);
  parser::Reference rhs = MakeLocalRef(2, 0);  // RHS has no sheet qualifier.
  auto result = ctx.expand_range(lhs, rhs, arena, default_registry());
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 3u);
  EXPECT_EQ(result.value()[0].as_number(), 1.0);
  EXPECT_EQ(result.value()[1].as_number(), 2.0);
  EXPECT_EQ(result.value()[2].as_number(), 3.0);
}

TEST(EvalContextCrossSheetRange, BothEndpointsQualifiedMatching) {
  // Both endpoints naming the same sheet under Unicode simple folding are
  // legal.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(1).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(1).set_cell_value(1, 0, Value::number(20.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  parser::Reference lhs = MakeSheetRef("Sheet2", 0, 0);
  parser::Reference rhs = MakeSheetRef("SHEET2", 1, 0);
  auto result = ctx.expand_range(lhs, rhs, arena, default_registry());
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 2u);
  EXPECT_EQ(result.value()[0].as_number(), 10.0);
  EXPECT_EQ(result.value()[1].as_number(), 20.0);
}

TEST(EvalContextCrossSheetRange, MismatchedEndpointsReturnValueError) {
  Workbook wb = MakeTwoSheetWorkbook();
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  parser::Reference lhs = MakeSheetRef("Sheet1", 0, 0);
  parser::Reference rhs = MakeSheetRef("Sheet2", 1, 1);
  auto result = ctx.expand_range(lhs, rhs, arena, default_registry());
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Value);
}

TEST(EvalContextCrossSheetRange, LocalRangeUnaffected) {
  // Both endpoints unqualified → current sheet.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  auto result = ctx.expand_range(MakeLocalRef(0, 0), MakeLocalRef(1, 0), arena, default_registry());
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 2u);
  EXPECT_EQ(result.value()[0].as_number(), 1.0);
  EXPECT_EQ(result.value()[1].as_number(), 2.0);
}

TEST(EvalContextCrossSheetRange, QualifiedRangeMissingSheetReturnsRef) {
  Workbook wb = MakeTwoSheetWorkbook();
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  parser::Reference lhs = MakeSheetRef("NoSuchSheet", 0, 0);
  parser::Reference rhs = MakeLocalRef(1, 0);
  auto result = ctx.expand_range(lhs, rhs, arena, default_registry());
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Ref);
}

TEST(EvalContextCrossSheetRange, QualifiedRangeWithoutWorkbookReturnsRef) {
  Sheet sheet("Sheet1");
  EvalState state;
  Arena arena;
  const EvalContext ctx(sheet, state);
  parser::Reference lhs = MakeSheetRef("Sheet2", 0, 0);
  parser::Reference rhs = MakeLocalRef(1, 0);
  auto result = ctx.expand_range(lhs, rhs, arena, default_registry());
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Ref);
}

TEST(EvalContextCrossSheetRange, CrossSheetSumWorks) {
  // Full pipeline: parse `=SUM(Sheet2!A1:A3)` and evaluate it against a
  // two-sheet workbook. Sheet2 column A carries 1/2/3 → SUM == 6.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(1).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(1).set_cell_value(2, 0, Value::number(3.0));

  EvalState state;
  Arena arena;
  parser::Parser p("=SUM(Sheet2!A1:A3)", arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);

  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = evaluate(*root, arena, default_registry(), ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(EvalContextCrossSheetRange, ThreeDRangeTailAggregatesAcrossSheets) {
  // `=SUM(Sheet1:Sheet3!A1:B2)` sums the A1:B2 rectangle on every sheet in
  // the Sheet1..Sheet3 span. Sheet1: A1="k1" (text), B1=10, B2=20; Sheet3:
  // A1=7. SUM ignores the text -> 30 + 7 = 37. COUNTA counts the 4 non-blank
  // cells (k1, 10, 20 on Sheet1; 7 on Sheet3).
  Workbook wb = MakeTwoSheetWorkbook();  // Sheet1, Sheet2
  wb.add_sheet("Sheet3");
  wb.sheet(0).set_cell_value(0, 0, Value::text("k1"));    // Sheet1!A1
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));  // Sheet1!B1
  wb.sheet(0).set_cell_value(1, 1, Value::number(20.0));  // Sheet1!B2
  wb.sheet(2).set_cell_value(0, 0, Value::number(7.0));   // Sheet3!A1

  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);

  parser::Parser sum_parser("=SUM(Sheet1:Sheet3!A1:B2)", arena);
  parser::AstNode* sum_root = sum_parser.parse();
  ASSERT_NE(sum_root, nullptr);
  const Value sum_v = evaluate(*sum_root, arena, default_registry(), ctx);
  ASSERT_TRUE(sum_v.is_number());
  EXPECT_EQ(sum_v.as_number(), 37.0);

  parser::Parser cnt_parser("=COUNTA(Sheet1:Sheet3!A1:B2)", arena);
  parser::AstNode* cnt_root = cnt_parser.parse();
  ASSERT_NE(cnt_root, nullptr);
  const Value cnt_v = evaluate(*cnt_root, arena, default_registry(), ctx);
  ASSERT_TRUE(cnt_v.is_number());
  EXPECT_EQ(cnt_v.as_number(), 4.0);
}

TEST(EvalContextCrossSheetRange, ThreeDRangeCountsNumbersAcrossSheets) {
  // COUNT over a 3-D reference counts Number cells only: a text cell, a
  // boolean cell and an error cell are not counted.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.add_sheet("Sheet3");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(1).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(2).set_cell_value(0, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("t"));
  wb.sheet(1).set_cell_value(1, 0, Value::boolean(true));
  wb.sheet(2).set_cell_value(1, 0, Value::error(ErrorCode::Div0));

  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  for (const auto& [src, expected] : {std::pair<const char*, double>{"=COUNT(Sheet1:Sheet3!A1)", 3.0},
                                      std::pair<const char*, double>{"=COUNT(Sheet1:Sheet3!A1:A2)", 3.0}}) {
    parser::Parser p(src, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    const Value v = evaluate(*root, arena, default_registry(), ctx);
    ASSERT_TRUE(v.is_number()) << src;
    EXPECT_EQ(v.as_number(), expected) << src;
  }
}

TEST(EvalContextCrossSheetRange, ThreeDFullColumnAndRowAggregateAcrossSheets) {
  Workbook wb = MakeTwoSheetWorkbook();
  wb.add_sheet("Sheet3");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(1).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(2).set_cell_value(0, 1, Value::number(4.0));

  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);

  parser::Parser col_parser("=SUM(Sheet1:Sheet3!A:A)", arena);
  parser::AstNode* col_root = col_parser.parse();
  ASSERT_NE(col_root, nullptr);
  const Value col_sum = evaluate(*col_root, arena, default_registry(), ctx);
  ASSERT_TRUE(col_sum.is_number());
  EXPECT_EQ(col_sum.as_number(), 4.0);

  parser::Parser row_parser("=SUM(Sheet1:Sheet3!1:1)", arena);
  parser::AstNode* row_root = row_parser.parse();
  ASSERT_NE(row_root, nullptr);
  const Value row_sum = evaluate(*row_root, arena, default_registry(), ctx);
  ASSERT_TRUE(row_sum.is_number());
  EXPECT_EQ(row_sum.as_number(), 5.0);
}

TEST(EvalContextCrossSheetRange, ThreeDRangeTailSpanIncludesIntermediateSheets) {
  // The sheet span is by workbook order, so a sheet sitting between the
  // named endpoints contributes. Sheet1!A1=1, Sheet2!A1=100 (intermediate),
  // Sheet3!A1=3 → SUM(Sheet1:Sheet3!A1) = 104. Recomputing after clearing
  // the intermediate's value drops it back to 4, proving the middle sheet
  // participates in the span.
  Workbook wb = MakeTwoSheetWorkbook();  // Sheet1, Sheet2
  wb.add_sheet("Sheet3");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));    // Sheet1!A1
  wb.sheet(1).set_cell_value(0, 0, Value::number(100.0));  // Sheet2!A1 (middle)
  wb.sheet(2).set_cell_value(0, 0, Value::number(3.0));    // Sheet3!A1

  {
    EvalState state;
    Arena arena;
    parser::Parser p("=SUM(Sheet1:Sheet3!A1)", arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    const EvalContext ctx(wb, wb.sheet(0), state);
    const Value v = evaluate(*root, arena, default_registry(), ctx);
    ASSERT_TRUE(v.is_number());
    EXPECT_EQ(v.as_number(), 104.0);
  }

  wb.sheet(1).set_cell_value(0, 0, Value::blank());  // clear the intermediate
  {
    EvalState state;
    Arena arena;
    parser::Parser p("=SUM(Sheet1:Sheet3!A1)", arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    const EvalContext ctx(wb, wb.sheet(0), state);
    const Value v = evaluate(*root, arena, default_registry(), ctx);
    ASSERT_TRUE(v.is_number());
    EXPECT_EQ(v.as_number(), 4.0);
  }
}

TEST(EvalContextCrossSheetRange, ThreeDRangeTailUnaryIsRefError) {
  // A 3-D range used as a bare (non-aggregated) scalar surfaces #REF! —
  // Excel does not spill it.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.add_sheet("Sheet3");
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  EvalState state;
  Arena arena;
  parser::Parser p("=Sheet1:Sheet3!A1:B2", arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = evaluate(*root, arena, default_registry(), ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// The fixture: Host, Sa (A1=13), Sb (A1=23), evaluated on Host.
struct ThreeDProbe {
  ThreeDProbe() {
    wb.add_sheet("Host");
    wb.add_sheet("Sa");
    wb.add_sheet("Sb");
    wb.sheet(1).set_cell_value(0, 0, Value::number(13.0));
    wb.sheet(2).set_cell_value(0, 0, Value::number(23.0));
  }

  Value Eval(const char* formula) {
    parser::Parser p(formula, arena);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    if (root == nullptr) {
      return Value::blank();
    }
    const EvalContext ctx(wb, wb.sheet(0), state);
    return evaluate(*root, arena, default_registry(), ctx);
  }

  void ExpectError(const char* formula, ErrorCode expected) {
    const Value v = Eval(formula);
    ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), expected) << formula;
  }

  Workbook wb = Workbook::create_empty();
  EvalState state;
  Arena arena;
};

TEST(EvalContextCrossSheetRange, ThreeDScalarReadIsRef) {
  ThreeDProbe probe;
  probe.ExpectError("=Sa:Sb!A1", ErrorCode::Ref);
  probe.ExpectError("=Sa:Sb!A1+1", ErrorCode::Ref);
  probe.ExpectError("=@Sa:Sb!A1", ErrorCode::Ref);
  probe.ExpectError("=Sa:Sb!A1:B2", ErrorCode::Ref);
  probe.ExpectError("=-Sa:Sb!A1", ErrorCode::Ref);
  probe.ExpectError("=Sa:Nowhere!A1", ErrorCode::Ref);
}

TEST(EvalContextCrossSheetRange, ThreeDScalarThroughIfOrChooseIsValue) {
  ThreeDProbe probe;
  probe.ExpectError("=IF(TRUE,Sa:Sb!A1)", ErrorCode::Value);
  probe.ExpectError("=IF(TRUE,Sa:Sb!A1)+1", ErrorCode::Value);
  probe.ExpectError("=IF(FALSE,1,Sa:Sb!A1)", ErrorCode::Value);
  probe.ExpectError("=CHOOSE(1,Sa:Sb!A1)", ErrorCode::Value);
  // The unselected arm is not consulted.
  const Value v = probe.Eval("=IF(FALSE,Sa:Sb!A1,5)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(EvalContextCrossSheetRange, ThreeDScalarThroughArrayIfOrChooseIsValue) {
  ThreeDProbe probe;
  for (const char* formula : {"=IF({TRUE,FALSE},Sa:Sb!A1,7)", "=CHOOSE({1,2},Sa:Sb!A1,7)"}) {
    const Value v = probe.Eval(formula);
    ASSERT_TRUE(v.is_array()) << formula << " -> " << v.debug_to_string();
    ASSERT_EQ(v.as_array()->rows, 1U) << formula;
    ASSERT_EQ(v.as_array()->cols, 2U) << formula;
    const Value& first = v.as_array()->cells[0];
    const Value& second = v.as_array()->cells[1];
    ASSERT_TRUE(first.is_error()) << formula << " -> " << first.debug_to_string();
    EXPECT_EQ(first.as_error(), ErrorCode::Value) << formula;
    ASSERT_TRUE(second.is_number()) << formula << " -> " << second.debug_to_string();
    EXPECT_EQ(second.as_number(), 7.0) << formula;
  }
}

TEST(EvalContextCrossSheetRange, ThreeDScalarShapeFunctionsAreValue) {
  ThreeDProbe probe;
  probe.ExpectError("=ROWS(Sa:Sb!A1:B2)", ErrorCode::Value);
  probe.ExpectError("=COLUMNS(Sa:Sb!A1)", ErrorCode::Value);
  probe.ExpectError("=INDEX(Sa:Sb!A1:B2,1,1)", ErrorCode::Value);
  probe.ExpectError("=OFFSET(Sa:Sb!A1,0,0)", ErrorCode::Value);
}

TEST(EvalContextCrossSheetRange, ThreeDScalarErrorConsumers) {
  ThreeDProbe probe;
  const Value sum = probe.Eval("=SUM(Sa:Sb!A1)");
  ASSERT_TRUE(sum.is_number()) << sum.debug_to_string();
  EXPECT_EQ(sum.as_number(), 36.0);
  const Value fallback = probe.Eval("=IFERROR(Sa:Sb!A1,\"x\")");
  ASSERT_TRUE(fallback.is_text()) << fallback.debug_to_string();
  EXPECT_EQ(fallback.as_text(), "x");
  const Value isref = probe.Eval("=ISREF(Sa:Sb!A1)");
  ASSERT_TRUE(isref.is_boolean()) << isref.debug_to_string();
  EXPECT_FALSE(isref.as_boolean());
  const Value iserror = probe.Eval("=ISERROR(Sa:Sb!A1)");
  ASSERT_TRUE(iserror.is_boolean()) << iserror.debug_to_string();
  EXPECT_TRUE(iserror.as_boolean());
  const Value type = probe.Eval("=ERROR.TYPE(Sa:Sb!A1)");
  ASSERT_TRUE(type.is_number()) << type.debug_to_string();
  EXPECT_EQ(type.as_number(), 4.0);
}

TEST(EvalContextCrossSheetRange, CrossSheetCycleViaRangeReturnsRef) {
  // Sheet1!A1 = =SUM(Sheet2!A1); Sheet2!A1 = =Sheet1!A1. Resolving
  // Sheet1!A1 must surface #REF! via the cross-sheet cycle detection in
  // `EvalState`. SUM's error-propagation (propagate_errors = true) will
  // lift the per-cell #REF! out of the range expansion.
  Workbook wb = MakeTwoSheetWorkbook();
  wb.sheet(0).set_cell_formula(0, 0, "=SUM(Sheet2!A1)");
  wb.sheet(1).set_cell_formula(0, 0, "=Sheet1!A1");
  EvalState state;
  Arena arena;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0), arena, default_registry());
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
