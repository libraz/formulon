//
// Tests for the lazy array-reshape dynamic-array spilling builtins:
// `EXPAND`, `TOCOL`, `TOROW`, `WRAPCOLS`, `WRAPROWS`. `EXPAND` lives in
// `dynamic_array/reshape.cpp` and the four flatten / wrap functions live
// in `dynamic_array/layout.cpp`; they share helpers
// (`collect_tocol_torow_cells`, `resolve_wrap_args`,
// `dynamic_array::materialise_vector`, `dynamic_array::allocate_array_value`)
// across the `dynamic_array/common.{h,cpp}` seam.

#include <cstdint>
#include <random>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/rng.h"
#include "eval/tree_walker.h"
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

Value EvalUnder(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, *eval_arena, default_registry(), ctx);
}

// Populates a 2x3 array at A1:C2:
//   row 0: 1 2 3
//   row 1: 4 5 6
void Populate2x3(Sheet& sheet) {
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(0, 1, Value::number(2));
  sheet.set_cell_value(0, 2, Value::number(3));
  sheet.set_cell_value(1, 0, Value::number(4));
  sheet.set_cell_value(1, 1, Value::number(5));
  sheet.set_cell_value(1, 2, Value::number(6));
}

// ---------------------------------------------------------------------------
// EXPAND
// ---------------------------------------------------------------------------

TEST(BuiltinsExpand, GrowsRowsAndColumnsWithDefaultPadNa) {
  // Expand 2x3 source to 4x5; new cells are #N/A.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=EXPAND(A1:C2, 4, 5)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  ASSERT_EQ(v.as_array_cols(), 5U);
  const Value* cells = v.as_array_cells();
  // Original cells stay anchored at top-left.
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[2].as_number(), 3.0);
  EXPECT_EQ(cells[5].as_number(), 4.0);
  EXPECT_EQ(cells[7].as_number(), 6.0);
  // New cells (col 3, 4 of row 0; rows 2, 3 entirely) are #N/A.
  ASSERT_TRUE(cells[3].is_error());
  EXPECT_EQ(cells[3].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[10].is_error());
  EXPECT_EQ(cells[10].as_error(), ErrorCode::NA);
}

TEST(BuiltinsExpand, ColumnsArgOmittedKeepsExistingColumnCount) {
  // Expand to 5 rows but keep the existing 3 columns.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=EXPAND(A1:C2, 5)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 5U);
  ASSERT_EQ(v.as_array_cols(), 3U);
}

TEST(BuiltinsExpand, RejectsOverflowingDenseResultBeforeAllocation) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  Arena parse_arena;
  Arena eval_arena;
  // Both dimensions fit Excel's grid. Their product would otherwise reserve
  // tens of gigabytes on 64-bit or wrap a wasm32 size_t.
  const Value v = EvalUnder("=EXPAND(A1,65536,65537)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsExpand, ExplicitPadValueIsUsed) {
  // pad_with = 0; new cells become 0.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=EXPAND(A1:C2, 3, 4, 0)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 4U);
  const Value* cells = v.as_array_cells();
  // Original cells preserved; new cells == 0.
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[3].as_number(), 0.0);
  EXPECT_EQ(cells[8].as_number(), 0.0);
  EXPECT_EQ(cells[11].as_number(), 0.0);
}

TEST(BuiltinsExpand, OmittedDimensionsAndBlankPadsProjectAtGridBoundary) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  // D1 is intentionally left blank. A reference to it is an explicit pad
  // value and, like a present empty slot, remains an internal Blank for
  // nested consumers while direct grid output projects it to zero.
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value omitted_rows = EvalUnder("=EXPAND(A1:C2,,5)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(omitted_rows.is_array());
  ASSERT_EQ(omitted_rows.as_array_rows(), 2U);
  ASSERT_EQ(omitted_rows.as_array_cols(), 5U);
  ASSERT_TRUE(omitted_rows.as_array_cells()[3].is_error());
  EXPECT_EQ(omitted_rows.as_array_cells()[3].as_error(), ErrorCode::NA);

  parse_arena.reset();
  eval_arena.reset();
  const Value omitted_columns = EvalUnder("=EXPAND(A1:C2,4,)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(omitted_columns.is_array());
  ASSERT_EQ(omitted_columns.as_array_rows(), 4U);
  ASSERT_EQ(omitted_columns.as_array_cols(), 3U);
  ASSERT_TRUE(omitted_columns.as_array_cells()[6].is_error());
  EXPECT_EQ(omitted_columns.as_array_cells()[6].as_error(), ErrorCode::NA);

  parse_arena.reset();
  eval_arena.reset();
  const Value empty_slot_pad = EvalUnder("=EXPAND(A1:C2,4,5,)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(empty_slot_pad.is_array());
  ASSERT_EQ(empty_slot_pad.as_array_rows(), 4U);
  ASSERT_EQ(empty_slot_pad.as_array_cols(), 5U);
  ASSERT_TRUE(empty_slot_pad.as_array_cells()[3].is_number());
  EXPECT_EQ(empty_slot_pad.as_array_cells()[3].as_number(), 0.0);
  ASSERT_TRUE(empty_slot_pad.as_array_cells()[10].is_number());
  EXPECT_EQ(empty_slot_pad.as_array_cells()[10].as_number(), 0.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value blank_pad = EvalUnder("=EXPAND(A1:C2,4,5,D1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(blank_pad.is_array());
  ASSERT_EQ(blank_pad.as_array_rows(), 4U);
  ASSERT_EQ(blank_pad.as_array_cols(), 5U);
  ASSERT_TRUE(blank_pad.as_array_cells()[3].is_number());
  EXPECT_EQ(blank_pad.as_array_cells()[3].as_number(), 0.0);
  ASSERT_TRUE(blank_pad.as_array_cells()[10].is_number());
  EXPECT_EQ(blank_pad.as_array_cells()[10].as_number(), 0.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value blank_range_pad = EvalUnder("=EXPAND(A1:C2,4,5,D1:D2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(blank_range_pad.is_error());
  EXPECT_EQ(blank_range_pad.as_error(), ErrorCode::Value);

  parse_arena.reset();
  eval_arena.reset();
  const Value empty_text_pad = EvalUnder("=EXPAND(A1:C2,4,5,\"\")", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(empty_text_pad.is_array());
  ASSERT_EQ(empty_text_pad.as_array_rows(), 4U);
  ASSERT_EQ(empty_text_pad.as_array_cols(), 5U);
  ASSERT_TRUE(empty_text_pad.as_array_cells()[3].is_text());
  EXPECT_TRUE(empty_text_pad.as_array_cells()[3].as_text().empty());
  ASSERT_TRUE(empty_text_pad.as_array_cells()[10].is_text());
  EXPECT_TRUE(empty_text_pad.as_array_cells()[10].as_text().empty());

  parse_arena.reset();
  eval_arena.reset();
  const Value nested_count = EvalUnder("=COUNT(EXPAND({1,2;3,4},3,4,))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(nested_count.is_number());
  EXPECT_EQ(nested_count.as_number(), 4.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value nested_counta = EvalUnder("=COUNTA(EXPAND({2;1},3,1,))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(nested_counta.is_number());
  EXPECT_EQ(nested_counta.as_number(), 3.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value nested_cell_count = EvalUnder("=COUNT(EXPAND({1,2;3,4},3,4,D1))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(nested_cell_count.is_number());
  EXPECT_EQ(nested_cell_count.as_number(), 4.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value nested_blank = EvalUnder("=ISBLANK(INDEX(EXPAND({1,2;3,4},3,4,),3,4))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(nested_blank.is_boolean());
  EXPECT_TRUE(nested_blank.as_boolean());
}

TEST(BuiltinsHstack, ExpandBlankPadProjectsAfterStackAndCountsAsValueArrayNested) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value direct = EvalUnder("=HSTACK(EXPAND({1},2,1,),{2;3})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(direct.is_array());
  ASSERT_EQ(direct.as_array_rows(), 2U);
  ASSERT_EQ(direct.as_array_cols(), 2U);
  const Value* cells = direct.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 2.0);
  ASSERT_TRUE(cells[2].is_number());
  EXPECT_EQ(cells[2].as_number(), 0.0);
  EXPECT_EQ(cells[3].as_number(), 3.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value count = EvalUnder("=COUNT(HSTACK(EXPAND({1},2,1,),{2;3}))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 3.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value counta = EvalUnder("=COUNTA(HSTACK(EXPAND({1},2,1,),{2;3}))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 4.0);
}

TEST(BuiltinsExpand, ShrinkingRowsReturnsValue) {
  // Cannot shrink: requesting fewer rows than the source has -> #VALUE!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=EXPAND(A1:C2, 1, 3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsExpand, ShrinkingColumnsReturnsValue) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=EXPAND(A1:C2, 2, 1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsExpand, OneArgRejected) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=EXPAND(A1:C2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// EXPAND, SORT, SORTBY, UNIQUE, WRAPROWS and WRAPCOLS answer a data argument's error before their options only when
// the argument is no array: a reference to one error cell. A 1x1 array holding the error, literal or LET-bound, is an
// array, so an invalid or error-valued option answers first.
TEST(DynamicArrayErrorOrder, OneCellArrayErrorIsAnElementNotTheAnswer) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 7, Value::error(ErrorCode::Div0));  // H1
  wb.sheet(0).set_cell_value(0, 9, Value::error(ErrorCode::NA));    // J1
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  struct Case {
    const char* src;
    ErrorCode expect;
  };
  for (const Case& c : {
           Case{"=EXPAND({#N/A},\"x\")", ErrorCode::Value},
           Case{"=EXPAND({#N/A},H1)", ErrorCode::Div0},
           Case{"=EXPAND(J1,\"x\")", ErrorCode::NA},
           Case{"=EXPAND(J1,H1)", ErrorCode::NA},
           Case{"=SORT({#N/A},9)", ErrorCode::Value},
           Case{"=SORT({#N/A},H1)", ErrorCode::Div0},
           Case{"=SORT(J1,9)", ErrorCode::NA},
           Case{"=SORT(J1,H1)", ErrorCode::NA},
           Case{"=SORTBY({#N/A},{#N/A},\"x\")", ErrorCode::Value},
           Case{"=SORTBY({#N/A},{#N/A},H1)", ErrorCode::Div0},
           Case{"=SORTBY(J1,J1,\"x\")", ErrorCode::NA},
           Case{"=SORTBY(J1,J1,H1)", ErrorCode::NA},
           Case{"=UNIQUE({#N/A},\"x\")", ErrorCode::Value},
           Case{"=UNIQUE({#N/A},H1)", ErrorCode::Div0},
           Case{"=UNIQUE(J1,\"x\")", ErrorCode::NA},
           Case{"=UNIQUE(J1,H1)", ErrorCode::NA},
           Case{"=WRAPROWS({#N/A},0)", ErrorCode::Num},
           Case{"=WRAPROWS({#N/A},H1)", ErrorCode::Div0},
           Case{"=WRAPROWS(J1,0)", ErrorCode::NA},
           Case{"=WRAPROWS(J1,H1)", ErrorCode::NA},
           Case{"=WRAPCOLS({#N/A},0)", ErrorCode::Num},
           Case{"=WRAPCOLS({#N/A},H1)", ErrorCode::Div0},
           Case{"=WRAPCOLS(J1,0)", ErrorCode::NA},
           Case{"=WRAPCOLS(J1,H1)", ErrorCode::NA},
           Case{"=LET(a,{#N/A},EXPAND(a,\"x\"))", ErrorCode::Value},
           Case{"=LET(a,{#N/A},EXPAND(a,H1))", ErrorCode::Div0},
       }) {
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(c.src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << c.src;
    EXPECT_EQ(v.as_error(), c.expect) << c.src;
  }
}

// A data argument is evaluated once: a volatile one holding a lone error draws once, and whether its error is an
// element or the answer follows the value that draw gave.
TEST(DynamicArrayErrorOrder, DataArgumentHoldingALoneErrorIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 9, Value::error(ErrorCode::NA));  // J1
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  struct Case {
    const char* src;
    ErrorCode literal_branch;
  };
  for (const Case& c : {
           Case{"=EXPAND(IF(RAND()<0.5,{#N/A},J1),\"x\")", ErrorCode::Value},
           Case{"=SORT(IF(RAND()<0.5,{#N/A},J1),9)", ErrorCode::Value},
           Case{"=SORTBY({1},IF(RAND()<0.5,{#N/A},J1),\"x\")", ErrorCode::Value},
           Case{"=UNIQUE(IF(RAND()<0.5,{#N/A},J1),\"x\")", ErrorCode::Value},
           Case{"=WRAPROWS(IF(RAND()<0.5,{#N/A},J1),0)", ErrorCode::Num},
       }) {
    for (std::uint64_t seed = 0; seed < 32U; ++seed) {
      std::mt19937_64 expected_rng(seed);
      const bool literal = sample_uniform_real(0.0, 1.0, expected_rng) < 0.5;
      thread_local_rng().seed(seed);
      Arena parse_arena;
      Arena eval_arena;
      const Value v = EvalUnder(c.src, &parse_arena, &eval_arena, ctx);
      EXPECT_TRUE(thread_local_rng() == expected_rng) << c.src << " seed " << seed << ": RAND drawn more than once";
      ASSERT_TRUE(v.is_error()) << c.src;
      EXPECT_EQ(v.as_error(), literal ? c.literal_branch : ErrorCode::NA) << c.src << " seed " << seed;
    }
  }
}

struct CountedResult {
  int calls = 0;
  bool array = false;  // a 1x1 array {#N/A} rather than TRUE
};

HostCallOutcome Counted(HostCall& call, void* user_data) {
  auto& state = *static_cast<CountedResult*>(user_data);
  ++state.calls;
  const Value na = Value::error(ErrorCode::NA);
  const auto set = state.array ? call.set_result_array(1U, 1U, &na) : call.set_result_value(Value::boolean(true));
  return set ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

// A sort-by argument holding a lone error is evaluated once, both when the error is the answer (a reference) and
// when it is an element (a 1x1 array).
TEST(DynamicArrayErrorOrder, SortByArgumentHoldingALoneErrorIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 9, Value::error(ErrorCode::NA));  // J1
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  struct Case {
    const char* src;
    bool array;
    ErrorCode expected;
  };
  for (const Case& c : {
           Case{"=SORTBY({1},IF(COUNTED(),J1),\"x\")", false, ErrorCode::NA},
           Case{"=SORTBY({1},COUNTED(),\"x\")", true, ErrorCode::Value},
       }) {
    counted = CountedResult{0, c.array};
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(c.src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << c.src << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), c.expected) << c.src;
    EXPECT_EQ(counted.calls, 1) << c.src;
  }
}

// `@` and SHEETS over a call that gives a value, not a reference, evaluate it once, however deep they nest.
TEST(ImplicitIntersectionEvaluation, AValueReturningOperandIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state).with_formula_cell(4U, 4U);
  for (const char* src : {
           "=@IF(TRUE,COUNTED())",
           "=@IF(TRUE,@IF(TRUE,@IF(TRUE,COUNTED())))",
           "=@LET(x,COUNTED(),x)",
           "=@LET(x,1,COUNTED())",
           "=@LET(x,@LET(y,@LET(z,COUNTED(),z),y),x)",
           "=@LAMBDA(x,x)(COUNTED())",
           "=LET(f,LAMBDA(x,x),@f(@f(@f(COUNTED()))))",
           "=SHEETS(IF(TRUE,COUNTED()))",
           "=SHEETS(CHOOSE(1,IFNA(SHEETS(CHOOSE(1,COUNTED())),1)))",
           "=SHEETS(LET(x,COUNTED(),x))",
           "=SHEETS(LAMBDA(x,x)(COUNTED()))",
           "=SHEETS(LET(x,IFNA(SHEETS(LET(y,COUNTED(),y)),1),x))",
       }) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    (void)EvalUnder(src, &parse_arena, &eval_arena, ctx);
    EXPECT_EQ(counted.calls, 1) << src;
  }
}

// ROWS and COLUMNS size a one-cell generator from its arguments, which they evaluate once.
TEST(ArrayShape, AOneCellGeneratorEvaluatesItsArgumentsOnce) {
  Workbook wb = Workbook::create();
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  for (const char* src : {"=ROWS(SEQUENCE(COUNTED()))", "=COLUMNS(RANDARRAY(1,COUNTED()))",
                          "=ROWS(SEQUENCE(ROWS(SEQUENCE(ROWS(SEQUENCE(COUNTED()))))))"}) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_number()) << src << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 1.0) << src;
    EXPECT_EQ(counted.calls, 1) << src;
  }
}

// A lambda helper evaluates a computed area once, so an element's value and its coordinates come from one area.
TEST(LambdaHelperSources, AComputedAreaIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(r + 1.0));
  }
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  for (const char* src : {
           "=SUM(MAP(INDEX(A1:A3,COUNTED()):A3,LAMBDA(x,ROW(x)*x)))",
           "=SUM(MAP(LET(k,COUNTED(),OFFSET(A1,0,0,3*k)),LAMBDA(x,ROW(x)*x)))",
           "=SUM(SCAN(0,INDEX(A1:A3,COUNTED()):A3,LAMBDA(a,x,ROW(x)*x)))",
           "=SUM(BYROW(INDEX(A1:A3,COUNTED()):A3,LAMBDA(x,ROW(x)*SUM(x))))",
       }) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_number()) << src << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 14.0) << src;
    EXPECT_EQ(counted.calls, 1) << src;
  }
}

// An array area_num picks from every area by one row and one column number.
TEST(ArrayReshape, IndexReadsItsRowAndColumnOnceForAnArrayOfAreas) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(r + 1.0));
    wb.sheet(0).set_cell_value(r, 1, Value::number((r + 1.0) * 6.0));
  }
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  for (const char* src : {
           "=SUM(INDEX((A1:A3,B1:B3),COUNTED()+1,1,{1,2}))",
           "=SUM(INDEX((A1:A3,B1:B3),2,COUNTED()+0,{1;2}))",
       }) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_number()) << src << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 14.0) << src;
    EXPECT_EQ(counted.calls, 1) << src;
  }
}

// The first element of a whole column derived inside the operand is read without laying the column out.
TEST(ImplicitIntersectionEvaluation, ADerivedWholeColumnGivesItsFirstElement) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(3.0));  // A1
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state).with_formula_cell(4U, 30U);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=@LET(x,2,A:Z*x)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 6.0);
}

// A whole column derived in place, which the data argument's resolution collapses to one #NUM! cell, failed as a
// whole: its error answers before an error-valued option at every call site, the SORTBY by-array included.
TEST(DynamicArrayErrorOrder, CollapsedWholeColumnArgumentAnswersFirst) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 7, Value::error(ErrorCode::Div0));  // H1
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state);
  for (const char* src : {
           "=EXPAND(A:A&\"\",H1)",
           "=SORT(A:A&\"\",H1)",
           "=SORTBY(A:A&\"\",{1},H1)",
           "=SORTBY({1},A:A&\"\",H1)",
           "=UNIQUE(A:A&\"\",H1)",
           "=WRAPROWS(A:A&\"\",H1)",
           "=WRAPCOLS(A:A&\"\",H1)",
       }) {
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
}

// ---------------------------------------------------------------------------
// TOCOL
// ---------------------------------------------------------------------------

TEST(BuiltinsTocol, FlattensRowMajorByDefault) {
  // Default scan order is row-major: 1,2,3,4,5,6 -> 6x1 column.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:C2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 6U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  for (std::uint32_t i = 0; i < 6U; ++i) {
    EXPECT_EQ(v.as_array_cells()[i].as_number(), static_cast<double>(i + 1));
  }
}

TEST(BuiltinsTocol, ScanByColumnReordersToColumnMajor) {
  // scan_by_column=TRUE -> 1,4,2,5,3,6.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:C2, 0, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 6U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 4.0);
  EXPECT_EQ(cells[2].as_number(), 2.0);
  EXPECT_EQ(cells[3].as_number(), 5.0);
  EXPECT_EQ(cells[4].as_number(), 3.0);
  EXPECT_EQ(cells[5].as_number(), 6.0);
}

TEST(BuiltinsTocol, IgnoreOneSkipsBlanks) {
  // Set A1 = 1, B1 = blank (cleared), C1 = 3 -> with ignore=1, result is
  // 1, 3 (2 cells).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  // B1 left blank.
  sheet.set_cell_value(0, 2, Value::number(3));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:C1, 1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 3.0);
}

TEST(BuiltinsTocol, IgnoreTwoSkipsErrors) {
  // A1=1, B1=#N/A, C1=3 -> with ignore=2, result is 1, 3.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(0, 1, Value::error(ErrorCode::NA));
  sheet.set_cell_value(0, 2, Value::number(3));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:C1, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 3.0);
}

TEST(BuiltinsTocol, IgnoreThreeSkipsBothBlanksAndErrors) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(0, 1, Value::error(ErrorCode::NA));
  sheet.set_cell_value(0, 2, Value::number(3));
  // B2 left blank for testing blank skip.
  sheet.set_cell_value(1, 0, Value::number(4));
  sheet.set_cell_value(1, 2, Value::number(6));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:C2, 3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 4U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 3.0);
  EXPECT_EQ(cells[2].as_number(), 4.0);
  EXPECT_EQ(cells[3].as_number(), 6.0);
}

bool IsEmptyText(const Value& v) {
  return v.is_text() && v.as_text().empty();
}

TEST(BuiltinsTocol, EmptyTextCellsStayTextAndAreNotIgnored) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL({1,\"\",2;\"\",3,\"\"}, 1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 6U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_TRUE(IsEmptyText(cells[1]));
  EXPECT_EQ(cells[2].as_number(), 2.0);
  EXPECT_TRUE(IsEmptyText(cells[3]));
  EXPECT_EQ(cells[4].as_number(), 3.0);
  EXPECT_TRUE(IsEmptyText(cells[5]));
}

TEST(BuiltinsTocol, ArrayLiteralErrorsCanBeIgnored) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL({1,#N/A;2,3}, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 2.0);
  EXPECT_EQ(cells[2].as_number(), 3.0);
}

TEST(BuiltinsTocol, AllSkippedReturnsCalc) {
  // A 3-cell range of blanks with ignore=1 -> nothing kept -> #CALC!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  // A1:A3 left blank intentionally.
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:A3, 1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(BuiltinsTocol, OutOfRangeIgnoreMaskReturnsValue) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOCOL(A1:C2, 4)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsTocol, LargeIgnoreMasksReturnValue) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  for (const std::string_view formula : {"=TOCOL(A1:C2,1E100)", "=TOCOL(A1:C2,-1E100)"}) {
    parse_arena.reset();
    eval_arena.reset();
    const Value v = EvalUnder(formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

TEST(BuiltinsTocol, FractionalIgnoreMaskTruncatesAndThirdArgumentErrorWins) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  sheet.set_cell_value(0, 1, Value::error(ErrorCode::NA));
  sheet.set_cell_value(0, 2, Value::blank());
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value fractional = EvalUnder("=TOCOL(A1:C2,3.9)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(fractional.is_array());
  ASSERT_EQ(fractional.as_array_rows(), 4U);
  EXPECT_EQ(fractional.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(fractional.as_array_cells()[1].as_number(), 4.0);
  EXPECT_EQ(fractional.as_array_cells()[2].as_number(), 5.0);
  EXPECT_EQ(fractional.as_array_cells()[3].as_number(), 6.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value third_error = EvalUnder("=TOCOL(A1:C2,1E100,NA())", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(third_error.is_error());
  EXPECT_EQ(third_error.as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// TOROW
// ---------------------------------------------------------------------------

TEST(BuiltinsTorow, FlattensRowMajorByDefault) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOROW(A1:C2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 6U);
  for (std::uint32_t i = 0; i < 6U; ++i) {
    EXPECT_EQ(v.as_array_cells()[i].as_number(), static_cast<double>(i + 1));
  }
}

TEST(BuiltinsTorow, ScanByColumnFlag) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOROW(A1:C2, 0, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 6U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 4.0);
  EXPECT_EQ(cells[5].as_number(), 6.0);
}

TEST(BuiltinsTorow, EmptyTextCellsStayTextAndAreNotIgnored) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOROW({\"\",1;2,\"\"}, 1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 4U);
  const Value* cells = v.as_array_cells();
  EXPECT_TRUE(IsEmptyText(cells[0]));
  EXPECT_EQ(cells[1].as_number(), 1.0);
  EXPECT_EQ(cells[2].as_number(), 2.0);
  EXPECT_TRUE(IsEmptyText(cells[3]));
}

TEST(BuiltinsTorow, ArrayLiteralErrorsCanBeIgnored) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOROW({#VALUE!,1,#N/A,2}, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 2.0);
}

TEST(BuiltinsTorow, AllArrayLiteralErrorsIgnoredReturnsCalc) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=TOROW({#N/A,#VALUE!}, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(BuiltinsTorow, LargeIgnoreMasksReturnValue) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  for (const std::string_view formula : {"=TOROW(A1:C2,1E100)", "=TOROW(A1:C2,-1E100)"}) {
    parse_arena.reset();
    eval_arena.reset();
    const Value v = EvalUnder(formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

TEST(BuiltinsTorow, FractionalIgnoreMaskTruncatesAndThirdArgumentErrorWins) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  sheet.set_cell_value(0, 1, Value::error(ErrorCode::NA));
  sheet.set_cell_value(0, 2, Value::blank());
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value fractional = EvalUnder("=TOROW(A1:C2,3.9)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(fractional.is_array());
  ASSERT_EQ(fractional.as_array_cols(), 4U);
  EXPECT_EQ(fractional.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(fractional.as_array_cells()[1].as_number(), 4.0);
  EXPECT_EQ(fractional.as_array_cells()[2].as_number(), 5.0);
  EXPECT_EQ(fractional.as_array_cells()[3].as_number(), 6.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value third_error = EvalUnder("=TOROW(A1:C2,1E100,NA())", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(third_error.is_error());
  EXPECT_EQ(third_error.as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// WRAPROWS
// ---------------------------------------------------------------------------

TEST(BuiltinsWraprows, BasicWrapWithDefaultPad) {
  // A1:F1 = {1,2,3,4,5,6,7}; n=7, wrap_count=3 -> 3x3 with one #N/A pad.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 7U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:G1, 3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[2].as_number(), 3.0);
  EXPECT_EQ(cells[3].as_number(), 4.0);
  EXPECT_EQ(cells[5].as_number(), 6.0);
  EXPECT_EQ(cells[6].as_number(), 7.0);
  ASSERT_TRUE(cells[7].is_error());
  EXPECT_EQ(cells[7].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[8].is_error());
  EXPECT_EQ(cells[8].as_error(), ErrorCode::NA);
}

// A blank copied out of a worksheet reference becomes a cell of the derived
// array, so COUNTA sees it. `TOROW` over the same source already promotes
// through `materialise_vector`, which makes it the reference answer.
TEST(BuiltinsWrap, ReferenceBlanksAreCountedAsArrayCells) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  // A1:D1 is intentionally left blank.
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value baseline = EvalUnder("=COUNTA(TOROW(A1:D1))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(baseline.is_number()) << "kind=" << static_cast<int>(baseline.kind());
  EXPECT_EQ(baseline.as_number(), 4.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value by_row = EvalUnder("=COUNTA(WRAPROWS(A1:D1, 2))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(by_row.is_number()) << "kind=" << static_cast<int>(by_row.kind());
  EXPECT_EQ(by_row.as_number(), baseline.as_number());

  parse_arena.reset();
  eval_arena.reset();
  const Value by_col = EvalUnder("=COUNTA(WRAPCOLS(A1:D1, 2))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(by_col.is_number()) << "kind=" << static_cast<int>(by_col.kind());
  EXPECT_EQ(by_col.as_number(), baseline.as_number());
}

// A pad cell is generated by WRAP itself rather than copied from the source,
// so an explicitly blank pad projects to zero at the grid boundary and still
// counts as an occupied array cell — matching EXPAND's pad rule.
TEST(BuiltinsWrap, BlankPadProjectsAtGridBoundary) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 3U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value v = EvalUnder("=WRAPROWS(A1:C1, 2, A99)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  ASSERT_TRUE(v.as_array_cells()[3].is_number());
  EXPECT_EQ(v.as_array_cells()[3].as_number(), 0.0);

  parse_arena.reset();
  eval_arena.reset();
  const Value counta = EvalUnder("=COUNTA(WRAPROWS(A1:C1, 2, A99))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 4.0);
}

TEST(BuiltinsWrap, OmittedPadIsNa) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  for (const char* formula : {"=WRAPROWS({1,2,3},2,)", "=WRAPCOLS({1,2,3},2,)"}) {
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << formula;
    ASSERT_EQ(v.as_array_rows(), 2U) << formula;
    ASSERT_EQ(v.as_array_cols(), 2U) << formula;
    ASSERT_TRUE(v.as_array_cells()[3].is_error()) << formula;
    EXPECT_EQ(v.as_array_cells()[3].as_error(), ErrorCode::NA) << formula;
  }
}

TEST(BuiltinsWraprows, ExactDivisionNoPadding) {
  // 6 cells with wrap_count=3 -> 2x3, no pad cells.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 6U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:F1, 3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 3U);
}

TEST(BuiltinsWraprows, WrapCountExceedingLengthClipsToVectorLength) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 3U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:C1, 10)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 3.0);
}

TEST(BuiltinsWraprows, HugeWrapCountsClipToVectorLength) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 3U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  for (const std::string_view formula : {"=WRAPROWS(A1:C1,4294967296)", "=WRAPROWS(A1:C1,1E100)"}) {
    parse_arena.reset();
    eval_arena.reset();
    const Value v = EvalUnder(formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << formula;
    EXPECT_EQ(v.as_array_rows(), 1U) << formula;
    EXPECT_EQ(v.as_array_cols(), 3U) << formula;
    EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0) << formula;
    EXPECT_EQ(v.as_array_cells()[2].as_number(), 3.0) << formula;
  }
}

TEST(BuiltinsWraprows, HugeWrapCountWithErrorPadClipsToVectorLength) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value v = EvalUnder("=WRAPROWS(A1:A1,1E100,NA())", &parse_arena, &eval_arena, ctx);
  // The error pad is a value; a wrap count past the vector clips, so no pad cell is used.
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
}

TEST(BuiltinsWraprows, ExplicitPadValueIsUsed) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 5U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:E1, 3, 99)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[5].as_number(), 99.0);
}

TEST(BuiltinsWraprows, ColumnVectorIsAllowed) {
  // A column vector (Nx1) is also a 1D vector.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t r = 0; r < 4U; ++r) {
    sheet.set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:A4, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[3].as_number(), 4.0);
}

TEST(BuiltinsWraprows, TwoDimensionalSourceReturnsValue) {
  // A 2D rectangle is rejected by WRAPROWS -> #VALUE!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:C2, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWraprows, ZeroWrapCountReturnsNum) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPROWS(A1:A1, 0)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// WRAPCOLS
// ---------------------------------------------------------------------------

TEST(BuiltinsWrapcols, WrapsIntoColumnMajor) {
  // n=7, wrap_count=3 -> 3x3 with last column padded:
  //   row 0: 1 4 7
  //   row 1: 2 5 #N/A
  //   row 2: 3 6 #N/A
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 7U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPCOLS(A1:G1, 3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 4.0);
  EXPECT_EQ(cells[2].as_number(), 7.0);
  EXPECT_EQ(cells[3].as_number(), 2.0);
  EXPECT_EQ(cells[4].as_number(), 5.0);
  ASSERT_TRUE(cells[5].is_error());
  EXPECT_EQ(cells[5].as_error(), ErrorCode::NA);
  EXPECT_EQ(cells[6].as_number(), 3.0);
  EXPECT_EQ(cells[7].as_number(), 6.0);
  ASSERT_TRUE(cells[8].is_error());
  EXPECT_EQ(cells[8].as_error(), ErrorCode::NA);
}

TEST(BuiltinsWrapcols, ExactDivisionNoPadding) {
  // 6 cells with wrap_count=2 -> 2 rows, 3 cols.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 6U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPCOLS(A1:F1, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  // Column-major fill: col 0 = {1, 2}, col 1 = {3, 4}, col 2 = {5, 6}.
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[1].as_number(), 3.0);
  EXPECT_EQ(cells[2].as_number(), 5.0);
  EXPECT_EQ(cells[3].as_number(), 2.0);
  EXPECT_EQ(cells[4].as_number(), 4.0);
  EXPECT_EQ(cells[5].as_number(), 6.0);
}

TEST(BuiltinsWrapcols, WrapCountExceedingLengthClipsToVectorLength) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 3U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPCOLS(A1:C1, 10)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 3.0);
}

TEST(BuiltinsWrapcols, HugeWrapCountsClipToVectorLength) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 3U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  for (const std::string_view formula : {"=WRAPCOLS(A1:C1,4294967296)", "=WRAPCOLS(A1:C1,1E100)"}) {
    parse_arena.reset();
    eval_arena.reset();
    const Value v = EvalUnder(formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << formula;
    EXPECT_EQ(v.as_array_rows(), 3U) << formula;
    EXPECT_EQ(v.as_array_cols(), 1U) << formula;
    EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0) << formula;
    EXPECT_EQ(v.as_array_cells()[2].as_number(), 3.0) << formula;
  }
}

TEST(BuiltinsWrapcols, HugeWrapCountWithErrorPadClipsToVectorLength) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;

  const Value v = EvalUnder("=WRAPCOLS(A1:A1,1E100,NA())", &parse_arena, &eval_arena, ctx);
  // The error pad is a value; a wrap count past the vector clips, so no pad cell is used.
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
}

TEST(BuiltinsWrapcols, TwoDimensionalSourceReturnsValue) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Populate2x3(sheet);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPCOLS(A1:C2, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWrapcols, WholeColumnRangePopulatedInOneRowIsStillTwoDimensional) {
  // A:C is declared 2D (every row x 3 columns) even though only row 1 is
  // populated; the walked array (1 populated row x 3 cols) must not be
  // misread as a 1D vector just because the populated extent happens to
  // collapse to one row.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(0, 1, Value::number(2));
  sheet.set_cell_value(0, 2, Value::number(3));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPCOLS(A:C, 2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWrapcols, ExplicitPadValueIsUsed) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t c = 0; c < 5U; ++c) {
    sheet.set_cell_value(0, c, Value::number(static_cast<double>(c + 1)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=WRAPCOLS(A1:E1, 3, 0)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  // Cells:
  //   row 0: 1, 4
  //   row 1: 2, 5
  //   row 2: 3, 0  (pad)
  EXPECT_EQ(cells[5].as_number(), 0.0);
}

// An argument read as a reference is evaluated once when it gives an error, a value or an array instead.
TEST(LookupTableEvaluation, AFailingArgumentIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state).with_formula_cell(4U, 4U);
  for (const char* src : {
           "=VLOOKUP(1,IF(COUNTED(),\"a\"+1),1,FALSE)",
           "=HLOOKUP(1,IF(COUNTED(),\"a\"+1),1,FALSE)",
           "=VLOOKUP(1,\"a\"+COUNTED(),1,FALSE)",
           "=HLOOKUP(1,VLOOKUP(1,\"a\"+COUNTED(),1,FALSE)+0,1,FALSE)",
           "=TRIMRANGE(IF(COUNTED(),\"a\"+1))",
           "=CELL(\"address\",IF(COUNTED(),\"a\"+1))",
           "=CELL(\"address\",IF(COUNTED(),1))",
           "=SUBTOTAL(9,IF(COUNTED(),\"a\"+1))",
           "=COUNTIF(IF(COUNTED(),\"a\"+1),1)",
           "=COUNTBLANK(IF(COUNTED(),\"a\"+1))",
           "=ROW(IF(COUNTED(),\"a\"+1))",
           "=AREAS(IF(COUNTED(),\"a\"+1))",
           "=AREAS(IF(COUNTED(),1))",
           "=ISFORMULA(IF(COUNTED(),\"a\"+1))",
           "=ISFORMULA(IF(COUNTED(),1))",
           "=FORMULATEXT(IF(COUNTED(),\"a\"+1))",
           "=OFFSET(IF(COUNTED(),\"a\"+1),0,0)",
           "=N(IF(COUNTED(),\"a\"+1))",
           "=DSUM(IF(COUNTED(),\"a\"+1),1,A1:A2)",
           "=DSUM(A1:C3,IF(COUNTED(),\"a\"+1),A1:C3)",
           "=DSUM(A1:C3,1,IF(COUNTED(),\"a\"+1))",
           "=SHEET(IF(COUNTED(),\"a\"+1))",
           "=AGGREGATE(9,4,A1:A3,IF(COUNTED(),\"a\"+1))",
           "=AGGREGATE(9,4,A1:A3,IF(COUNTED(),1))",
       }) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_error()) << src << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
    EXPECT_EQ(counted.calls, 1) << src;
  }
}

// A criteria range is read for its cells and for the place of a formula in it, yet its argument is evaluated once.
TEST(LookupTableEvaluation, ACriteriaArgumentIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_text(0, 0, "k");
  sheet.set_cell_value(1, 0, Value::number(7.0));
  sheet.set_cell_text(0, 2, "other");
  sheet.set_cell_value(1, 2, Value::number(5.0));
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=DSUM(A1:A2,\"k\",IF(COUNTED(),C1:C2))", &parse_arena, &eval_arena,
                            test::mac_context(wb, wb.sheet(0), state).with_formula_cell(4U, 4U));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 7.0);
  EXPECT_EQ(counted.calls, 1);
}

// INDEX reads the name it picks from once.
TEST(IndexEvaluation, ANameIsEvaluatedOnce) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t r = 0; r < 3U; ++r) {
    sheet.set_cell_value(r, 0, Value::number(r + 1.0));
    sheet.set_cell_value(r, 1, Value::number(r + 11.0));
  }
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Picked", "=IF(COUNTED(),Sheet1!$A$1:$A$3)")));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state).with_formula_cell(4U, 4U);
  struct Case {
    const char* src;
    double expected;
  };
  for (const Case& c : {
           Case{"=INDEX(Picked,2)", 2.0},
           Case{"=SUM(INDEX(Picked,0))", 6.0},
       }) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(c.src, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_number()) << c.src << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.expected) << c.src;
    EXPECT_EQ(counted.calls, 1) << c.src;
  }
}

// A range argument refused for holding an array leaves the criteria read before it as they are.
TEST(ConditionalAggregateEvaluation, ACriterionIsEvaluatedOnceWhenALaterRangeIsRefused) {
  Workbook wb = Workbook::create();
  CountedResult counted;
  HostFunctionSpec spec;
  spec.name = "COUNTED";
  spec.callback = &Counted;
  spec.user_data = &counted;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, wb.sheet(0), state).with_formula_cell(4U, 4U);
  for (const char* src : {
           "=SUMIF(A1:A3,COUNTED(),A1:A3*1)",
           "=AVERAGEIF(A1:A3,COUNTED(),A1:A3*1)",
           "=COUNTIFS(A1:A3,COUNTED(),A1:A3*1,1)",
           "=SUMIFS(B1:B3,A1:A3,COUNTED(),A1:A3*1,1)",
           "=SUMIFS(B1:B3,A1:A3,1,A1:A3*1,COUNTED())",
       }) {
    counted = CountedResult{};
    Arena parse_arena;
    Arena eval_arena;
    (void)EvalUnder(src, &parse_arena, &eval_arena, ctx);
    EXPECT_EQ(counted.calls, 1) << src;
  }
}

// An array or a reference of several cells in pad_with calls WRAPROWS / WRAPCOLS once per element, each call giving its
// top-left value.
TEST(BuiltinsWrap, AnArrayPadLiftsTheCall) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 4, Value::number(7.0));
  wb.sheet(0).set_cell_value(0, 5, Value::number(8.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(9.0));
  for (const std::string name : {"WRAPROWS", "WRAPCOLS"}) {
    struct Row {
      const char* args;
      std::uint32_t rows;
      std::uint32_t cols;
    };
    for (const Row& row :
         {Row{"({1,2,3},2,{7,8})", 1U, 2U}, Row{"({1,2,3},2,{7;8})", 2U, 1U}, Row{"({1,2,3},2,SEQUENCE(1,2))", 1U, 2U},
          Row{"({1,2,3,4},2,{7,8})", 1U, 2U}, Row{"({1,2,3},{2,3},{7,8})", 1U, 2U}, Row{"({1,2,3},2,E1:F1)", 1U, 2U},
          Row{"({1,2,3},2,E1:E2)", 2U, 1U}, Row{"({1,2,3},2,7)", 2U, 2U}}) {
      const std::string formula = "=" + name + row.args;
      const Value v = formulon::test::EvalSourceIn(formula, wb, wb.sheet(0));
      ASSERT_TRUE(v.is_array()) << formula;
      ASSERT_EQ(v.as_array_rows(), row.rows) << formula;
      ASSERT_EQ(v.as_array_cols(), row.cols) << formula;
      if (row.rows * row.cols == 2U) {
        EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0) << formula;
        EXPECT_EQ(v.as_array_cells()[1].as_number(), 1.0) << formula;
      }
    }
  }
}

// A pad_with that is an array (one element included) or a reference of several cells is #VALUE! for the whole EXPAND
// call, needed or not; one cell pads. An array count beside it keeps its shape.
TEST(BuiltinsExpand, PadsWithOneCellOrAValueOnly) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 4, Value::number(7.0));
  wb.sheet(0).set_cell_value(0, 5, Value::number(8.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(9.0));
  for (const char* formula :
       {"=EXPAND({1},1,2,{7,8})", "=EXPAND({1},2,1,{7;8})", "=EXPAND({1,2},1,2,{7,8})", "=EXPAND({1},1,2,{7})",
        "=EXPAND({1},1,2,SEQUENCE(1))", "=EXPAND({1},1,2,E1:F1)", "=EXPAND({1},2,1,E1:E2)", "=EXPAND({1,2},1,2,E1:F1)",
        "=EXPAND({1},1,2,INDEX(E1:F1,1,0))"}) {
    const Value v = formulon::test::EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  const Value lifted = formulon::test::EvalSource("=EXPAND({1},1,{2,3},{7,8})");
  ASSERT_TRUE(lifted.is_array());
  ASSERT_EQ(lifted.as_array_rows(), 1U);
  ASSERT_EQ(lifted.as_array_cols(), 2U);
  EXPECT_TRUE(lifted.as_array_cells()[0].is_error());
  EXPECT_TRUE(lifted.as_array_cells()[1].is_error());
  for (const char* formula : {"=EXPAND({1},1,2,7)", "=EXPAND({1},1,2,E1)"}) {
    const Value scalar = formulon::test::EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(scalar.is_array()) << formula;
    EXPECT_EQ(scalar.as_array_cells()[1].as_number(), 7.0) << formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
