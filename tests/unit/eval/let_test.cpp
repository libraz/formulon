//
// Evaluator tests for the `LET` special form and bare `NameRef` lookup.
// Covers sequential binding, shadowing, error flow, nested LETs, case
// insensitivity, and the base-case `#NAME?` when a name is unbound.

#include <string>
#include <string_view>
#include <vector>

#include "eval/builtin_names.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker_lazy_table.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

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
  return evaluate(*root, eval_arena, default_registry(), test::mac_context());
}

Value EvalSourceWithHost(std::string_view src, ExcelHost host) {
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
  const EvalContext ctx = test::host_context(host);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// ---------------------------------------------------------------------------
// Scalar binding shapes
// ---------------------------------------------------------------------------

TEST(EvalLet, SingleBindingArithmetic) {
  const Value v = EvalSource("=LET(x, 10, x+5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(EvalLet, SequentialBindingsUsePriorScope) {
  // y is defined in terms of x, which is already in scope.
  const Value v = EvalSource("=LET(x, 10, y, x*2, y+1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 21.0);
}

TEST(EvalLet, BodyReferencesFirstBinding) {
  const Value v = EvalSource("=LET(x, 7, x)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(EvalLet, NumericConstantBinding) {
  const Value v = EvalSource("=LET(x, 0, x)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(EvalLet, TextValueBinding) {
  const Value v = EvalSource("=LET(g, \"hello\", UPPER(g))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "HELLO");
}

TEST(EvalLet, BooleanValueBinding) {
  const Value v = EvalSource("=LET(b, TRUE, IF(b, 1, 0))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(EvalLet, FunctionCallOnBoundValue) {
  const Value v = EvalSource("=LET(x, 3, MAX(x, 5))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(EvalHostProfile, WinHostKeepsModernExcel365FunctionsAvailable) {
  Value v = EvalSourceWithHost("=LET(x, 1, x)", ExcelHost::kWin365);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);

  v = EvalSourceWithHost("=LAMBDA(x, x+1)(5)", ExcelHost::kWin365);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);

  v = EvalSourceWithHost("=SEQUENCE(3)", ExcelHost::kWin365);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);

  v = EvalSourceWithHost("=VALUETOTEXT(1)", ExcelHost::kWin365);
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1");

  v = EvalSourceWithHost("=UNIQUE({1;1;2})", ExcelHost::kWin365);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);

  v = EvalSourceWithHost("=TEXTSPLIT(\"a,b\", \",\")", ExcelHost::kWin365);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cols(), 2U);
}

// ---------------------------------------------------------------------------
// Nested LETs
// ---------------------------------------------------------------------------

TEST(EvalLet, NestedLetInBindingExpression) {
  // Inner LET produces 25; outer body adds 1.
  const Value v = EvalSource("=LET(x, LET(y, 5, y*y), x+1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 26.0);
}

TEST(EvalLet, NestedLetInBody) {
  const Value v = EvalSource("=LET(x, 2, LET(y, x+1, y*y))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 9.0);
}

// ---------------------------------------------------------------------------
// Shadowing
// ---------------------------------------------------------------------------

TEST(EvalLet, LaterBindingShadowsEarlier) {
  // Second `x` binds (outer x) + 10 = 11. Body reads the shadowed value.
  const Value v = EvalSource("=LET(x, 1, x, x+10, x)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 11.0);
}

TEST(EvalLet, InnerLetDoesNotLeakOuterScope) {
  // Outer x is shadowed inside the inner LET's body but recovers after.
  const Value v = EvalSource("=LET(x, 1, LET(x, 99, x) + x)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 100.0);
}

// ---------------------------------------------------------------------------
// Case sensitivity
// ---------------------------------------------------------------------------

TEST(EvalLet, NameLookupIsCaseInsensitive) {
  const Value v = EvalSource("=LET(Foo, 3, FOO+1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(EvalLet, ShadowingIsCaseInsensitive) {
  // FOO and foo are the same identifier; the second binding shadows.
  const Value v = EvalSource("=LET(FOO, 1, foo, 9, Foo)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 9.0);
}

// ---------------------------------------------------------------------------
// Error flow
// ---------------------------------------------------------------------------

TEST(EvalLet, BindingErrorIsCatchableInBody) {
  // LET does not short-circuit on a binding initialiser that evaluates to
  // an error -- the error becomes the binding's value and IFERROR in the
  // body can catch it.
  const Value v = EvalSource("=LET(x, 1/0, IFERROR(x, 99))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 99.0);
}

TEST(EvalLet, BindingErrorPropagatesWhenUncaught) {
  const Value v = EvalSource("=LET(x, 1/0, x+1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(EvalLet, ErrorInBodyPropagates) {
  const Value v = EvalSource("=LET(x, 5, x/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// Name-resolution boundary
// ---------------------------------------------------------------------------

TEST(EvalLet, UnboundNameRefIsNameError) {
  // Bare identifier at the top level (no LET in scope, no workbook-level
  // name resolution wired) resolves to #NAME?.
  const Value v = EvalSource("=foo");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(EvalLet, NameOutOfLetScopeIsNameError) {
  // `y` is never bound; the inner reference fails.
  const Value v = EvalSource("=LET(x, 1, y)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(EvalLet, ForwardReferenceBeforeBindingIsNameError) {
  // The body of `x`'s initialiser runs BEFORE y is bound, so `y` is
  // unresolved and the binding value becomes #NAME?. Body then uses x
  // which carries that error forward.
  const Value v = EvalSource("=LET(x, y, y, 2, x)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// ---------------------------------------------------------------------------
// Reference-returning initialisers
// ---------------------------------------------------------------------------

// A1:A10 = 1..10, B1:B10 = 10..100, C1:C10 = 100..1000, D1 = "abc".
Workbook ReferenceFixture() {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10; ++r) {
    const double n = static_cast<double>(r + 1U);
    wb.sheet(0).set_cell_value(r, 0, Value::number(n));
    wb.sheet(0).set_cell_value(r, 1, Value::number(n * 10.0));
    wb.sheet(0).set_cell_value(r, 2, Value::number(n * 100.0));
  }
  wb.sheet(0).set_cell_value(0, 3, Value::text("abc"));
  return wb;
}

Value EvalRef(std::string_view src) {
  const Workbook wb = ReferenceFixture();
  return formulon::test::EvalSourceAt(src, wb, wb.sheet(0), 19, 7);
}

void ExpectNumber(std::string_view src, double expected) {
  const Value v = EvalRef(src);
  ASSERT_TRUE(v.is_number()) << src;
  EXPECT_EQ(v.as_number(), expected) << src;
}

TEST(EvalLetReference, RowOfIndexBinding) {
  ExpectNumber("=LET(r,INDEX(A1:A10,3),ROW(r))", 3.0);
}

TEST(EvalLetReference, ColumnOfIndexColumnBinding) {
  ExpectNumber("=LET(r,INDEX(A1:B10,0,2),COLUMN(r))", 2.0);
}

TEST(EvalLetReference, RowsAndColumnsOfIndexColumnBinding) {
  ExpectNumber("=LET(r,INDEX(A1:B10,0,2),ROWS(r))", 10.0);
  ExpectNumber("=LET(r,INDEX(A1:B10,0,2),COLUMNS(r))", 1.0);
}

TEST(EvalLetReference, IsrefAndAreasOfIndexBinding) {
  const Value isref = EvalRef("=LET(r,INDEX(A1:A10,3),ISREF(r))");
  ASSERT_TRUE(isref.is_boolean());
  EXPECT_TRUE(isref.as_boolean());
  ExpectNumber("=LET(r,INDEX(A1:A10,3),AREAS(r))", 1.0);
}

TEST(EvalLetReference, CellAddressOfXlookupBinding) {
  const Value v = EvalRef("=LET(r,XLOOKUP(3,A1:A10,B1:B10),CELL(\"address\",r))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "$B$3");
}

TEST(EvalLetReference, RangeEndpointFromIndexBinding) {
  ExpectNumber("=LET(r,INDEX(A1:A10,3),SUM(A1:r))", 6.0);
}

TEST(EvalLetReference, IfsAndSwitchBindings) {
  ExpectNumber("=LET(r,IFS(TRUE,B5),ROW(r))", 5.0);
  ExpectNumber("=LET(r,SWITCH(1,1,C3),COLUMN(r))", 3.0);
}

TEST(EvalLetReference, ShadowedBindingResolvesAgainstOuterScope) {
  ExpectNumber("=LET(x,A1:A10,LET(x,INDEX(x,3),ROW(x)))", 3.0);
}

TEST(EvalLetReference, IndexOverArrayLiteralIsNotReference) {
  const Value v = EvalRef("=LET(r,INDEX({1,2,3},2),ISREF(r))");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(EvalLetReference, CellRowOfPlainRefBinding) {
  ExpectNumber("=LET(r,A5,CELL(\"row\",r))", 5.0);
}

TEST(EvalLetReference, MultiCellReferenceCallBindingsAggregate) {
  ExpectNumber("=LET(r,OFFSET(A1,0,0,3,1),SUM(r))", 6.0);
  ExpectNumber("=LET(r,CHOOSE(2,A1:A2,A1:A3),SUM(r))", 6.0);
  ExpectNumber("=LET(r,IF(TRUE,A1:A4,B1:B4),SUM(r))", 10.0);
  ExpectNumber("=LET(r,INDIRECT(\"A1:A5\"),SUM(r))", 15.0);
}

TEST(EvalLetReference, SingleCellTextBindingAggregatesAsReference) {
  // A one-cell reference returned by a call stays a reference, so SUM skips
  // the text in it exactly as `SUM(OFFSET(D1,0,0))` does.
  ExpectNumber("=SUM(OFFSET(D1,0,0))", 0.0);
  ExpectNumber("=LET(r,OFFSET(D1,0,0),SUM(r))", 0.0);
  ExpectNumber("=LET(r,CHOOSE(1,D1),SUM(r))", 0.0);
  ExpectNumber("=LET(r,IF(TRUE,D1),SUM(r))", 0.0);
  ExpectNumber("=LET(r,INDIRECT(\"D1\"),SUM(r))", 0.0);
  ExpectNumber("=LET(r,INDEX(D1:D2,1),SUM(r))", 0.0);
}

TEST(EvalLetReference, SingleCellBindingValueIsScalar) {
  ExpectNumber("=LET(r,INDEX(A1:A10,3),r+1)", 4.0);
  ExpectNumber("=LET(r,OFFSET(A1,4,0),r*2)", 10.0);
}

// An omitted LET value binds a blank.
TEST(EvalLet, OmittedValueBindsBlank) {
  const Value shown = EvalSource("=LET(x,,x)");
  ASSERT_TRUE(shown.is_blank() || shown.is_number()) << shown.debug_to_string();
  if (shown.is_number()) {
    EXPECT_EQ(shown.as_number(), 0.0);
  }
  const Value is_blank = EvalSource("=LET(x,,ISBLANK(x))");
  ASSERT_TRUE(is_blank.is_boolean()) << is_blank.debug_to_string();
  EXPECT_TRUE(is_blank.as_boolean());
  const Value sum = EvalSource("=LET(x,,y,2,x+y)");
  ASSERT_TRUE(sum.is_number()) << sum.debug_to_string();
  EXPECT_EQ(sum.as_number(), 2.0);
}

// ---------------------------------------------------------------------------
// A call spelled as a built-in of the book's host binds the built-in
// ---------------------------------------------------------------------------
// Measured on Mac Excel 16.118: a call whose name is a built-in calls the
// built-in, never a LET, LAMBDA or defined name of that spelling, and is
// stored as a plain function call; a host without the function binds the
// name. Entry spelling, evaluation, the xlsx text and the xlsb tokens agree.

struct CallBindingRow {
  ExcelHost host;
  const char* typed;
  const char* stored;
  double value;
  const char* xlsx_f;  // the <f> text written
};

std::string SheetXml(const std::vector<std::uint8_t>& package) {
  io::ZipReader zip;
  if (!zip.open(io::ByteSpan{package.data(), package.size()}) || !zip.has_entry("xl/worksheets/sheet1.xml")) {
    return {};
  }
  auto bytes = zip.read_entry("xl/worksheets/sheet1.xml");
  return bytes ? std::string(bytes.value().begin(), bytes.value().end()) : std::string();
}

TEST(CallBinding, BuiltInSpellingBindsTheHostsBuiltIn) {
  const CallBindingRow rows[] = {
      {ExcelHost::kMac365, "=LET(Abs,LAMBDA(x,x+1),Abs(-5))", "=LET(Abs,LAMBDA(x,x+1),ABS(-5))", 5.0,
       "_xlfn.LET(_xlpm.Abs,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),ABS(-5))"},
      {ExcelHost::kWin365, "=LET(Abs,LAMBDA(x,x+1),Abs(-5))", "=LET(Abs,LAMBDA(x,x+1),ABS(-5))", 5.0,
       "_xlfn.LET(_xlpm.Abs,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),ABS(-5))"},
      {ExcelHost::kMac365, "=LAMBDA(Abs,Abs(-5))(LAMBDA(x,x+1))", "=LAMBDA(Abs,ABS(-5))(LAMBDA(x,x+1))", 5.0,
       "_xlfn.LAMBDA(_xlpm.Abs,ABS(-5))(_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1))"},
      {ExcelHost::kMac365, "=LET(Len,LAMBDA(x,x+1),Len(-5))", "=LET(Len,LAMBDA(x,x+1),LEN(-5))", 2.0,
       "_xlfn.LET(_xlpm.Len,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),LEN(-5))"},
      {ExcelHost::kMac365, "=LET(foo,LAMBDA(x,x+1),FOO(1))", "=LET(foo,LAMBDA(x,x+1),foo(1))", 2.0,
       "_xlfn.LET(_xlpm.foo,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.foo(1))"},
      {ExcelHost::kMac365, "=LET(FILTERXML,LAMBDA(x,x+1),FILTERXML(1))", "=LET(FILTERXML,LAMBDA(x,x+1),FILTERXML(1))",
       2.0, "_xlfn.LET(_xlpm.FILTERXML,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.FILTERXML(1))"},
      {ExcelHost::kMac365, "=LET(ENCODEURL,LAMBDA(x,x+1),ENCODEURL(1))", "=LET(ENCODEURL,LAMBDA(x,x+1),ENCODEURL(1))",
       2.0, "_xlfn.LET(_xlpm.ENCODEURL,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.ENCODEURL(1))"},
  };
  for (const CallBindingRow& row : rows) {
    SCOPED_TRACE(row.typed);
    Workbook wb = Workbook::create();
    wb.set_excel_profile(ExcelProfile{row.host, ExcelLocale::kEnUS});
    EnteredSpellings spellings;
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(enter_cell_formula(wb, spellings, 0, 0U, 0U, row.typed, &stored, &failure), EntryResult::kStored);
    EXPECT_EQ(stored, row.stored);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0U, 0U, stored)));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    const Value v = wb.sheet(0).resolve_cell_value(0U, 0U);
    ASSERT_TRUE(v.is_number()) << v.debug_to_string();
    EXPECT_EQ(v.as_number(), row.value);

    const auto xlsx = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    EXPECT_NE(SheetXml(xlsx.value()).find(std::string(">") + row.xlsx_f + "</f>"), std::string::npos)
        << SheetXml(xlsx.value());
    auto from_xlsx = io::read_ooxml(io::ByteSpan{xlsx.value().data(), xlsx.value().size()});
    ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
    const Cell* xlsx_cell = from_xlsx.value().workbook.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(xlsx_cell, nullptr);
    EXPECT_EQ(xlsx_cell->formula_text, row.stored);

    const auto xlsb = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    auto loaded = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().data(), xlsb.value().size()}, {});
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    Workbook& back = loaded.value().workbook;
    const Cell* cell = back.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->formula_text, row.stored);
    ASSERT_TRUE(static_cast<bool>(back.recalc(default_registry())));
    const Value again = back.sheet(0).resolve_cell_value(0U, 0U);
    ASSERT_TRUE(again.is_number()) << again.debug_to_string();
    EXPECT_EQ(again.as_number(), row.value);
  }
}

TEST(CallBinding, BuiltInSpellingOfADefinedNameCallsTheBuiltIn) {
  // Mac Excel 16.118: with a defined name Abs = LAMBDA(x,x+1), =Abs(-5) is
  // recased to ABS(-5) and gives 5; a non-call use reads the name.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_en_us_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Abs", "=LAMBDA(x,x+1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Sum", "=5")));
  EnteredSpellings spellings;
  const auto enter = [&](std::uint32_t row, const char* typed) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(enter_cell_formula(wb, spellings, 0, row, 0U, typed, &stored, &failure), EntryResult::kStored) << typed;
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 0U, stored))) << stored;
    return stored;
  };
  EXPECT_EQ(enter(0U, "=Abs(-5)"), "=ABS(-5)");
  EXPECT_EQ(enter(1U, "=Sum(1)"), "=SUM(1)");
  EXPECT_EQ(enter(2U, "=Sum+1"), "=Sum+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 5.0);
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(1U, 0U).as_number(), 1.0);
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(2U, 0U).as_number(), 6.0);
}

TEST(CallBinding, WindowsChecksTheBuiltInsArityOverALetName) {
  // Where the host has the function, the call is the built-in's and its
  // arity applies (Excel refuses If(1), Rand(1) with a LET name If / Rand).
  Workbook wb = Workbook::create();
  wb.set_excel_profile(win_365_en_us_profile());
  EnteredSpellings spellings;
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(
      enter_cell_formula(wb, spellings, 0, 0U, 0U, "=LET(FILTERXML,LAMBDA(x,x+1),FILTERXML(1))", &stored, &failure),
      EntryResult::kRefused);
  EXPECT_EQ(enter_cell_formula(wb, spellings, 0, 0U, 0U, "=LET(Rand,LAMBDA(x,x),Rand(1))", &stored, &failure),
            EntryResult::kRefused);
}

TEST(CallBinding, DispatchAndSpellingAgreeOnWhatIsABuiltIn) {
  // The walker binds a call to a lazy form or a host-present registry entry
  // before any name; entry spelling, dependency extraction and the writers
  // ask `resolve_builtin_function_name`. The two must name the same set.
  // LET and LAMBDA are parsed into their own nodes and never reach dispatch.
  std::vector<std::string> names;
  default_registry().for_each_name(
      [](std::string_view name, void* ctx) { static_cast<std::vector<std::string>*>(ctx)->emplace_back(name); },
      &names);
  for (const char* const* p = lazy_form_names(); *p != nullptr; ++p) {
    names.emplace_back(*p);
  }
  for (const char* other : {"FOO", "Abs2", "x", "ENCODEURL2", "_xlfn"}) {
    names.emplace_back(other);
  }
  for (const ExcelProfile profile : {mac_365_en_us_profile(), win_365_en_us_profile()}) {
    const ScopedEvalProfile scope(profile);
    for (const std::string& name : names) {
      for (const std::string& spelled : {name, strings::to_ascii_lower(name)}) {
        const bool dispatched =
            find_lazy_entry(spelled) != nullptr || lookup_on_current_host(default_registry(), spelled) != nullptr;
        EXPECT_EQ(dispatched, resolve_builtin_function_name(spelled) != nullptr)
            << spelled << " host=" << static_cast<int>(profile.host);
      }
    }
  }
}

// A use binds in any case, width or kana spelling of the name; a file can hold them mixed.
TEST(EvalLet, NamesMatchAcrossWidthAndUnicodeCase) {
  for (const char* formula : {"=LET(\xEF\xBD\x98,7,x)", "=LET(x,7,\xEF\xBD\x98)", "=LET(\xC3\xA4,7,\xC3\x84)",
                              "=LAMBDA(\xC3\xA4,\xC3\x84)(7)", "=LET(\xEF\xBD\x86,LAMBDA(a,a+2),f(5))",
                              "=SUM(MAP({3,4},LAMBDA(\xEF\xBD\x98,x)))", "=LET(x,1,\xEF\xBD\x98,7,x)"}) {
    const Value v = EvalSource(formula);
    ASSERT_TRUE(v.is_number()) << formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 7.0) << formula;
  }
  const Value omitted = EvalSource("=LAMBDA(a,[\xEF\xBD\x98],ISOMITTED(x))(1)");
  ASSERT_TRUE(omitted.is_boolean());
  EXPECT_TRUE(omitted.as_boolean());
}

}  // namespace
}  // namespace eval
}  // namespace formulon
