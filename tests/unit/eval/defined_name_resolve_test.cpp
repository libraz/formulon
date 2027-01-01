//
// Tests for workbook / sheet-scoped defined-name resolution in the
// tree-walk evaluator. Each case builds a workbook with `set_defined_names`,
// parses a formula, and evaluates it against a sheet-bound `EvalContext`.
// The resolution rules mirror `dep_extractor.cpp` (sheet scope wins over
// workbook scope; sheet-scoped names are invisible from other sheets).

#include "eval/defined_name_resolve.h"

#include <algorithm>
#include <chrono>
#include <cstddef>
#include <future>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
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

// Parses `src` and evaluates it against `ctx`. Aborts the test on parse
// failure so callers can assert on the result shape directly.
Value EvalOrDie(std::string_view src, Arena& arena, const EvalContext& ctx) {
  parser::Parser p(src, arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, arena, default_registry(), ctx);
}

// (a) Workbook-scoped constant name: =A1*Rate with Rate=0.1.
TEST(DefinedNameResolve, WorkbookScopeConstant) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(200.0));  // A1
  wb.set_defined_names({DefinedName{"Rate", "0.1", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=A1*Rate", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 20.0);
}

// (b) Sheet scope wins over workbook scope for the same name.
TEST(DefinedNameResolve, SheetScopeOverridesWorkbookScope) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));  // sheet index 0
  wb.set_defined_names({
      DefinedName{"Rate", "0.1", -1, false, ""},  // workbook scope
      DefinedName{"Rate", "0.2", 0, false, ""},   // Sheet1 scope
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Rate", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 0.2);
}

// (c) A sheet-scoped name is invisible from a different sheet (matching the
// dep_extractor rule); resolution falls through to #NAME?.
TEST(DefinedNameResolve, SheetScopedNameInvisibleFromOtherSheet) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");                                            // index 0
  Sheet& s2 = wb.sheet(wb.add_sheet("Sheet2"));                      // index 1
  wb.set_defined_names({DefinedName{"Local", "42", 0, false, ""}});  // Sheet1 scope
  EvalState state;
  EvalContext ctx(wb, s2, state);
  Arena a;
  const Value v = EvalOrDie("=Local", a, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// `Sheet2!Name` reads the name as seen from Sheet2's scope: Sheet2's local
// definition first, then the workbook-scoped one. It is never a LET binding;
// an unknown qualifier is #REF! (as `NoSuchSheet!A1` is) and an undefined
// name #NAME?.
TEST(DefinedNameResolve, SheetQualifiedNameUsesThatSheetsScope) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");    // index 0
  wb.add_sheet("My Sheet");  // index 1
  const Sheet& s1 = wb.sheet(0);
  wb.set_defined_names({
      DefinedName{"Local", "5", 1, false, ""},
      DefinedName{"G", "7", -1, false, ""},
      DefinedName{"G", "9", 1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s1, state);
  struct Case {
    const char* src;
    double want;
  };
  for (const Case& c :
       {Case{"='My Sheet'!Local", 5.0}, Case{"='My Sheet'!G", 9.0}, Case{"=Sheet1!G", 7.0}, Case{"=G", 7.0},
        Case{"=LET(Local, 1, 'My Sheet'!Local)", 5.0}, Case{"=SUM('My Sheet'!Local, Sheet1!G)", 12.0}}) {
    Arena a;
    const Value v = EvalOrDie(c.src, a, ctx);
    ASSERT_TRUE(v.is_number()) << c.src << " -> " << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), c.want) << c.src;
  }
  struct ErrCase {
    const char* src;
    ErrorCode want;
  };
  for (const ErrCase& c : {ErrCase{"=Local", ErrorCode::Name}, ErrCase{"=Sheet1!Local", ErrorCode::Name},
                           ErrCase{"=NoSuchSheet!Local", ErrorCode::Name}}) {
    Arena a;
    const Value v = EvalOrDie(c.src, a, ctx);
    ASSERT_TRUE(v.is_error()) << c.src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), c.want) << c.src;
  }
}

// A context's sheet index is settled once and read again by every name lookup; reading another sheet's names,
// cells and name bodies from a context whose index is already settled leaves each side's index and result intact.
TEST(DefinedNameResolve, CrossSheetNamesKeepEachContextsSheetIndex) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Other");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1, 0, 0, Value::number(4.0))));
  wb.set_defined_names({
      DefinedName{"Cell", "Other!$A$1", 1, false, ""},
      DefinedName{"Via", "ABS(Cell)*Scale", 1, false, ""},
      DefinedName{"Scale", "2", 1, false, ""},
      DefinedName{"Scale", "3", 0, false, ""},
      DefinedName{"G", "10", -1, false, ""},
  });
  EvalState home_state;
  const EvalContext home(wb, wb.sheet(0), home_state);
  EvalState other_state;
  const EvalContext other(wb, wb.sheet(1), other_state);
  ASSERT_EQ(home.current_sheet_index(), std::optional<std::uint32_t>(0U));
  ASSERT_EQ(other.current_sheet_index(), std::optional<std::uint32_t>(1U));
  struct Case {
    const EvalContext* ctx;
    const char* src;
    double want;
  };
  for (const Case& c : {Case{&home, "=Other!Via+Scale", 11.0}, Case{&other, "=Sheet1!Scale+Via", 11.0},
                        Case{&home, "=ABS(Other!Cell)+G", 14.0}, Case{&other, "=ABS(Cell)+Sheet1!Scale", 7.0}}) {
    Arena a;
    const Value v = EvalOrDie(c.src, a, *c.ctx);
    ASSERT_TRUE(v.is_number()) << c.src << " -> " << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), c.want) << c.src;
    EXPECT_EQ(home.current_sheet_index(), std::optional<std::uint32_t>(0U)) << c.src;
    EXPECT_EQ(other.current_sheet_index(), std::optional<std::uint32_t>(1U)) << c.src;
  }
}

// Two definitions spelling the same text in different scopes are distinct:
// one reaching the other through a sheet qualifier is not a cycle.
TEST(DefinedNameResolve, SameTextInOtherScopeIsNotACycle) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  const Sheet& s1 = wb.sheet(0);
  wb.set_defined_names({
      DefinedName{"X", "Sheet2!X+1", 0, false, ""},
      DefinedName{"X", "10", 1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s1, state);
  Arena a;
  const Value v = EvalOrDie("=X", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 11.0);
}

// Workbook-level wiring of a cross-sheet local name: the dependency graph
// sees the cell behind it, a sheet rename rewrites the qualifier, and
// removing the qualifying sheet promotes the referenced name to workbook
// scope, spelled `[0]!Local` (Excel).
TEST(DefinedNameResolve, SheetQualifiedNameRecalcsRenamesAndRemoves) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Local", "Sheet2!$A$1", 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=Sheet2!Local*2")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 6.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 10.0);

  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(1U, "Data 2")));
  EXPECT_EQ(wb.sheet(0).cell_at(0U, 0U)->formula_text, "='Data 2'!Local*2");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 10.0);

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1U)));
  EXPECT_EQ(wb.sheet(0).cell_at(0U, 0U)->formula_text, "=[0]!Local*2");
}

// Values on Mac Excel 365 16.113.2 (ja-JP). Workbook names G = 5
// and Inner = 1; Sheet2-local Inner = 100, Local = Sheet2!$A$1*10 with
// Sheet2!A1 = 2, Outer = Inner+1 and Fn = LAMBDA(x,x*2). A local name's
// body binds its unqualified names in the owning sheet's scope, so
// `Sheet2!Outer` is 101 from either sheet.
class ExcelSheetScopedNames : public ::testing::Test {
 protected:
  void SetUp() override {
    wb_.add_sheet("Sheet1");
    wb_.add_sheet("Sheet2");
    wb_.sheet(1).set_cell_value(0U, 0U, Value::number(2.0));
    wb_.set_defined_names({
        DefinedName{"G", "5", -1, false, ""},
        DefinedName{"Inner", "1", -1, false, ""},
        DefinedName{"Inner", "100", 1, false, ""},
        DefinedName{"Local", "Sheet2!$A$1*10", 1, false, ""},
        DefinedName{"Outer", "Inner+1", 1, false, ""},
        DefinedName{"Fn", "LAMBDA(x,x*2)", 1, false, ""},
    });
  }

  Value Eval(std::size_t sheet, std::string_view src) {
    EvalState state;
    EvalContext ctx(wb_, wb_.sheet(sheet), state);
    return EvalOrDie(src, arena_, ctx);
  }

  Workbook wb_ = Workbook::create_empty();
  Arena arena_;
};

TEST_F(ExcelSheetScopedNames, NumbersFromEitherSheet) {
  struct Case {
    std::size_t sheet;
    const char* src;
    double want;
  };
  for (const Case& c : {Case{0, "=Sheet2!Local", 20.0}, Case{0, "=Sheet2!Outer", 101.0}, Case{0, "=Sheet2!G", 5.0},
                        Case{0, "=Sheet1!G", 5.0}, Case{0, "=Sheet1!Inner", 1.0}, Case{0, "=Sheet2!Fn(3)", 6.0},
                        Case{0, "=Sheet2!Inner", 100.0}, Case{0, "=Inner", 1.0}, Case{1, "=Outer", 101.0},
                        Case{1, "=Fn(3)", 6.0}, Case{1, "=Inner", 100.0}, Case{1, "=Sheet1!Inner", 1.0}}) {
    const Value v = Eval(c.sheet, c.src);
    ASSERT_TRUE(v.is_number()) << c.src << " -> " << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), c.want) << c.src;
  }
}

TEST_F(ExcelSheetScopedNames, UnqualifiedLocalNamesAreInvisibleFromOtherSheet) {
  for (const char* src : {"=Sheet2!Undefined", "=Outer", "=Local"}) {
    const Value v = Eval(0, src);
    ASSERT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << src;
  }
}

TEST_F(ExcelSheetScopedNames, QualifiedFormulaNameIsNotAReference) {
  const Value v = Eval(0, "=ISREF(Sheet2!Local)");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

// `[0]!Name` is Excel's storage form of `Book!Name`. Values on
// Excel 365 (Mac, ja-JP) against files holding the formulas below.
class ExcelSelfBookNames : public ::testing::Test {
 protected:
  void SetUp() override {
    wb_.add_sheet("Sheet1");
    wb_.add_sheet("Sheet2");
    wb_.sheet(0).set_cell_value(9U, 0U, Value::number(3.0));   // A10
    wb_.sheet(0).set_cell_value(10U, 0U, Value::number(4.0));  // A11
    wb_.set_defined_names({
        DefinedName{"Loc", "8", 1, false, ""},
        DefinedName{"Fn", "LAMBDA(x,x*2)", -1, false, ""},
        DefinedName{"G", "100", 0, false, ""},
        DefinedName{"G", "5", -1, false, ""},
        DefinedName{"Loc", "7", 0, false, ""},
        DefinedName{"Rng", "Sheet1!$A$10:$A$11", -1, false, ""},
    });
  }

  Value Eval(std::size_t sheet, std::string_view src) {
    EvalState state;
    EvalContext ctx(wb_, wb_.sheet(sheet), state);
    return EvalOrDie(src, arena_, ctx);
  }

  Workbook wb_ = Workbook::create_empty();
  Arena arena_;
};

TEST_F(ExcelSelfBookNames, Numbers) {
  struct Case {
    std::size_t sheet;
    const char* src;
    double want;
  };
  // `[0]!G` skips Sheet1's local G; with no workbook-scoped `Loc`, `[0]!Loc`
  // is the lowest sheet's local one whatever the definition order.
  for (const Case& c : {Case{0, "=[0]!G", 5.0}, Case{0, "=G", 100.0}, Case{1, "=[0]!G", 5.0},
                        Case{0, "=[0]!Fn(3)", 6.0}, Case{0, "=SUM([0]!Rng)", 7.0}, Case{1, "=ROWS([0]!Rng)", 2.0},
                        Case{1, "=SUM(Sheet1!A10:[0]!Rng)", 7.0}, Case{0, "=[0]!Loc", 7.0}, Case{1, "=[0]!Loc", 7.0}}) {
    const Value v = Eval(c.sheet, c.src);
    ASSERT_TRUE(v.is_number()) << c.src << " -> " << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), c.want) << c.src;
  }
}

TEST_F(ExcelSelfBookNames, UndefinedNameIsNameError) {
  const Value v = Eval(1, "=[0]!Nope");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST_F(ExcelSelfBookNames, NeverALexicalBinding) {
  const Value v = Eval(0, "=LET(G,1,[0]!G)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 5.0);
}

// A LAMBDA built in a local name's body keeps that scope when it runs, and
// a workbook name reached from it inherits the scope rather than the
// calling sheet's.
TEST(DefinedNameResolve, LocalNameBodyScopeReachesLambdaAndWorkbookNames) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.set_defined_names({
      DefinedName{"Inner", "1", -1, false, ""},
      DefinedName{"Inner", "100", 1, false, ""},
      DefinedName{"Scale", "LAMBDA(x,x*Inner)", 1, false, ""},
      DefinedName{"Twice", "Inner*2", -1, false, ""},
      DefinedName{"ViaBook", "Twice+0", 1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, wb.sheet(0), state);
  struct Case {
    const char* src;
    double want;
  };
  for (const Case& c : {Case{"=Sheet2!Scale(2)", 200.0}, Case{"=Sheet2!ViaBook", 200.0}, Case{"=Twice", 2.0}}) {
    Arena a;
    const Value v = EvalOrDie(c.src, a, ctx);
    ASSERT_TRUE(v.is_number()) << c.src << " -> " << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), c.want) << c.src;
  }
}

// The dependency graph follows the same scope evaluation reads: a cell
// behind a name reached through another sheet's local body, and through a
// qualified LAMBDA call, recalculates its dependents.
TEST(DefinedNameResolve, LocalNameBodyScopeDrivesRecalc) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Cell", "Sheet2!$A$1", 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Via", "Cell*3", 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("AddCell", "LAMBDA(x,x+Cell)", 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=Sheet2!Via")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=Sheet2!AddCell(10)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 6.0);
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(1U, 0U).as_number(), 12.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 15.0);
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(1U, 0U).as_number(), 15.0);

  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(1U, "Data 2")));
  EXPECT_EQ(wb.sheet(0).cell_at(1U, 0U)->formula_text, "='Data 2'!AddCell(10)");
  // A called sheet-local LAMBDA is promoted and the call kept, as Excel does.
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1U)));
  EXPECT_EQ(wb.sheet(0).cell_at(1U, 0U)->formula_text, "=[0]!AddCell(10)");
}

// A promoted local's body is read as a name body, where a top-level comma is a union, so the qualified locals it
// reaches through the union are promoted with it.
TEST(DefinedNameResolve, RemovedSheetPromotesTheLocalsAUnionBodyReaches) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("LocalB", "Sheet2!$B$1", 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("LocalA", "Sheet2!$A$1,Sheet2!LocalB", 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=AREAS(Sheet2!LocalA)")));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1U)));
  const auto book_scoped = [&wb](std::string_view name) {
    return std::any_of(wb.defined_names().begin(), wb.defined_names().end(),
                       [name](const DefinedName& entry) { return entry.name == name && entry.local_sheet_id == -1; });
  };
  EXPECT_TRUE(book_scoped("LocalA"));
  EXPECT_TRUE(book_scoped("LocalB"));
}

// A conditional format threshold that names a removed sheet's local keeps it, as a rule formula does.
TEST(DefinedNameResolve, RemovedSheetPromotesALocalAConditionalFormatThresholdNames) {
  for (const bool in_threshold : {false, true}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.add_sheet("Sheet2");
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Limit", "Sheet2!$A$1", 1)));
    cf::ConditionalFormat format;
    cf::CFCellRange range;
    range.first = CellAddress{0U, 0U};
    range.last = CellAddress{2U, 0U};
    format.sqref.push_back(range);
    cf::CFRule rule;
    rule.priority = 1;
    if (in_threshold) {
      rule.type = cf::RuleType::DataBar;
      cf::DataBarSpec bar;
      bar.min = cf::CfValueObject{cf::CfvoType::Min, "", true};
      bar.max = cf::CfValueObject{cf::CfvoType::Formula, "Sheet2!Limit", true};
      rule.data_bar = std::move(bar);
    } else {
      rule.type = cf::RuleType::Expression;
      rule.formula1 = "A1>Sheet2!Limit";
    }
    format.rules.push_back(std::move(rule));
    wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));

    ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1U)));
    SCOPED_TRACE(in_threshold ? "threshold" : "rule formula");
    EXPECT_TRUE(std::any_of(wb.defined_names().begin(), wb.defined_names().end(), [](const DefinedName& entry) {
      return entry.name == "Limit" && entry.local_sheet_id == -1;
    }));
  }
}

// (c') The same sheet-scoped name resolves on its owning sheet.
TEST(DefinedNameResolve, SheetScopedNameVisibleOnOwningSheet) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");  // index 0
  wb.add_sheet("Sheet2");
  // Fetch the sheet reference only after every add_sheet: add_sheet may
  // reallocate the internal sheets vector and invalidate earlier references.
  const Sheet& s1 = wb.sheet(0);
  wb.set_defined_names({DefinedName{"Local", "42", 0, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s1, state);
  Arena a;
  const Value v = EvalOrDie("=Local", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 42.0);
}

// (d) Reference-type definition (=Sheet1!$A$1) evaluates through the cell and
// follows the cell's value on re-evaluation.
TEST(DefinedNameResolve, ReferenceDefinitionFollowsCellValue) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(5.0));  // A1
  wb.set_defined_names({DefinedName{"Ref", "Sheet1!$A$1", -1, false, ""}});
  {
    EvalState state;
    EvalContext ctx(wb, s, state);
    Arena a;
    const Value v = EvalOrDie("=Ref*2", a, ctx);
    ASSERT_TRUE(v.is_number()) << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), 10.0);
  }
  // Change the underlying cell and re-evaluate: the name tracks it.
  s.set_cell_value(0U, 0U, Value::number(7.0));
  {
    EvalState state;
    EvalContext ctx(wb, s, state);
    Arena a;
    const Value v = EvalOrDie("=Ref*2", a, ctx);
    ASSERT_TRUE(v.is_number()) << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), 14.0);
  }
}

// (e) Formula-type definition (=A1*2) evaluates against the current sheet.
TEST(DefinedNameResolve, FormulaDefinitionEvaluates) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(6.0));  // A1
  wb.set_defined_names({DefinedName{"Doubled", "A1*2", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Doubled+1", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 13.0);
}

// (f) An undefined name is #NAME?.
TEST(DefinedNameResolve, UndefinedNameIsNameError) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Nonexistent", a, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// (g) A directly circular definition surfaces #REF! without hanging.
TEST(DefinedNameResolve, CircularDefinitionDoesNotHang) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"Loop", "Loop+1", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Loop", a, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// (g') A mutually recursive pair (A=B, B=A) also terminates with #REF!.
TEST(DefinedNameResolve, MutualCycleDoesNotHang) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({
      DefinedName{"AName", "BName", -1, false, ""},
      DefinedName{"BName", "AName", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=AName", a, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// (h) A LET binding shadows a defined name of the same identifier.
TEST(DefinedNameResolve, LetBindingShadowsDefinedName) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"Rate", "0.1", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=LET(Rate, 2, Rate)", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 2.0);
}

// A nested defined name (name references another name) resolves transitively.
TEST(DefinedNameResolve, NestedNameResolvesTransitively) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({
      DefinedName{"Base", "10", -1, false, ""},
      DefinedName{"Derived", "Base*3", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Derived", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 30.0);
}

// A workbook-scoped range name expands to its full shape inside a range-aware
// aggregator instead of collapsing to its top-left cell.
TEST(DefinedNameResolve, RangeNameExpandsInAggregators) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(10.0));  // A1
  s.set_cell_value(1U, 0U, Value::number(20.0));  // A2
  s.set_cell_value(2U, 0U, Value::number(30.0));  // A3
  s.set_cell_value(3U, 0U, Value::number(40.0));  // A4
  s.set_cell_value(4U, 0U, Value::number(50.0));  // A5
  wb.set_defined_names({DefinedName{"MyRange", "Sheet1!$A$1:$A$5", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value sum = EvalOrDie("=SUM(MyRange)", a, ctx);
  ASSERT_TRUE(sum.is_number()) << sum.debug_to_string();
  EXPECT_DOUBLE_EQ(sum.as_number(), 150.0);
  const Value count = EvalOrDie("=COUNT(MyRange)", a, ctx);
  ASSERT_TRUE(count.is_number()) << count.debug_to_string();
  EXPECT_DOUBLE_EQ(count.as_number(), 5.0);
  const Value avg = EvalOrDie("=AVERAGE(MyRange)", a, ctx);
  ASSERT_TRUE(avg.is_number()) << avg.debug_to_string();
  EXPECT_DOUBLE_EQ(avg.as_number(), 30.0);
}

// A sheet-scoped range name expands the same way on its owning sheet.
TEST(DefinedNameResolve, SheetScopedRangeNameExpands) {
  Workbook wb = Workbook::create_empty();
  Sheet& s1 = wb.sheet(wb.add_sheet("Sheet1"));   // index 0
  s1.set_cell_value(0U, 0U, Value::number(1.0));  // A1
  s1.set_cell_value(1U, 0U, Value::number(2.0));  // A2
  s1.set_cell_value(2U, 0U, Value::number(3.0));  // A3
  wb.set_defined_names({DefinedName{"LocalRange", "Sheet1!$A$1:$A$3", 0, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s1, state);
  Arena a;
  const Value sum = EvalOrDie("=SUM(LocalRange)", a, ctx);
  ASSERT_TRUE(sum.is_number()) << sum.debug_to_string();
  EXPECT_DOUBLE_EQ(sum.as_number(), 6.0);
}

// Regression guard: a single-cell reference name stays scalar (does not become
// a 1x1 array via the range-shaped path).
TEST(DefinedNameResolve, SingleCellNameStaysScalar) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(7.0));  // A1
  wb.set_defined_names({DefinedName{"Cell", "Sheet1!$A$1", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Cell", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 7.0);
}

// A workbook-defined LAMBDA is callable through the ordinary `Name(args)`
// syntax. The authored name and call lexeme are matched case-insensitively,
// and the body executes in the caller's workbook context.
TEST(DefinedNameResolve, WorkbookNamedLambdaCallIsCaseInsensitive) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(10.0));  // A1
  wb.set_defined_names({DefinedName{"AddA1", "LAMBDA(x,x+A1)", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=adda1(5)", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 15.0);
}

// The parser recognises the `_xlfn.` storage prefix on LET / LAMBDA
// directly (defence in depth on top of `parser::strip_storage_prefixes` at the
// defined-names ingestion point tested in `DefinedNamesReader`). These two
// cases construct `DefinedName` with the raw, un-normalised storage
// spelling to exercise that parser-level recognition in isolation.
TEST(DefinedNameResolve, XlfnPrefixedLambdaDefinedNameEvaluates) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"Doubler", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Doubler(21)", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 42.0);
}

TEST(DefinedNameResolve, XlfnPrefixedLetDefinedNameEvaluates) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"Doubled", "_xlfn.LET(_xlpm.x,21,_xlpm.x*2)", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Doubled", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 42.0);
}

TEST(DefinedNameResolve, SheetNamedLambdaShadowsWorkbookLambda) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  const Sheet& s1 = wb.sheet(0);
  const Sheet& s2 = wb.sheet(1);
  wb.set_defined_names({
      DefinedName{"Adder", "LAMBDA(x,x+1)", -1, false, ""},
      DefinedName{"ADDER", "LAMBDA(x,x+10)", 0, false, ""},
  });

  EvalState state1;
  EvalContext ctx1(wb, s1, state1);
  Arena a1;
  const Value local = EvalOrDie("=Adder(2)", a1, ctx1);
  ASSERT_TRUE(local.is_number()) << local.debug_to_string();
  EXPECT_DOUBLE_EQ(local.as_number(), 12.0);

  EvalState state2;
  EvalContext ctx2(wb, s2, state2);
  Arena a2;
  const Value global = EvalOrDie("=aDdEr(2)", a2, ctx2);
  ASSERT_TRUE(global.is_number()) << global.debug_to_string();
  EXPECT_DOUBLE_EQ(global.as_number(), 3.0);
}

TEST(DefinedNameResolve, ParenthesisedNameCallsItsLambda) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"Fn", "LAMBDA(x,x+1)", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=(Fn)(1)", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 2.0);
}

TEST(DefinedNameResolve, LexicalLambdaShadowsDefinedLambda) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"f", "LAMBDA(x,x+100)", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=LET(F,LAMBDA(x,x+1),f(2))", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 3.0);
}

TEST(DefinedNameResolve, NamedLambdaNonLambdaAndArityErrors) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({
      DefinedName{"Constant", "7", -1, false, ""},
      DefinedName{"Pair", "LAMBDA(x,y,x+y)", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);

  Arena non_lambda_arena;
  const Value non_lambda = EvalOrDie("=Constant(2)", non_lambda_arena, ctx);
  ASSERT_TRUE(non_lambda.is_error());
  EXPECT_EQ(non_lambda.as_error(), ErrorCode::Value);

  Arena arity_arena;
  const Value wrong_arity = EvalOrDie("=Pair(1)", arity_arena, ctx);
  ASSERT_TRUE(wrong_arity.is_error());
  EXPECT_EQ(wrong_arity.as_error(), ErrorCode::Value);
}

TEST(DefinedNameResolve, NamedLambdaParseFailureIsNameError) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({DefinedName{"Broken", "LAMBDA(x,x+)", -1, false, ""}});
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Broken(1)", a, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(DefinedNameResolve, QualifiedBuiltinInBodyIsEntryError) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  wb.set_defined_names({
      DefinedName{"SUM", "LAMBDA(x,x+100)", 0, false, ""},
      DefinedName{"Bad", "Sheet1!SUM(7)", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=Bad", a, ctx);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(DefinedNameResolve, NamedLambdaSupportsNamedRecursion) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({
      DefinedName{"Fact", "LAMBDA(n,IF(n<=1,1,n*Fact(n-1)))", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=fact(5)", a, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_DOUBLE_EQ(v.as_number(), 120.0);
}

TEST(DefinedNameResolve, NamedLambdaRunawayRecursionHitsNumCap) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  wb.set_defined_names({
      DefinedName{"LoopFn", "LAMBDA(n,LoopFn(n+1))", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  Arena a;
  const Value v = EvalOrDie("=loopfn(0)", a, ctx);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DefinedNameResolve, HiddenMutationWaitsForConcurrentWorkbookMutation) {
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve, so the callback runs once.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Rate", "=1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1/2")));
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 2U;
  wb.set_iterative_options(options);
  struct ProgressState {
    Workbook* workbook;
    std::future<Expected<void, Error>> update;
    std::future_status while_calculating = std::future_status::deferred;
    bool called = false;
  } state{&wb, {}, std::future_status::deferred, false};
  wb.set_iterative_progress(
      [](std::uint32_t, double, std::uint32_t, void* data) {
        auto& progress = *static_cast<ProgressState*>(data);
        progress.called = true;
        std::promise<void> started;
        auto entered = started.get_future();
        progress.update = std::async(std::launch::async, [&] {
          started.set_value();
          return progress.workbook->set_defined_name_hidden("Rate", -1, true);
        });
        entered.wait();
        // Recalc holds the engine lock throughout this callback.
        progress.while_calculating = progress.update.wait_for(std::chrono::milliseconds(50));
        return false;
      },
      &state);
  const auto recalculated = wb.recalc(default_registry());
  wb.set_iterative_progress(nullptr, nullptr);
  ASSERT_TRUE(static_cast<bool>(recalculated));
  ASSERT_TRUE(state.called);
  EXPECT_EQ(state.while_calculating, std::future_status::timeout);
  const auto result = state.update.get();
  ASSERT_TRUE(static_cast<bool>(result));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  EXPECT_TRUE(wb.defined_names()[0].hidden);
}

TEST(DefinedNameResolve, RefusalContextNamesTheScope) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  const auto workbook_scope = wb.set_defined_name_hidden("Missing", -1, true);
  ASSERT_FALSE(static_cast<bool>(workbook_scope));
  EXPECT_EQ(workbook_scope.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_NE(workbook_scope.error().context().find("scope=workbook"), std::string::npos);
  const auto sheet_scope = wb.set_defined_name_comment("Missing", 0, "note");
  ASSERT_FALSE(static_cast<bool>(sheet_scope));
  EXPECT_NE(sheet_scope.error().context().find("scope=0"), std::string::npos);
  const auto out_of_range = wb.set_defined_name_scoped("Rate", "0.1", 5);
  ASSERT_FALSE(static_cast<bool>(out_of_range));
  EXPECT_EQ(out_of_range.error().code, FormulonErrorCode::kSheetIndexOutOfRange);
  EXPECT_NE(out_of_range.error().context().find("scope=5"), std::string::npos);
}

// A name bound to a reference is that reference in every reference-aware
// aggregator: text and booleans in its cells are skipped as range cells are,
// not refused as written arguments. A name bound to a value stays a value.
TEST(DefinedNameResolve, NameBoundToReferenceAggregatesAsTheReference) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 10U, Value::text("text"));   // K1
  s.set_cell_value(1U, 10U, Value::boolean(true));  // K2
  s.set_cell_value(0U, 11U, Value::number(10.0));   // L1
  s.set_cell_value(1U, 11U, Value::text("20"));     // L2
  wb.set_defined_names({
      DefinedName{"TextCell", "Sheet1!$K$1", -1, false, ""},
      DefinedName{"BoolCell", "Sheet1!$K$2", -1, false, ""},
      DefinedName{"Mixed", "Sheet1!$K$1:$L$2", -1, false, ""},
      DefinedName{"LocalText", "Sheet1!$K$1", 0, false, ""},
      DefinedName{"TextValue", "\"text\"", -1, false, ""},
  });
  EvalState state;
  EvalContext ctx(wb, s, state);
  const char* const fns[] = {"MAX",  "MIN",  "SUM",      "AVERAGE", "PRODUCT", "COUNT",    "COUNTA",
                             "MAXA", "MINA", "AVERAGEA", "AND",     "OR",      "PERCENTOF"};
  const struct {
    const char* name;
    const char* ref;
  } pairs[] = {{"TextCell", "$K$1"}, {"BoolCell", "$K$2"}, {"Mixed", "$K$1:$L$2"}, {"LocalText", "$K$1"}};
  for (const char* fn : fns) {
    for (const auto& pair : pairs) {
      const std::string tail = std::string_view(fn) == "PERCENTOF" ? ",10)" : ")";
      const std::string via_name = std::string("=") + fn + "(" + pair.name + tail;
      const std::string via_ref = std::string("=") + fn + "(" + pair.ref + tail;
      Arena a;
      const Value by_name = EvalOrDie(via_name, a, ctx);
      const Value by_ref = EvalOrDie(via_ref, a, ctx);
      EXPECT_EQ(by_name, by_ref) << via_name << " " << by_name.debug_to_string() << " vs " << by_ref.debug_to_string();
    }
  }
  struct Case {
    const char* src;
    Value want;
  };
  for (const Case& c :
       {Case{"=MAX(TextCell)", Value::number(0.0)}, Case{"=MIN(LocalText,3)", Value::number(3.0)},
        Case{"=COUNTA(TextCell)", Value::number(1.0)}, Case{"=MAXA(BoolCell)", Value::number(1.0)},
        Case{"=SUM(Mixed)", Value::number(10.0)}, Case{"=MAX(TextValue)", Value::error(ErrorCode::Value)},
        Case{"=COUNTA(TextValue)", Value::number(1.0)}}) {
    Arena a;
    EXPECT_EQ(EvalOrDie(c.src, a, ctx), c.want) << c.src;
  }
}

// A name body Excel stores as a bare union (`Sheet1!$A$1,Sheet1!$B$1`) is a
// multi-area reference, as the parenthesised form is.
TEST(DefinedNameResolve, AreasOfAnUndefinedNameIsNameError) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=AREAS(Undefined)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value v = wb.sheet(0).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(DefinedNameResolve, BareUnionBodyIsAMultiAreaReference) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(4.0))));  // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(6.0))));  // B1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(8.0))));  // A2
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("u", "Sheet1!$A$1,Sheet1!$B$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("uthree", "Sheet1!$A$1,Sheet1!$B$1,Sheet1!$A$2")));
  const std::vector<std::pair<std::string, double>> numbers = {{"=SUM(u)", 10.0},
                                                               {"=AREAS(u)", 2.0},
                                                               {"=SUM(uthree)", 18.0},
                                                               {"=AREAS(uthree)", 3.0},
                                                               {"=INDEX(uthree,1,1,3)", 8.0},
                                                               {"=INDEX(u,1,1,2)", 6.0},
                                                               {"=INDEX(u,1,1)", 4.0}};
  std::uint32_t row = 10U;
  for (const auto& [formula, want] : numbers) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, 4U, formula))) << formula;
  }
  for (const char* formula : {"=CONCAT(u)", "=GCD(u)", "=TEXTJOIN(\",\",TRUE,u)"}) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, 4U, formula))) << formula;
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 4U, "=ROWS(uthree)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  row = 10U;
  for (const auto& [formula, want] : numbers) {
    const Value v = wb.sheet(0).resolve_cell_value(row++, 4U);
    ASSERT_TRUE(v.is_number()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), want) << formula;
  }
  for (const char* formula : {"=CONCAT(u)", "=GCD(u)", "=TEXTJOIN(\",\",TRUE,u)"}) {
    const Value v = wb.sheet(0).resolve_cell_value(row++, 4U);
    ASSERT_TRUE(v.is_error()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  // A union has no single shape.
  const Value rows = wb.sheet(0).resolve_cell_value(row, 4U);
  ASSERT_TRUE(rows.is_error()) << rows.debug_to_string();
  EXPECT_EQ(rows.as_error(), ErrorCode::Ref);

  // Each area is a dependency: a change in one recalculates the sum.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(16.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(10U, 4U).as_number(), 20.0);

  // A row inserted above moves both areas, and the body stays a bare union.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
  for (const DefinedName& name : wb.defined_names()) {
    if (name.name == "u") {
      EXPECT_EQ(name.formula, "Sheet1!$A$2,Sheet1!$B$2");
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(11U, 4U).as_number(), 20.0);
}

TEST(DefinedNameResolve, CrossSheetUnionBodyIsNotAReference) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(4.0))));  // Sheet1!A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 1U, Value::number(5.0))));  // Sheet2!B1
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("m", "Sheet1!$A$1,Sheet2!$B$1")));
  const char* const errors[] = {"=SUM(m)", "=AREAS(m)", "=INDEX(m,1,1,2)", "=ROWS(m)"};
  std::uint32_t row = 10U;
  for (const char* formula : errors) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, 4U, formula))) << formula;
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 4U, "=ISREF(m)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  row = 10U;
  for (const char* formula : errors) {
    const Value v = wb.sheet(0).resolve_cell_value(row++, 4U);
    ASSERT_TRUE(v.is_error()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  const Value isref = wb.sheet(0).resolve_cell_value(row, 4U);
  ASSERT_TRUE(isref.is_boolean());
  EXPECT_FALSE(isref.as_boolean());
}

}  // namespace
}  // namespace eval
}  // namespace formulon
