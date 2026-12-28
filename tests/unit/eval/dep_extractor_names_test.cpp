// Dependency extractor tests grouped by dependency source.

#include <algorithm>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "defined_name.h"
#include "dep_extractor_test_helpers.h"
#include "eval/dep_extractor.h"
#include "table.h"
#include "utils/resource_budget.h"
#include "workbook.h"

namespace formulon::eval {
namespace {
using namespace dep_extractor_test_helpers;

TEST(DepExtractor, NameRefWorkbookScopedSingleCell) {
  Workbook wb = Workbook::create();
  // MyName -> =A1, workbook-scoped (local_sheet_id = -1).
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"MyName", "=A1", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("MyName+1", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_FALSE(deps.is_volatile);
  ASSERT_EQ(deps.cell_deps.size(), 1u);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));
}

TEST(DepExtractor, NameRefWorkbookScopedRangeFlattens) {
  Workbook wb = Workbook::create();
  // MyRange -> =A1:B2, workbook-scoped. SUM(MyRange) should flatten to
  // {A1, A2, B1, B2}.
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"MyRange", "=A1:B2", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("SUM(MyRange)", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_FALSE(deps.is_volatile);
  std::vector<CellNodeId> expected = {
      CellNodeId{0U, 0U, 0U},  // A1
      CellNodeId{0U, 0U, 1U},  // B1
      CellNodeId{0U, 1U, 0U},  // A2
      CellNodeId{0U, 1U, 1U},  // B2
  };
  EXPECT_EQ(Sorted(deps.cell_deps), Sorted(expected));
}

TEST(DepExtractor, NameRefIndirectionResolves) {
  Workbook wb = Workbook::create();
  // Name1 -> =Name2, Name2 -> =A1. =Name1 must surface A1 as a dep.
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Name1", "=Name2", -1, false, ""});
  names.push_back(DefinedName{"Name2", "=A1", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("Name1", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_FALSE(deps.is_volatile);
  ASSERT_EQ(deps.cell_deps.size(), 1u);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));
}

TEST(DepExtractor, NameRefSheetScopedBeatsWorkbookScoped) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");  // index 1
  // Foo at workbook scope -> =A1; Foo at sheet 0 -> =B1. From sheet 0 the
  // sheet-scoped definition wins (B1); from sheet 1 the workbook-scoped
  // fallback applies (A1 on sheet 1, since unqualified refs resolve to the
  // current sheet).
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Foo", "=A1", -1, false, ""});
  names.push_back(DefinedName{"Foo", "=B1", 0, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("Foo", arena);
  ASSERT_NE(root, nullptr);

  ExtractedDeps from_sheet0 = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  ASSERT_EQ(from_sheet0.cell_deps.size(), 1u);
  EXPECT_EQ(from_sheet0.cell_deps[0], (CellNodeId{0U, 0U, 1U}));  // B1 on sheet 0

  ExtractedDeps from_sheet1 = extract_deps(*root, CellNodeId{1U, 0U, 0U}, wb);
  ASSERT_EQ(from_sheet1.cell_deps.size(), 1u);
  EXPECT_EQ(from_sheet1.cell_deps[0], (CellNodeId{1U, 0U, 0U}));  // A1 on sheet 1
}

TEST(DepExtractor, NameRefCycleTerminates) {
  Workbook wb = Workbook::create();
  // Loop -> =Loop+1 — self-referential. The walker must not infinite-loop;
  // policy is to break the cycle silently (no deps, no volatility flag).
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Loop", "=Loop+1", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("Loop", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  // The assertion that matters is that the test terminates. Cycle policy:
  // silent skip on re-entry — no deps, not volatile.
  EXPECT_FALSE(deps.is_volatile);
  EXPECT_TRUE(deps.cell_deps.empty());
}

TEST(DepExtractor, NameRefMissingNameIsSilentSkip) {
  Workbook wb = Workbook::create();
  // No defined names registered: =MissingName must not crash and produces
  // an empty dep set.
  Arena arena;
  const parser::AstNode* root = ParseFormula("MissingName", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_FALSE(deps.is_volatile);
  EXPECT_TRUE(deps.cell_deps.empty());
}

TEST(DepExtractor, NameRefVolatileBodyPropagates) {
  Workbook wb = Workbook::create();
  // RandName -> =RAND(). =RandName must propagate volatility.
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"RandName", "=RAND()", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("RandName", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_TRUE(deps.is_volatile);
  EXPECT_TRUE(deps.cell_deps.empty());
}

TEST(DepExtractor, QualifiedBuiltinNameBodyHasNoCellDependencies) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({
      DefinedName{"SUM", "LAMBDA(x,x+100)", 0, false, ""},
      DefinedName{"Region", "Sheet1!SUM(A2)", -1, false, ""},
  });
  Arena arena;
  const parser::AstNode* root = ParseFormula("Region", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_FALSE(deps.is_volatile);
  EXPECT_TRUE(deps.cell_deps.empty());
}

TEST(DepExtractor, NamedLambdaBodyCellsAndVolatilityAreExpandedOnce) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"Named", "LAMBDA(x,x+A1+RAND())", -1, false, ""}});
  Arena arena;
  const parser::AstNode* root = ParseFormula("Named(5)", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_TRUE(deps.is_volatile);
  ASSERT_EQ(deps.cell_deps.size(), 1U);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));  // A1
}

TEST(DepExtractor, NamedLambdaParameterShadowsDefinedName) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({
      DefinedName{"x", "B1", -1, false, ""},
      DefinedName{"F", "LAMBDA(x,x+A1)", -1, false, ""},
  });
  Arena arena;
  const parser::AstNode* root = ParseFormula("F(5)", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  ASSERT_EQ(deps.cell_deps.size(), 1U);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));  // A1, not x -> B1
}

TEST(DepExtractor, NamedLambdaDoesNotInheritCallerLetScope) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({
      DefinedName{"x", "B1", -1, false, ""},
      DefinedName{"F", "LAMBDA(y,y+x)", -1, false, ""},
  });
  Arena arena;
  const parser::AstNode* root = ParseFormula("LET(x,A1,F(1)+x)", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  std::vector<CellNodeId> expected = {
      CellNodeId{0U, 0U, 0U},  // LET initializer A1, read through x
      CellNodeId{0U, 0U, 1U},  // defined x -> B1 inside F
  };
  EXPECT_EQ(Sorted(deps.cell_deps), Sorted(expected));
}

TEST(DepExtractor, NamedLambdaRecursiveBodyIsFinite) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"Factorial", "LAMBDA(n,IF(n<=1,1,n*Factorial(n-1)+A1))", -1, false, ""}});
  Arena arena;
  const parser::AstNode* root = ParseFormula("Factorial(5)", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  ASSERT_EQ(deps.cell_deps.size(), 1U);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));  // A1, one body expansion
}

TEST(DepExtractor, LetBoundLambdaBodyIsExpandedOnCall) {
  Workbook wb = Workbook::create();
  Arena arena;
  const parser::AstNode* root = ParseFormula("LET(f,LAMBDA(x,A1+x),f(1))", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  ASSERT_EQ(deps.cell_deps.size(), 1U);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));  // A1 in invoked body
}

TEST(DepExtractor, ParenthesisedNameCalleeExpandsWhatTheNameDenotes) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"Named", "LAMBDA(x,x+$A$1)", -1, false, ""}});
  Arena arena;
  const parser::AstNode* named = ParseFormula("(Named)(1)", arena);
  ASSERT_NE(named, nullptr);
  EXPECT_EQ(extract_deps(*named, CellNodeId{0U, 0U, 5U}, wb).cell_deps,
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}}));  // Named body A1
  // A LET binding of the same spelling shadows the defined name.
  const parser::AstNode* let = ParseFormula("LET(Named,LAMBDA(x,B1+x),(Named)(2))", arena);
  ASSERT_NE(let, nullptr);
  EXPECT_EQ(extract_deps(*let, CellNodeId{0U, 0U, 5U}, wb).cell_deps,
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 1U}}));  // LET body B1
}

TEST(DepExtractor, ParenthesisedNameCalleeReturnsTheBoundLambdasReference) {
  // The endpoint `(f)(D1)` is the LET lambda's result D1, not the same-spelled defined name's A1.
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"f", "LAMBDA(x,Sheet1!$A$1)", -1, false, ""}});
  Arena arena;
  const parser::AstNode* root = ParseFormula("LET(f,LAMBDA(x,x),SUM((f)(D1):D3))", arena);
  ASSERT_NE(root, nullptr);
  const std::vector<CellNodeId> d1_d3 = {CellNodeId{0U, 0U, 3U}, CellNodeId{0U, 1U, 3U}, CellNodeId{0U, 2U, 3U}};
  EXPECT_EQ(Sorted(extract_deps(*root, CellNodeId{0U, 0U, 5U}, wb).cell_deps), d1_d3);
}

TEST(DepExtractor, NamedLambdaExpansionRestoresCallerLetBindings) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"Named", "LAMBDA(x,x+A1)", -1, false, ""}});
  Arena arena;
  const parser::AstNode* root = ParseFormula("LET(f,LAMBDA(x,B1+x),Named(1)+f(2))", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  std::vector<CellNodeId> expected = {
      CellNodeId{0U, 0U, 0U},  // Named body A1
      CellNodeId{0U, 0U, 1U},  // caller LET lambda body B1
  };
  EXPECT_EQ(Sorted(deps.cell_deps), Sorted(expected));
}

TEST(DepExtractor, BuiltInSpelledCallsKeepTheirVolatilityOverBoundNames) {
  // A call spelled as a built-in calls the built-in, not the defined or LET name of that spelling.
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"NOW", "LAMBDA(x,x+1)", -1, false, ""}});
  Arena arena;
  const parser::AstNode* now_root = ParseFormula("NOW(1)", arena);
  ASSERT_NE(now_root, nullptr);
  EXPECT_TRUE(extract_deps(*now_root, CellNodeId{0U, 0U, 0U}, wb).is_volatile);
  const parser::AstNode* rand_root = ParseFormula("LET(RAND,LAMBDA(x,x),RAND(2))", arena);
  ASSERT_NE(rand_root, nullptr);
  EXPECT_TRUE(extract_deps(*rand_root, CellNodeId{0U, 0U, 0U}, wb).is_volatile);
}

TEST(DepExtractor, NameRefCaseInsensitive) {
  Workbook wb = Workbook::create();
  // Defined name authored as `Foo`; the formula references `foo` (lowercase).
  // Excel resolves names case-insensitively, so the walker must match.
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Foo", "=A1", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("foo+1", arena);
  ASSERT_NE(root, nullptr);
  ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_FALSE(deps.is_volatile);
  ASSERT_EQ(deps.cell_deps.size(), 1u);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));
}

TEST(DepExtractor, LetBindingShadowingIsCaseInsensitive) {
  Workbook wb = Workbook::create();
  // The lexical binding must shadow the workbook name even when the formula
  // uses a different ASCII casing at the read site.
  wb.set_defined_names({DefinedName{"Foo", "C1", -1, false, ""}});

  Arena arena;
  const parser::AstNode* root = ParseFormula("LET(FOO,A1,fOo+B1)", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);

  const std::vector<CellNodeId> expected = {
      CellNodeId{0U, 0U, 0U},  // A1, the LET initializer used by fOo
      CellNodeId{0U, 0U, 1U},  // B1, the independent body reference
  };
  EXPECT_EQ(Sorted(deps.cell_deps), Sorted(expected));
}

TEST(DepExtractor, LambdaParameterShadowingIsCaseInsensitive) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({
      DefinedName{"x", "B1", -1, false, ""},
      DefinedName{"F", "LAMBDA(X,x+A1)", -1, false, ""},
  });

  Arena arena;
  const parser::AstNode* root = ParseFormula("F(5)", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);

  ASSERT_EQ(deps.cell_deps.size(), 1U);
  EXPECT_EQ(deps.cell_deps[0], (CellNodeId{0U, 0U, 0U}));  // A1, not x -> B1
}

std::vector<std::string> NameRecords(const ExtractedDeps& deps) {
  std::vector<std::string> out;
  for (const NameRefKey& key : deps.names) {
    out.push_back(std::to_string(key.scope) + ' ' + key.name);
  }
  std::sort(out.begin(), out.end());
  return out;
}

std::string NameRecord(std::int32_t scope, std::string_view spelling) {
  return std::to_string(scope) + ' ' + name_record_key(spelling);
}

TEST(DepExtractor, RecordsEveryNameLookupWithTheScopesItConsults) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Outer", "=Inner+1", -1, false, ""});
  names.push_back(DefinedName{"Inner", "=A1", -1, false, ""});
  names.push_back(DefinedName{"Local", "=B1", 0, false, ""});
  names.push_back(DefinedName{"Fn", "=LAMBDA(x,x+1)", -1, false, ""});
  wb.set_defined_names(std::move(names));

  Arena arena;
  const parser::AstNode* root = ParseFormula("Outer+Sheet1!Local+Missing+Fn(1)+SUM(A1)+Nope!Name", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{1U, 0U, 0U}, wb);
  std::vector<std::string> expected = {NameRecord(1, "Outer"),   NameRecord(-1, "Outer"),   NameRecord(1, "Inner"),
                                       NameRecord(-1, "Inner"),  NameRecord(0, "Local"),    NameRecord(-1, "Local"),
                                       NameRecord(1, "Missing"), NameRecord(-1, "Missing"), NameRecord(1, "Fn"),
                                       NameRecord(-1, "Fn")};
  std::sort(expected.begin(), expected.end());
  EXPECT_EQ(NameRecords(deps), expected) << "SUM and the unknown-sheet name record nothing";
}

// The records keep the order of the lookups that made them: a called name, a curried callee, a LET-bound call's
// value and a range endpoint's callee, left to right. Lexical and unknown call names record nothing.
TEST(DepExtractor, RecordsCallNameLookupsInWalkOrder) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({
      DefinedName{"Fn", "=LAMBDA(x,x+1)", -1, false, ""},
      DefinedName{"Mk", "=LAMBDA(a,LAMBDA(b,a+b))", -1, false, ""},
      DefinedName{"Curry", "=LAMBDA(a,LAMBDA(b,a+b))", -1, false, ""},
      DefinedName{"Pick", "=LAMBDA(r,r)", -1, false, ""},
  });
  Arena arena;
  const parser::AstNode* root =
      ParseFormula("Fn(1)+Mk(1)(2)+LET(h,Curry(1),h(2))+SUM(A1:Pick(B1))+Missing(1)+LET(g,LAMBDA(x,x),g(1))", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 9U, 9U}, wb);
  std::vector<std::string> records;
  for (const NameRefKey& key : deps.names) {
    records.push_back(std::to_string(key.scope) + ' ' + key.name);
  }
  EXPECT_EQ(records, (std::vector<std::string>{NameRecord(0, "Fn"), NameRecord(-1, "Fn"), NameRecord(0, "Mk"),
                                               NameRecord(-1, "Mk"), NameRecord(0, "Curry"), NameRecord(-1, "Curry"),
                                               NameRecord(0, "Pick"), NameRecord(-1, "Pick")}));
}

TEST(DepExtractor, RecordsASelfBookNameInAnyScope) {
  Workbook wb = Workbook::create();
  Arena arena;
  const parser::AstNode* root = ParseFormula("[0]!Rate", arena);
  ASSERT_NE(root, nullptr);
  const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 0U, 0U}, wb);
  EXPECT_EQ(NameRecords(deps), (std::vector<std::string>{NameRecord(NameRefKey::kAnyScope, "rate")}));
}

TEST(DepExtractor, NameRecordKeyFoldsCase) {
  EXPECT_EQ(name_record_key("Rate"), name_record_key("RATE"));
  EXPECT_NE(name_record_key("Rate"), name_record_key("Rates"));
}

// A built-in taken as a value carries what calling it would, however it is spelled.
TEST(DepExtractor, BuiltinTakenAsValueCarriesItsCallFlags) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({
      DefinedName{"F", "=INDIRECT", -1, false, ""},
      DefinedName{"G", "=RANDBETWEEN", -1, false, ""},
  });
  struct Case {
    const char* formula;
    bool is_volatile;
    bool dynamic;
  };
  const Case cases[] = {
      {"MAP(A1,INDIRECT)", true, true},
      {"MAP(A1,OFFSET)", true, true},
      {"LET(f,INDIRECT,f(A1))", true, true},
      {"F(A1)", true, true},
      {"MAP(A1,CELL)", true, true},
      {"MAP(D1,E1,RANDBETWEEN)", true, false},
      {"MAKEARRAY(1,1,G)", true, false},
      {"BYROW(A1:A2,NOW)", true, false},
      {"MAP(A1,SUM)", false, false},
      {"LET(INDIRECT,LAMBDA(x,x),MAP(A1,INDIRECT))", false, false},
      {"MAP(A1,Sheet1!INDIRECT)", false, false},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    Arena arena;
    const parser::AstNode* root = ParseFormula(c.formula, arena);
    ASSERT_NE(root, nullptr);
    const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 5U, 5U}, wb);
    EXPECT_EQ(deps.is_volatile, c.is_volatile);
    EXPECT_EQ(deps.has_dynamic_reference, c.dynamic);
  }
}

// A bound reference is read where the name is used, in any width or case of its spelling, and hides a defined name.
TEST(DepExtractor, BoundNameMatchesAcrossWidthAndUnicodeCase) {
  Workbook wb = Workbook::create();
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"x", "=C3", -1, false, ""});
  wb.set_defined_names(std::move(names));
  for (const char* formula : {"LET(\xEF\xBD\x98,A1,x+1)", "LET(x,A1,\xEF\xBD\x98+1)", "LAMBDA(\xEF\xBD\x98,x+1)(A1)"}) {
    Arena arena;
    const parser::AstNode* root = ParseFormula(formula, arena);
    ASSERT_NE(root, nullptr) << formula;
    const ExtractedDeps deps = extract_deps(*root, CellNodeId{0U, 5U, 5U}, wb);
    EXPECT_EQ(deps.cell_deps, (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}})) << formula;
    EXPECT_TRUE(deps.names.empty()) << formula;
  }
}

}  // namespace
}  // namespace formulon::eval
