// Shared-formula groups made at load: declared groups shrink to their members, and the other formula cells are cut
// row-major into rectangles of one formula up to a relative reference, six cells or more becoming a group, as Excel
// groups a book it opens.

#include "io/shared_formula_groups.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/sheet_reader.h"
#include "merge_range.h"
#include "parser/func_id_table.h"
#include "parser/parser.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

using Cells = std::vector<std::pair<std::uint32_t, std::uint32_t>>;

std::string ColumnName(std::uint32_t col) {
  std::string name;
  for (std::uint32_t n = col + 1U; n != 0U; n = (n - 1U) / 26U) {
    name.insert(name.begin(), static_cast<char>('A' + (n - 1U) % 26U));
  }
  return name;
}

// `pattern` with `{c}` / `{c+1}` replaced by the cell's column (and the next), `{r}` / `{r+1}` by its 1-based row (and
// the next).
std::string Spell(std::string pattern, std::uint32_t row, std::uint32_t col) {
  const std::pair<std::string, std::string> fields[] = {{"{c+1}", ColumnName(col + 1U)},
                                                        {"{c}", ColumnName(col)},
                                                        {"{r+1}", std::to_string(row + 2U)},
                                                        {"{r}", std::to_string(row + 1U)}};
  for (const auto& [field, text] : fields) {
    for (std::size_t at = pattern.find(field); at != std::string::npos; at = pattern.find(field, at + text.size())) {
      pattern.replace(at, field.size(), text);
    }
  }
  return pattern;
}

Cells Rect(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col) {
  Cells cells;
  for (std::uint32_t row = first_row; row <= last_row; ++row) {
    for (std::uint32_t col = first_col; col <= last_col; ++col) {
      cells.emplace_back(row, col);
    }
  }
  return cells;
}

void Enter(Sheet& sheet, const Cells& cells, const std::string& pattern) {
  for (const auto& [row, col] : cells) {
    sheet.set_cell_formula(row, col, Spell(pattern, row, col));
  }
}

void Declare(Sheet& sheet, const MergeRange& ref, const Cells& members) {
  sheet.mutable_shared_formula_groups().push_back(SharedFormulaGroup{ref});
  for (const auto& [row, col] : members) {
    sheet.set_cell_shared_formula_member(row, col);
  }
}

std::vector<MergeRange> Refs(const Sheet& sheet) {
  std::vector<MergeRange> refs;
  for (const SharedFormulaGroup& group : sheet.shared_formula_groups()) {
    refs.push_back(group.ref);
  }
  return refs;
}

bool Member(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = sheet.cell_at(row, col);
  return cell != nullptr && cell->shared_formula_member;
}

// The groups `pattern` entered over `cells` of a fresh sheet makes, after the pass ran twice.
std::vector<MergeRange> GroupsOf(const Cells& cells, const std::string& pattern) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  Enter(sheet, cells, pattern);
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
  const std::vector<MergeRange> once = Refs(sheet);
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
  EXPECT_EQ(Refs(sheet), once) << pattern;
  return once;
}

TEST(SharedFormulaGroups, SixCellsOfOneFormulaGroup) {
  EXPECT_EQ(GroupsOf(Rect(1, 3, 6, 3), "=A{r}*10"), (std::vector<MergeRange>{{1, 3, 6, 3}}));
  EXPECT_EQ(GroupsOf(Rect(1, 3, 2, 5), "=$A{r}*10"), (std::vector<MergeRange>{{1, 3, 2, 5}}));
  EXPECT_EQ(GroupsOf(Rect(1, 3, 1, 8), "={c}1+1"), (std::vector<MergeRange>{{1, 3, 1, 8}}));
}

TEST(SharedFormulaGroups, FiveCellsStaySingle) {
  EXPECT_TRUE(GroupsOf(Rect(1, 3, 5, 3), "=A{r}*10").empty());
}

TEST(SharedFormulaGroups, TheCutIsRowMajorRightThenDown) {
  // An L of six: the top row is cut three wide, so neither part reaches six.
  Cells l_shape = Rect(1, 3, 1, 5);
  for (const auto& cell : Rect(2, 3, 3, 3)) {
    l_shape.push_back(cell);
  }
  l_shape.emplace_back(4, 3);
  EXPECT_TRUE(GroupsOf(l_shape, "=$A{r}*10").empty());

  // Two full rows then a longer one: the rectangle stops at the rows it fills, and the tail row is cut on its own.
  Cells cells = Rect(1, 3, 2, 5);
  for (const auto& cell : Rect(3, 3, 3, 9)) {
    cells.push_back(cell);
  }
  EXPECT_EQ(GroupsOf(cells, "=$A{r}*10"), (std::vector<MergeRange>{{1, 3, 3, 5}}));
}

TEST(SharedFormulaGroups, AValueSplitsARun) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  Enter(sheet, Rect(0, 3, 12, 3), "=A{r}*10");
  sheet.set_cell_value(6, 3, Value::number(5));
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
  EXPECT_EQ(Refs(sheet), (std::vector<MergeRange>{{0, 3, 5, 3}, {7, 3, 12, 3}}));
  EXPECT_FALSE(Member(sheet, 6, 3));
}

TEST(SharedFormulaGroups, WhitespaceMakesAnotherFormula) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  Enter(sheet, Rect(0, 3, 5, 3), "=A{r}*10");
  sheet.set_cell_formula(3, 3, "=A4 *10");
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
  EXPECT_TRUE(Refs(sheet).empty());
}

TEST(SharedFormulaGroups, DeclaredGroupsShrinkToTheirMembersAndNeverTakeFreeCells) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  Enter(sheet, Rect(1, 3, 9, 3), "=A{r}*10");
  // D2:D4 declared over D1:F5, D5:D10 free beside it; a declared group with no member left goes.
  Declare(sheet, MergeRange{0, 3, 4, 5}, Rect(1, 3, 3, 3));
  Declare(sheet, MergeRange{20, 3, 22, 3}, {});
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
  EXPECT_EQ(Refs(sheet), (std::vector<MergeRange>{{1, 3, 3, 3}, {4, 3, 9, 3}}));
  for (std::uint32_t row = 1; row <= 9U; ++row) {
    EXPECT_TRUE(Member(sheet, row, 3)) << row;
  }

  // Three free cells beside a declared group of the same formula stay single.
  Workbook other = Workbook::create_empty();
  Sheet& beside = other.sheet(other.add_sheet("Sheet1"));
  Enter(beside, Rect(1, 3, 6, 3), "=A{r}*10");
  Declare(beside, MergeRange{1, 3, 3, 3}, Rect(1, 3, 3, 3));
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(beside)));
  EXPECT_EQ(Refs(beside), (std::vector<MergeRange>{{1, 3, 3, 3}}));
  EXPECT_FALSE(Member(beside, 4, 3));
}

TEST(SharedFormulaGroups, DeclaredGroupsNeverMerge) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  Enter(sheet, Rect(1, 3, 6, 3), "=A{r}*10");
  Declare(sheet, MergeRange{1, 3, 3, 3}, Rect(1, 3, 3, 3));
  Declare(sheet, MergeRange{4, 3, 6, 3}, Rect(4, 3, 6, 3));
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
  EXPECT_EQ(Refs(sheet), (std::vector<MergeRange>{{1, 3, 3, 3}, {4, 3, 6, 3}}));
}

TEST(SharedFormulaGroups, EachRelativePartOfAReferenceMovesOnItsOwn) {
  // Mixed anchors, an area stored with reversed corners, whole rows and whole columns, down a column and along a row.
  for (const char* pattern : {"=A$1+$A{r}+$B$2", "=SUM(B{r+1}:A{r})", "=SUM({r}:{r+1})+SUM($1:$2)"}) {
    EXPECT_EQ(GroupsOf(Rect(1, 3, 6, 3), pattern), (std::vector<MergeRange>{{1, 3, 6, 3}})) << pattern;
  }
  for (const char* pattern : {"={c}$1+$A2+{c}2", "=SUM({c+1}1:{c}2)", "=SUM({c}:{c+1})+SUM($A:$B)"}) {
    EXPECT_EQ(GroupsOf(Rect(1, 3, 1, 8), pattern), (std::vector<MergeRange>{{1, 3, 1, 8}})) << pattern;
  }
  // The same text down a column is no move of a relative row, nor along a row of a relative column.
  for (const char* pattern : {"=A1*10", "=SUM(1:1)", "=$A1+A$1"}) {
    EXPECT_TRUE(GroupsOf(Rect(1, 3, 6, 3), pattern).empty()) << pattern;
  }
  for (const char* pattern : {"=A1*10", "=SUM(A:A)"}) {
    EXPECT_TRUE(GroupsOf(Rect(1, 3, 1, 8), pattern).empty()) << pattern;
  }
}

TEST(SharedFormulaGroups, NamesSpelledLikeReferencesStayNames) {
  // `LOG10(` is a function and `AB` a name; were either read as a cell, its offset would change from row to row.
  for (const char* pattern :
       {"=LOG10(A{r})", "=LOG10 (A{r})", "=AB+A{r}", "=R1C1+A{r}", "=_xlfn.XLOOKUP(A{r},B:B,C:C)"}) {
    EXPECT_EQ(GroupsOf(Rect(1, 3, 6, 3), pattern), (std::vector<MergeRange>{{1, 3, 6, 3}})) << pattern;
  }
  // A cell-shaped function name closing a spaced range is a cell again.
  EXPECT_TRUE(GroupsOf(Rect(1, 3, 6, 3), "=SUM(A1:LOG10 (B{r}))").empty());
}

TEST(SharedFormulaGroups, FunctionNamesGroupWhateverTheirCase) {
  // D2:D4 spelled one way and D5:D7 another are one formula, as Excel groups them on open (measured).
  for (const auto& [upper, lower] : {std::pair<const char*, const char*>{"=ABS(A{r})*10", "=abs(A{r})*10"},
                                     {"=LOG10(A{r})", "=log10(A{r})"},
                                     {"=_xlfn.XLOOKUP(A{r},B:B,C:C)", "=_xlfn.xlookup(A{r},B:B,C:C)"},
                                     {"=myudf(A{r})*10", "=MYUDF(A{r})*10"}}) {
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
    Enter(sheet, Rect(1, 3, 3, 3), upper);
    Enter(sheet, Rect(4, 3, 6, 3), lower);
    EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
    EXPECT_EQ(Refs(sheet), (std::vector<MergeRange>{{1, 3, 6, 3}})) << upper;
  }
}

TEST(SharedFormulaGroups, OnlyAsciiLettersOfACallNameFold) {
  // A non-ASCII letter's case and a full-width spelling make another formula, as Excel keys them (measured).
  for (const auto& [first, second] : {std::pair<const char*, const char*>{"=\u00e4fn(A{r})", "=\u00c4fn(A{r})"},
                                      {"=fn(A{r})", "=\uff46\uff4e(A{r})"}}) {
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
    Enter(sheet, Rect(1, 3, 3, 3), first);
    Enter(sheet, Rect(4, 3, 6, 3), second);
    EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(sheet)));
    EXPECT_TRUE(Refs(sheet).empty()) << first;
  }
}

TEST(SharedFormulaGroups, ShapesExcelNeverSharesStaySingle) {
  // Areas with mixed corner flags, whole rows and columns included, an intersection, a union, sheet-qualified
  // references (measured).
  for (const char* pattern : {"=SUM($A$2:A{r})", "=SUM(A$2:$B{r})", "=SUM($1:{r})", "=SUM({r}:{r+1})+SUM($1:{r})",
                              "=SUM($B:B)", "=SUM(A{r}:B{r+1} A{r}:A{r+1})", "=SUM((A{r},B{r}))", "=Sheet1!A{r}*10",
                              "=SUM(Sheet1!A{r}:B{r})", "=Sheet1!A{r}+'Sheet1'!$A$1"}) {
    EXPECT_TRUE(GroupsOf(Rect(1, 3, 6, 3), pattern).empty()) << pattern;
  }
  for (const char* pattern : {"=SUM($A:{c})", "=SUM({c}:{c+1})+SUM($A:{c})"}) {
    EXPECT_TRUE(GroupsOf(Rect(1, 3, 1, 8), pattern).empty()) << pattern;
  }
}

// One reference predicate at three sites (measured): Excel groups none of these on open, keeps a declared group over
// a mixed-anchor area as one xlsb shared record, and refuses to open an xlsx whose declared group holds a
// sheet-qualified or structured reference, while its xlsx save keeps a union, intersection or chained range shared.
TEST(SharedFormulaGroups, UnsharedReferenceBySite) {
  const struct {
    const char* formula;
    bool formation;
    bool xlsb;
    bool xlsx;
  } cases[] = {
      {"dat!A2*10", true, true, true},         {"T[@a]*10", true, true, true},
      {"SUM((A2,dat!B2))", true, true, true},  {"SUM((A2,B2))", true, true, false},
      {"SUM(A2:B3 B2:C3)", true, true, false}, {"SUM(A2:B2:C2)", true, true, false},
      {"SUM($A:A)", true, false, false},       {"SUM(A$2:B2)", true, false, false},
      {"A2*10", false, false, false},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    EXPECT_EQ(unshared_reference(*root, SharedGroupSite::kFormation), c.formation) << c.formula;
    EXPECT_EQ(unshared_reference(*root, SharedGroupSite::kXlsbSave), c.xlsb) << c.formula;
    EXPECT_EQ(unshared_reference(*root, SharedGroupSite::kXlsxSave), c.xlsx) << c.formula;
  }
}

TEST(SharedFormulaGroups, FormulasTheKeyDoesNotModelStaySingle) {
  for (const char* pattern :
       {"=_xlfn.LAMBDA(x,x)(A{r})", "=T[@a]+A{r}", "=[1]Sheet1!A{r}", "=Sheet1:Sheet2!A{r}", "=#REF!A{r}"}) {
    EXPECT_TRUE(GroupsOf(Rect(1, 3, 6, 3), pattern).empty()) << pattern;
  }
}

TEST(SharedFormulaGroups, LetCellsGroupWithTheirBoundNamesKeptAsText) {
  // Excel groups free LET cells on open (measured); a bound name is text in the key.
  for (const char* pattern : {"=LET(x,A{r},x)", "=_xlfn.LET(_xlpm.x,A{r},_xlpm.x*2)", "=LET(_xlpm.a1,A{r},_xlpm.a1)"}) {
    EXPECT_EQ(GroupsOf(Rect(1, 3, 6, 3), pattern), (std::vector<MergeRange>{{1, 3, 6, 3}})) << pattern;
  }
  // A range between bound names is shared by no group, as between other names.
  EXPECT_TRUE(GroupsOf(Rect(1, 3, 1, 8), "=LET(x,{c}1,y,{c}2,SUM(x:y))").empty());
}

TEST(SharedFormulaGroups, FormulasWithoutAReferenceGroupUnlessOneUnsharedToken) {
  // `=1+2` groups; a lone integer or argument-less call does not (measured).
  for (const char* pattern : {"=1+2", "=\"\x01\"&1", "=SUM(1,2)", "=1.5", "= 5"}) {
    EXPECT_EQ(GroupsOf(Rect(1, 3, 6, 3), pattern), (std::vector<MergeRange>{{1, 3, 6, 3}})) << pattern;
  }
  // Only a leading space before a lone integer is measured to group; other spaced lone tokens stay single.
  for (const char* pattern : {"=5", "=PI()", "=NOW()", "=TRUE", "=#N/A", "= TRUE", "= #N/A", "=PI( )"}) {
    EXPECT_TRUE(GroupsOf(Rect(1, 3, 6, 3), pattern).empty()) << pattern;
  }
}

TEST(SharedFormulaGroups, TheArgumentLessVolatileBuiltInsAreNowRandAndToday) {
  // The calculated-column fill exception covers exactly these; a table change that widens the set fails here.
  std::vector<std::string> names;
  for (std::size_t i = 0; i < parser::kXlsbFuncEntryCount; ++i) {
    const parser::XlsbFuncEntry& entry = parser::kXlsbFuncEntries[i];
    if (entry.kind == parser::FuncTab::kFtab && !entry.macro_only && !entry.variadic && entry.arg_min == 0U &&
        entry.arg_max == 0U && parser::is_volatile_function_name(entry.name)) {
      names.emplace_back(entry.name);
    }
  }
  EXPECT_EQ(names, (std::vector<std::string>{"RAND", "NOW", "TODAY"}));
}

TEST(SharedFormulaGroups, ACalculatedColumnFillAlsoGroupsALoneArgumentLessVolatileCall) {
  // Measured: a fill of =NOW(), =TODAY() or =RAND() is one group, six free cells of them are not; =PI() is neither,
  // and an always-calculating formula with a reference the open never groups stays single in a fill too.
  for (const char* text : {"=NOW()", "=TODAY()", "=RAND()", "=PI()", "=SUM((A2,B2))+RAND()*0", "=A2*10", "=5"}) {
    SCOPED_TRACE(text);
    Arena arena;
    const parser::AstNode* root = parser::parse_strict(std::string_view(text).substr(1U), arena);
    ASSERT_NE(root, nullptr);
    const std::string_view name(text);
    const bool lone_volatile = name == "=NOW()" || name == "=TODAY()" || name == "=RAND()";
    const bool groups = name == "=A2*10";
    EXPECT_EQ(excel_groups_formula(*root, text, SharedGroupSource::kOpen), groups);
    EXPECT_EQ(excel_groups_formula(*root, text, SharedGroupSource::kCalculatedColumnFill), groups || lone_volatile);
  }
}

TEST(SharedFormulaGroups, LoadedFreeFormulasGroupOnBothReadPaths) {
  std::string rows;
  for (int r = 1; r <= 6; ++r) {
    const std::string n = std::to_string(r);
    rows += "<row r=\"" + n + "\"><c r=\"A" + n + "\"><v>" + n + "</v></c><c r=\"D" + n + "\"><f>A" + n + "*10</f><v>" +
            std::to_string(10 * r) + "</v></c></row>";
  }
  const std::string sheet_xml =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" + rows +
      "</sheetData></worksheet>";
  const std::vector<std::uint8_t> pkg =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), sheet_xml);
  std::vector<std::size_t> thresholds{static_cast<std::size_t>(-1)};
  if (kSaxThresholdBytes != static_cast<std::size_t>(-1)) {
    thresholds.push_back(0U);
  }
  for (const std::size_t threshold : thresholds) {
    SCOPED_TRACE(threshold);
    auto read = internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(pkg), threshold);
    ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
    const Sheet& sheet = read.value().workbook.sheet(0);
    EXPECT_EQ(Refs(sheet), (std::vector<MergeRange>{{0, 3, 5, 3}}));
    for (std::uint32_t row = 0; row <= 5U; ++row) {
      EXPECT_TRUE(Member(sheet, row, 3)) << row;
    }
  }
}

TEST(SharedFormulaGroups, AFormulaFreeSheetIsLeftAsItIsBesideOneThatGroups) {
  Workbook wb = Workbook::create_empty();
  const std::size_t formulas_index = wb.add_sheet("Formulas");
  const std::size_t values_index = wb.add_sheet("Values");
  Sheet& formulas = wb.sheet(formulas_index);
  Sheet& values = wb.sheet(values_index);
  Enter(formulas, Rect(1, 3, 6, 3), "=A{r}*10");
  for (std::uint32_t row = 1; row <= 6U; ++row) {
    values.set_cell_value(row, 3U, Value::number(static_cast<double>(row)));
  }
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(formulas)));
  EXPECT_TRUE(static_cast<bool>(regroup_loaded_shared_formulas(values)));
  EXPECT_EQ(Refs(formulas), (std::vector<MergeRange>{{1, 3, 6, 3}}));
  EXPECT_TRUE(values.shared_formula_groups().empty());
  for (std::uint32_t row = 1; row <= 6U; ++row) {
    EXPECT_TRUE(Member(formulas, row, 3U)) << row;
    EXPECT_FALSE(Member(values, row, 3U)) << row;
    EXPECT_EQ(values.cell_at(row, 3U)->cached_value, Value::number(static_cast<double>(row))) << row;
  }
}

}  // namespace
}  // namespace io
}  // namespace formulon
