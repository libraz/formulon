//
// Values of local references whose sheet qualifier is written bare but is
// shaped like a cell, a number or an R1C1 reference (`S2!A1`, `2024!A1`,
// `R1C1!A1`), in a workbook where those sheets exist.
//
// Each sheet's A1 holds a distinct power of two, so a sum names exactly the
// sheets it covered; B2 holds ten times that, and every sheet carries a
// sheet-local name `LocalName` over its own A1.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/formula_entry.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// Workbook order; `Host` (index 0) holds the formulas.
const std::vector<std::string>& SheetNames() {
  static const std::vector<std::string> names = {"Host", "Data", "S2", "2024", "TRUE", "R1C1",
                                                 "R",    "C",    "A1", "XFE1", "Zed"};
  return names;
}

double A1Value(std::size_t sheet_index) {
  return static_cast<double>(1U << (sheet_index - 1U));
}

class LocalSheetQualifierEval : public ::testing::Test {
 protected:
  void SetUp() override {
    std::vector<DefinedName> names;
    for (std::size_t i = 0; i < SheetNames().size(); ++i) {
      Sheet& sheet = wb_.sheet(wb_.add_sheet(SheetNames()[i]));
      if (i == 0) {
        continue;
      }
      sheet.set_cell_value(0, 0, Value::number(A1Value(i)));
      sheet.set_cell_value(1, 1, Value::number(10.0 * A1Value(i)));
      names.push_back(
          DefinedName{"LocalName", "'" + SheetNames()[i] + "'!$A$1", static_cast<std::int32_t>(i), false, ""});
    }
    wb_.set_defined_names(std::move(names));
  }

  void ExpectNumber(const std::string& formula, double expected) {
    ASSERT_TRUE(static_cast<bool>(wb_.set_cell_formula(0, 0, 0, formula))) << formula;
    auto recalc_or = wb_.recalc(eval::default_registry());
    ASSERT_TRUE(static_cast<bool>(recalc_or)) << formula;
    const Value v = wb_.sheet(0).cell_at(0, 0)->cached_value;
    ASSERT_TRUE(v.is_number()) << formula << " -> " << v.debug_to_string();
    EXPECT_DOUBLE_EQ(v.as_number(), expected) << formula;
  }

  Workbook wb_ = Workbook::create_empty();
};

TEST_F(LocalSheetQualifierEval, EveryQualifierShapeReadsItsSheet) {
  for (std::size_t i = 1; i < SheetNames().size(); ++i) {
    const std::string& name = SheetNames()[i];
    if (name == "TRUE" || name == "Data" || name == "Zed") {
      continue;  // Not one of the cell-like shapes; TRUE needs quoting.
    }
    const double a1 = A1Value(i);
    ExpectNumber("=" + name + "!A1", a1);
    ExpectNumber("=" + name + "!$A$1", a1);
    ExpectNumber("=SUM(" + name + "!A:A)", a1);
    ExpectNumber("=SUM(" + name + "!1:1)", a1);
    ExpectNumber("=SUM(" + name + "!A1:B2)", 11.0 * a1);
    ExpectNumber("=" + name + "!LocalName", a1);
    ExpectNumber("=" + name + "! B2", 10.0 * a1);
  }
}

TEST_F(LocalSheetQualifierEval, ThreeDEndpoints) {
  // Data(1) S2(2)
  ExpectNumber("=SUM(Data:S2!A1)", 3.0);
  // 2024(4) TRUE(8) R1C1(16) R(32) C(64) A1(128) XFE1(256) Zed(512)
  ExpectNumber("=SUM(2024:Zed!A1)", 1020.0);
  // Data(1) S2(2) 2024(4) TRUE(8)
  ExpectNumber("=SUM(Data:TRUE!A1)", 15.0);
  ExpectNumber("=SUM(R1C1:XFE1!A1)", 496.0);
}

TEST_F(LocalSheetQualifierEval, QuotedTrueStillReadsItsSheet) {
  ExpectNumber("='TRUE'!A1", 8.0);
}

TEST(LocalSheetQualifierMissingSheet, QualifierNamingNoSheet) {
  // S2 is no sheet of this workbook, and no link names a book S2. A cell
  // through it is `#REF!`; `Data:S2!A1` is no 3-D reference and
  // `S2!LocalName` names nothing, so both are `#NAME?`.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Host");
  Sheet& data = wb.sheet(wb.add_sheet("Data"));
  data.set_cell_value(0, 0, Value::number(1.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("LocalName", "Data!$A$1", 1)));
  const struct {
    const char* formula;
    ErrorCode expected;
  } cases[] = {{"=S2!A1", ErrorCode::Ref},
               {"=SUM(Data:S2!A1)", ErrorCode::Name},
               {"=S2!LocalName", ErrorCode::Name},
               {"=SUM(S2!LocalName)", ErrorCode::Name}};
  for (const auto& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, c.formula))) << c.formula;
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry()))) << c.formula;
    const Value v = wb.sheet(0).cell_at(0, 0)->cached_value;
    ASSERT_TRUE(v.is_error()) << c.formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), c.expected) << c.formula;
  }
  EXPECT_TRUE(wb.external_links().empty());
}

// Entered through the formula bar, an unknown qualifier binds a link that
// caches nothing: its cell is `#REF!`, its name `#NAME?`, and a sheet added
// later under the same name does not take it over.
TEST(LocalSheetQualifierMissingSheet, EnteredQualifierReadsThePathMissingLink) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Host");
  Sheet& data = wb.sheet(wb.add_sheet("Data"));
  data.set_cell_value(0, 0, Value::number(1.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("LocalName", "Data!$A$1", 1)));
  eval::EnteredSpellings calls;
  const struct {
    const char* typed;
    const char* stored;
    ErrorCode expected;
  } cases[] = {{"=Nope!A1", "=[Nope]Nope!A1", ErrorCode::Ref},
               {"=SUM(Nope!A1:B2)", "=SUM([Nope]Nope!A1:B2)", ErrorCode::Ref},
               {"=Nope!LocalName", "=[Nope]!LocalName", ErrorCode::Name},
               {"=SUM(Nope:Data!A1)", "=SUM(Nope:'Data'!A1)", ErrorCode::Name}};
  std::uint32_t row = 0;
  for (const auto& c : cases) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, calls, 0, row, 0, c.typed, &stored, &failure), eval::EntryResult::kStored)
        << c.typed;
    EXPECT_EQ(stored, c.stored) << c.typed;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 0, stored))) << stored;
    ++row;
  }
  Sheet& nope = wb.sheet(wb.add_sheet("Nope"));
  nope.set_cell_value(0, 0, Value::number(5.0));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  row = 0;
  for (const auto& c : cases) {
    const Value v = wb.sheet(0).cell_at(row, 0)->cached_value;
    ASSERT_TRUE(v.is_error()) << c.typed << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), c.expected) << c.typed;
    ++row;
  }
  ASSERT_EQ(wb.external_links().size(), 1U);
  EXPECT_EQ(wb.external_links()[0].target, "Nope");
  EXPECT_TRUE(wb.external_links()[0].target_path_missing);
}

// One entered formula of a 3-D-name probe: its stored text and its value.
struct EnteredRow {
  const char* typed;
  const char* stored;  // null: no stored form was captured, only the value
  Value expected;
};

// Enters every row on sheet 0 (column D) and recalculates, then checks the stored text and the value.
void ExpectEnteredRows(Workbook& wb, const std::vector<EnteredRow>& rows) {
  eval::EnteredSpellings calls;
  std::uint32_t row = 0;
  for (const EnteredRow& r : rows) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, calls, 0, row, 3, r.typed, &stored, &failure), eval::EntryResult::kStored)
        << r.typed;
    if (r.stored != nullptr) {
      EXPECT_EQ(stored, r.stored) << r.typed;
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 3, stored))) << stored;
    ++row;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  row = 0;
  for (const EnteredRow& r : rows) {
    const Value v = wb.sheet(0).cell_at(row, 3)->cached_value;
    if (r.expected.is_error()) {
      ASSERT_TRUE(v.is_error()) << r.typed << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_error(), r.expected.as_error()) << r.typed;
    } else if (r.expected.is_boolean()) {
      ASSERT_TRUE(v.is_boolean()) << r.typed << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_boolean(), r.expected.as_boolean()) << r.typed;
    } else {
      ASSERT_TRUE(v.is_number()) << r.typed << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_number(), r.expected.as_number()) << r.typed;
    }
    ++row;
  }
}

// `S1:S2!name` is the name `S1` ranged with `S2!name`, so a book-scope name through `S2` is stored `[0]!name`, a
// sheet `S2` unknown to the book becomes a link, and the left name decides the value. A link is spelled by its book
// name here (`[Sheet9]`), where the saved file numbers it (`[1]`).
TEST(LocalSheetQualifierThreeDName, AnEnteredSpanBeforeANameIsARangeOverNames) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.add_sheet("My Sheet");
  Sheet& sheet1 = wb.sheet(0);
  sheet1.set_cell_value(0, 0, Value::number(1.0));
  sheet1.set_cell_value(1, 0, Value::number(2.0));
  sheet1.set_cell_value(2, 0, Value::number(3.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmrng", "Sheet1!$A$1:$A$3")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("snm", "Sheet1!$A$2", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("snm", "Sheet2!$A$3", 1)));
  sheet1.set_cell_value(0, 4, Value::error(ErrorCode::NA));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmerr", "Sheet1!$E$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmtwo", "Sheet2!$A$1")));
  const Value name = Value::error(ErrorCode::Name);
  const std::vector<EnteredRow> rows = {
      {"=SUM(Sheet1:Sheet2!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM(Sheet1:Sheet2!snm)", "=SUM(Sheet1:Sheet2!snm)", name},
      {"=SUM(Sheet1!snm)", "=SUM(Sheet1!snm)", Value::number(2.0)},
      {"=SUM(Sheet1:Sheet2!undefnm)", "=SUM(Sheet1:Sheet2!undefnm)", name},
      {"=SUM(Sheet1:Sheet9!nm)", "=SUM(Sheet1:[Sheet9]!nm)", name},
      {"=SUM(Sheet2:Sheet1!nm)", "=SUM(Sheet2:[0]!nm)", name},
      {"=ROWS(Sheet1:Sheet2!nmrng)", "=ROWS(Sheet1:[0]!nmrng)", name},
      {"=ISREF(Sheet1:Sheet2!nm)", "=ISREF(Sheet1:[0]!nm)", Value::boolean(false)},
      {"=SUM(Sheet1:Sheet2!A1.:A10)", "=SUM(Sheet1:Sheet2!A1.:_xlnm.A10)", name},
      {"=ROWS(Sheet1:Sheet2!A1.:nmend)", "=ROWS(Sheet1:Sheet2!A1.:nmend)", name},
      {"=Sheet1:Sheet2!nm", "=Sheet1:[0]!nm", name},
      {"=SUM('My Sheet':Sheet2!nm)", "=SUM('My Sheet':[0]!nm)", name},
      {"=SUM('My Sheet':Sheet2!snm)", "=SUM('My Sheet':Sheet2!snm)", name},
      {"=SUM('Sheet1':Sheet2!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM('Nope':Sheet2!nm)", "=SUM(Nope:[0]!nm)", name},
      {"=ISREF('My Sheet':Sheet2!nm)", "=ISREF('My Sheet':[0]!nm)", Value::boolean(false)},
      {"=SUM('Sheet1':'Sheet2'!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM(Sheet1:'My Sheet'!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM(Nope:Sheet2!nm)", "=SUM(Nope:[0]!nm)", name},
      {"=SUM(A1:Sheet2!nm)", "=SUM(A1:[0]!nm)", Value::number(1.0)},
      // `SUM(A1:Sheet9!nm)`: the name through the uncached link is #NAME? before the books differ.
      {"=SUM(A1:Sheet9!nm)", "=SUM(A1:[Sheet9]!nm)", name},
      {"=SUM(Nope:Sheet9!nm)", "=SUM(Nope:[Sheet9]!nm)", name},
      {"=SUM('My Sheet':Sheet9!nm)", "=SUM('My Sheet':[Sheet9]!nm)", name},
      {"=SUM(Sheet1:'Sheet2'!snm)", "=SUM(Sheet1:Sheet2!snm)", name},
      {"=SUM(Sheet2:Sheet1!snm)", "=SUM(Sheet2:Sheet1!snm)", name},
      {"=ISREF(A1:nm)", "=ISREF(A1:nm)", Value::boolean(true)},
      {"=ROWS(A1:nm)", "=ROWS(A1:nm)", Value::number(1.0)},
      {"=LET(y,1,ROWS(A1:(y)))", "=LET(y,1,ROWS(A1:(y)))", Value::error(ErrorCode::Value)},
      {"=ROWS(A1:(y))", "=ROWS(A1:(y))", name},
      // A name over an error cell, a missing sheet, a name on another sheet.
      {"=ISREF(E1:nmerr)", "=ISREF(E1:nmerr)", Value::boolean(true)},
      {"=ISREF(A1:Sheet9!nm)", "=ISREF(A1:[Sheet9]!nm)", Value::boolean(false)},
      {"=ISREF(A1:nmtwo)", "=ISREF(A1:nmtwo)", Value::boolean(false)},
      {"=SUM(A1:nmtwo)", "=SUM(A1:nmtwo)", Value::error(ErrorCode::Value)},
      {"=SUM(A1:Sheet2!snm)", "=SUM(A1:Sheet2!snm)", Value::error(ErrorCode::Value)},
      {"=LET(y,1,ISREF(A1:(y)))", "=LET(y,1,ISREF(A1:(y)))", Value::boolean(false)},
      {"=ISREF(A1:(y))", "=ISREF(A1:(y))", Value::boolean(false)},
      {"=SUM(AB:CD!nm)", "=SUM(AB:[CD]!nm)", name},
  };
  ExpectEnteredRows(wb, rows);
}

// A defined name `Sheet1` makes the range operator resolve over the bounding box
// of both names.
TEST(LocalSheetQualifierThreeDName, ADefinedLeftNameResolvesTheRange) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  Sheet& sheet1 = wb.sheet(0);
  sheet1.set_cell_value(0, 0, Value::number(1.0));
  sheet1.set_cell_value(1, 0, Value::number(2.0));
  sheet1.set_cell_value(2, 0, Value::number(3.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Sheet1", "Sheet1!$B$5")));
  const std::vector<EnteredRow> rows = {
      {"=SUM(Sheet1:Sheet2!nm)", nullptr, Value::number(6.0)},
      {"=ISREF(Sheet1:Sheet2!nm)", nullptr, Value::boolean(true)},
      {"=ROWS(Sheet1:Sheet2!nm)", nullptr, Value::number(5.0)},
      {"=SUM(SHEET1:Sheet2!nm)", nullptr, Value::number(6.0)},
  };
  ExpectEnteredRows(wb, rows);
}

// Excel stores `=SUM(Sheet1:Sheet9!nm)` as `SUM(Sheet1:[1]!nm)`: the loaded index reads back as the entered
// link spelling.
TEST(LocalSheetQualifierThreeDName, ALoadedLinkIndexAfterAColonReadsAsTheEnteredLink) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  eval::EnteredSpellings calls;
  std::string stored;
  parser::ParseFailure failure;
  ASSERT_EQ(eval::enter_cell_formula(wb, calls, 0, 0, 3, "=SUM(Sheet1:Sheet9!nm)", &stored, &failure),
            eval::EntryResult::kStored);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, stored)));
  ASSERT_EQ(wb.external_links().size(), 1U);
  EXPECT_EQ(wb.external_links()[0].index, 1U);
  EXPECT_EQ(wb.ingest_stored_formula("=SUM([1]!nm)", Workbook::FormulaSource::kEntered), "=SUM([Sheet9]!nm)");
  EXPECT_EQ(wb.ingest_stored_formula("=SUM(Sheet1:[1]!nm)", Workbook::FormulaSource::kEntered), stored);
}

// Enters each step in order and checks the stored text: a cell formula down column A of sheet 0, or a defined-name
// body.
struct SpellingStep {
  bool body;
  const char* typed;
  const char* stored;
};

void ExpectStoredInOrder(Workbook& wb, eval::EnteredSpellings& spellings, const std::vector<SpellingStep>& steps) {
  std::uint32_t row = 0;
  for (const SpellingStep& step : steps) {
    std::string stored;
    parser::ParseFailure failure;
    const eval::EntryResult result =
        step.body ? eval::enter_name_body(wb, spellings, step.typed, &stored, &failure)
                  : eval::enter_cell_formula(wb, spellings, 0, row, 0, step.typed, &stored, &failure);
    ASSERT_EQ(result, eval::EntryResult::kStored) << step.typed;
    EXPECT_EQ(stored, step.stored) << step.typed;
    if (!step.body) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 0, stored))) << stored;
      ++row;
    }
  }
}

// Unknown calls and unknown names share one first-spelling table.
TEST(EnteredSpellingUnknownNames, CallsAndNamesShareTheFirstSpelling) {
  Workbook wb = Workbook::create();
  eval::EnteredSpellings spellings;
  ExpectStoredInOrder(wb, spellings,
                      {{false, "=foo(1)", "=foo(1)"},
                       {false, "=FOO+1", "=foo+1"},
                       {false, "=bar+1", "=bar+1"},
                       {false, "=BAR(1)", "=bar(1)"},
                       {false, "=baz+1", "=baz+1"},
                       {false, "=BAZ+2", "=baz+2"}});
}

// A sheet-qualified unknown name shares the table, and the key folds non-ASCII and
// full-width letters, for names and calls alike.
TEST(EnteredSpellingUnknownNames, TheKeyFoldsQualifiedNonAsciiAndFullWidthSpellings) {
  Workbook wb = Workbook::create();
  eval::EnteredSpellings spellings;
  ExpectStoredInOrder(wb, spellings,
                      {{false, "=Sheet1!undefq+1", "=Sheet1!undefq+1"},
                       {false, "=SHEET1!UNDEFQ+2", "=Sheet1!undefq+2"},
                       {false, "=\xC3\xA4name+1", "=\xC3\xA4name+1"},
                       {false, "=\xC3\x84NAME+2", "=\xC3\xA4name+2"},
                       {false, "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x8E+1",
                        "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x8E+1"},
                       {false, "=\xEF\xBC\xA6\xEF\xBC\xAF\xEF\xBC\xAF\xEF\xBC\xAE+2",
                        "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x8E+2"},
                       {false,
                        "=\xC3\xA4"
                        "call(1)",
                        "=\xC3\xA4"
                        "call(1)"},
                       {false,
                        "=\xC3\x84"
                        "CALL(1)",
                        "=\xC3\xA4"
                        "call(1)"},
                       {false, "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x83(1)",
                        "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x83(1)"},
                       {false, "=\xEF\xBC\xA6\xEF\xBC\xAF\xEF\xBC\xAF\xEF\xBC\xA3(1)",
                        "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x83(1)"}});
}

// The key is the text `=` collation, so width and kana fold into the first spelling and an
// accent keeps its own.
TEST(EnteredSpellingUnknownNames, TheKeyFoldsWidthAndKanaButNotAccents) {
  Workbook wb = Workbook::create();
  eval::EnteredSpellings spellings;
  ExpectStoredInOrder(wb, spellings,
                      {{false, "=foon+1", "=foon+1"},
                       {false, "=\xEF\xBD\x86\xEF\xBD\x8F\xEF\xBD\x8F\xEF\xBD\x8E+2", "=foon+2"},
                       {false, "=aname+1", "=aname+1"},
                       {false, "=\xC3\x84NAME+2", "=\xC3\x84NAME+2"},
                       {false, "=\xE3\x81\x8B\xE3\x81\xAA\xE3\x82\x81\xE3\x81\x84+1",
                        "=\xE3\x81\x8B\xE3\x81\xAA\xE3\x82\x81\xE3\x81\x84+1"},
                       {false, "=\xE3\x82\xAB\xE3\x83\x8A\xE3\x83\xA1\xE3\x82\xA4+2",
                        "=\xE3\x81\x8B\xE3\x81\xAA\xE3\x82\x81\xE3\x81\x84+2"},
                       {false, "=\xEF\xBD\xB6\xEF\xBE\x85\xEF\xBE\x92\xEF\xBD\xB2+3",
                        "=\xE3\x81\x8B\xE3\x81\xAA\xE3\x82\x81\xE3\x81\x84+3"}});
}

// In their stored forms, a self-book name is a reference wherever a reference
// is read, alone, as a `:` operand of OFFSET, or through a name body that refers to it.
TEST(LocalSheetQualifierThreeDName, ASelfBookNameIsReadAsAReference) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  for (std::uint32_t r = 0; r < 3U; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(static_cast<double>(r + 1U)));
  }
  const char* const keys[] = {"k", "a", "b", "a"};
  for (std::uint32_t r = 0; r < 4U; ++r) {
    wb.sheet(0).set_cell_value(r, 2, Value::text(keys[r]));
    wb.sheet(0).set_cell_value(r, 3, r == 0U ? Value::text("v") : Value::number(10.0 * r));
  }
  wb.sheet(0).set_cell_value(0, 5, Value::text("k"));
  wb.sheet(0).set_cell_value(1, 5, Value::text("a"));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmgap", "Sheet1!$A$1:$A$5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("db", "Sheet1!$C$1:$D$4")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmrng", "Sheet1!$A$1:$A$3")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nmbody", "[0]!nmrng")));
  const struct {
    std::uint32_t row;
    const char* formula;
    Value expected;
  } rows[] = {
      {0, "=SUM(OFFSET(A1:nm,1,0))", Value::number(2.0)},
      {1, "=SUM(OFFSET(A1:INDEX(A1:A3,1),1,0))", Value::number(2.0)},
      {2, "=ROWS(OFFSET(A1:nmrng,1,0))", Value::number(3.0)},
      {3, "=ISREF([0]!nmrng)", Value::boolean(true)},
      {4, "=CELL(\"address\",[0]!nmrng)", Value::text("$A$1")},
      {5, "=_xlfn.SHEET([0]!nmrng)", Value::number(1.0)},
      {6, "=ROW([0]!nm)", Value::number(1.0)},
      {7, "=AREAS([0]!nmrng)", Value::number(1.0)},
      {8, "=ROWS([0]!nmrng)", Value::number(3.0)},
      {9, "=COUNTIF([0]!nmrng,\">1\")", Value::number(2.0)},
      {10, "=SUMIF([0]!nmrng,\">1\")", Value::number(5.0)},
      {11, "=SUBTOTAL(9,[0]!nmrng)", Value::number(6.0)},
      {12, "=SUM(_xlfn.TAKE([0]!nmrng,2))", Value::number(3.0)},
      {13, "=SMALL(A1:A3,[0]!nm)", Value::number(1.0)},
      {14, "=SUM(OFFSET([0]!nm,1,0))", Value::number(2.0)},
      {15, "=@[0]!nmrng", Value::error(ErrorCode::Value)},
      {16, "=ROWS(nmbody)", Value::number(3.0)},
      {17, "=SUM(nmbody)", Value::number(6.0)},
      {18, "=ISREF(nmbody)", Value::boolean(true)},
      {20, "=COLUMN([0]!nm)", Value::number(1.0)},
      {21, "=COLUMNS([0]!nmrng)", Value::number(1.0)},
      {22, "=COUNTIFS([0]!nmrng,\">1\")", Value::number(2.0)},
      {23, "=SUMIFS([0]!nmrng,[0]!nmrng,\">1\")", Value::number(5.0)},
      {24, "=AVERAGEIF([0]!nmrng,\">1\")", Value::number(2.5)},
      {25, "=SUMIF([0]!nmrng,\">1\",[0]!nmrng)", Value::number(5.0)},
      {26, "=COUNTBLANK([0]!nmgap)", Value::number(2.0)},
      {27, "=SUM([0]!nmrng)", Value::number(6.0)},
      {28, "=INDEX([0]!nmrng,2)", Value::number(2.0)},
      {29, "=ROW(INDEX([0]!nmrng,2))", Value::number(2.0)},
      {30, "=_xlfn.AGGREGATE(9,0,[0]!nmrng)", Value::number(6.0)},
      {31, "=_xlfn.AGGREGATE(14,6,[0]!nmrng,1)", Value::number(3.0)},
      {32, "=DSUM([0]!db,\"v\",F1:F2)", Value::number(40.0)},
      {33, "=SUM(_xlfn.LET(_xlpm.r,[0]!nmrng,ROW(_xlpm.r)))", Value::number(6.0)},
      {34, "=COUNTIF(nmbody,\">1\")", Value::number(2.0)},
      {35, "=COUNTBLANK([0]!nm)", Value::number(0.0)},
      {36, "=_xlfn.MAXIFS([0]!nmrng,[0]!nmrng,\"<3\")", Value::number(2.0)},
      // Anchors with spill room below.
      {37, "=ROW(nmbody)", Value::number(1.0)},
      {40, "=ROW([0]!nmrng)", Value::number(1.0)},
  };
  for (const auto& r : rows) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r.row, 23, r.formula))) << r.formula;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (const auto& r : rows) {
    EXPECT_EQ(wb.sheet(0).cell_at(r.row, 23)->cached_value.debug_to_string(), r.expected.debug_to_string())
        << r.formula;
  }
}

// A defined-name body is an entry site of the same table, before or after a cell.
TEST(EnteredSpellingUnknownNames, NameBodiesAndCellsShareTheTableInEntryOrder) {
  Workbook wb = Workbook::create();
  eval::EnteredSpellings spellings;
  ExpectStoredInOrder(wb, spellings,
                      {{true, "=undefbody+1", "=undefbody+1"},
                       {false, "=UNDEFBODY+2", "=undefbody+2"},
                       {false, "=undefcell+1", "=undefcell+1"},
                       {true, "=UNDEFCELL+5", "=undefcell+5"}});
}

// After a reopen the table is rebuilt from the stored formulas, a call's spelling included;
// a fresh table over formulas already in the book stands in for the reopen.
TEST(EnteredSpellingUnknownNames, AReopenedBookTakesTheStoredSpellings) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=foo(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "=baz+1")));
  eval::EnteredSpellings spellings;
  std::uint32_t row = 2;
  for (const auto& [typed, expected] : std::vector<std::pair<const char*, const char*>>{
           {"=BAZ+3", "=baz+3"}, {"=FOO+5", "=foo+5"}, {"=Zed+1", "=Zed+1"}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, row++, 0, typed, &stored, &failure),
              eval::EntryResult::kStored);
    EXPECT_EQ(stored, expected) << typed;
  }
}

// Mac Excel respells the cells using a newly defined workbook-scope name, an unknown call of that spelling included,
// and deleting the name keeps the new spelling.
TEST(EnteredSpellingUnknownNames, DefiningANameRespellsItsUses) {
  Workbook wb = Workbook::create();
  const Value name_error = Value::error(ErrorCode::Name);
  ExpectEnteredRows(wb, {
                            {"=qux+1", "=qux+1", name_error},
                            {"=foodef(1)", "=foodef(1)", name_error},
                            {"=foodef+1", "=foodef+1", name_error},
                            {"=quxdel+1", "=quxdel+1", name_error},
                            {"=LET(qux,1,qux+1)", "=LET(qux,1,qux+1)", Value::number(2.0)},
                            {"=LEN(\"qux\")", "=LEN(\"qux\")", Value::number(3.0)},
                        });
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Qux", "=5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Foodef", "=5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Quxdel", "=6")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Sheet& sheet = wb.sheet(0);
  const auto expect_cell = [&](std::uint32_t row, const char* text, const Value& value) {
    const Cell* cell = sheet.cell_at(row, 3);
    ASSERT_NE(cell, nullptr) << text;
    EXPECT_EQ(cell->formula_text, text);
    EXPECT_EQ(cell->cached_value.debug_to_string(), value.debug_to_string()) << text;
  };
  expect_cell(0, "=Qux+1", Value::number(6.0));
  expect_cell(1, "=Foodef(1)", Value::error(ErrorCode::Value));
  expect_cell(2, "=Foodef+1", Value::number(6.0));
  expect_cell(3, "=Quxdel+1", Value::number(7.0));
  // A LET parameter and a string literal are not uses of the name.
  expect_cell(4, "=LET(qux,1,qux+1)", Value::number(2.0));
  expect_cell(5, "=LEN(\"qux\")", Value::number(3.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Quxdel", "", -1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  expect_cell(3, "=Quxdel+1", name_error);
}

// Sheet1 and Sheet2, Sheet1!A1 = 1.
Workbook TwoSheetBook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  return wb;
}

void ExpectFormulaCell(const Workbook& wb, std::size_t sheet, std::uint32_t row, const char* text, const Value& value) {
  const Cell* cell = wb.sheet(sheet).cell_at(row, 4);
  ASSERT_NE(cell, nullptr) << text;
  EXPECT_EQ(cell->formula_text, text);
  EXPECT_EQ(cell->cached_value.debug_to_string(), value.debug_to_string()) << text;
}

// Mac Excel respells a new workbook-scope name's uses in other name bodies, conditional-format rules and data
// validations as it does in cells, an unknown call of that spelling included.
TEST(EnteredSpellingUnknownNames, DefiningANameRespellsBodiesAndRules) {
  Workbook wb = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nbq", "=qux+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nbf", "=fooz(1)")));
  for (const char* formula : {"qux>0", "fooz(1)>0"}) {
    cf::ConditionalFormat format;
    format.sqref.push_back(cf::CFCellRange{CellAddress{0, 1}, CellAddress{0, 1}});
    cf::CFRule rule;
    rule.type = cf::RuleType::Expression;
    rule.formula1 = formula;
    format.rules.push_back(rule);
    wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  }
  DataValidation validation;
  validation.ranges.push_back(MergeRange{0, 2, 0, 2});
  validation.formula1 = "qux>0";
  wb.sheet(0).mutable_validations().push_back(std::move(validation));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Qux", "=5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fooz", "=5")));
  const auto body = [&wb](const char* name) {
    for (const DefinedName& entry : wb.defined_names()) {
      if (entry.name == name) {
        return entry.formula;
      }
    }
    return std::string("<missing>");
  };
  EXPECT_EQ(body("nbq"), "Qux+1");
  EXPECT_EQ(body("nbf"), "Fooz(1)");
  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 2U);
  EXPECT_EQ(formats[0].rules[0].formula1.value_or(""), "Qux>0");
  EXPECT_EQ(formats[1].rules[0].formula1.value_or(""), "Fooz(1)>0");
  ASSERT_EQ(wb.sheet(0).validations().size(), 1U);
  EXPECT_EQ(wb.sheet(0).validations()[0].formula1, "Qux>0");
}

// Mac Excel respells a new sheet-scope name's uses on its own sheet only; the same text on another sheet keeps its
// spelling and stays #NAME?.
TEST(EnteredSpellingUnknownNames, DefiningASheetNameRespellsItsSheetOnly) {
  Workbook wb = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=sq+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 4, "=sq+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Sq", "=3", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ExpectFormulaCell(wb, 0, 0, "=Sq+1", Value::number(4.0));
  ExpectFormulaCell(wb, 1, 0, "=sq+1", Value::error(ErrorCode::Name));
}

// Mac Excel respells the uses of a sheet-scope name whose definition takes a new spelling, on its own sheet only.
TEST(EnteredSpellingUnknownNames, RespellingANameRespellsItsUses) {
  Workbook wb = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("lc", "=Sheet1!$A$1", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=lc(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 4, "=lc+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 4, "=lc(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Lc", "=9", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ExpectFormulaCell(wb, 0, 0, "=Lc(1)", Value::error(ErrorCode::Value));
  ExpectFormulaCell(wb, 0, 1, "=Lc+1", Value::number(10.0));
  ExpectFormulaCell(wb, 1, 0, "=lc(1)", Value::error(ErrorCode::Name));
}

// Mac Excel stores a sheet-qualified use of a new workbook-scope name, its sheet holding no such local name, as the
// book-qualified `[0]!` name in the new spelling.
TEST(EnteredSpellingUnknownNames, DefiningANameRequalifiesSheetQualifiedUses) {
  Workbook wb = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=Sheet1!qq+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 4, "=Sheet2!qq+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Qq", "=4")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ExpectFormulaCell(wb, 0, 0, "=[0]!Qq+1", Value::number(5.0));
  ExpectFormulaCell(wb, 0, 1, "=[0]!Qq+1", Value::number(5.0));
}

// Mac Excel stores a call typed after a name of that spelling exists in the name's spelling, even when the call was
// entered in another spelling before the name was defined.
TEST(EnteredSpellingUnknownNames, ACallOfADefinedNameTakesItsSpelling) {
  Workbook wb = Workbook::create();
  eval::EnteredSpellings calls;
  const auto enter = [&](std::uint32_t row, const char* typed, const char* stored_text) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, calls, 0, row, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed;
    EXPECT_EQ(stored, stored_text) << typed;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 3, stored))) << stored;
  };
  enter(0, "=fooy(1)", "=fooy(1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fooy", "=5")));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->formula_text, "=Fooy(1)");
  enter(1, "=FOOY(2)", "=Fooy(2)");
  enter(2, "=fooy(3)", "=Fooy(3)");
  enter(3, "=FOOY+1", "=Fooy+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (std::uint32_t row = 0; row < 3U; ++row) {
    EXPECT_EQ(wb.sheet(0).cell_at(row, 3)->cached_value.debug_to_string(),
              Value::error(ErrorCode::Value).debug_to_string());
  }
  EXPECT_EQ(wb.sheet(0).cell_at(3, 3)->cached_value.debug_to_string(), Value::number(6.0).debug_to_string());
}

// Mac Excel stores a defined name typed in another non-ASCII case in the definition's spelling (straße read as STRAẞE,
// Ωm as ωm); an accent is another name.
TEST(EnteredSpellingUnknownNames, ADefinedNameTakesItsSpellingUnderTheCollationFold) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(
      static_cast<bool>(wb.set_defined_name("stra\xC3\x9F"
                                            "e",
                                            "=12")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("\xCE\xA9m", "=15")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("ename", "=3")));
  eval::EnteredSpellings spellings;
  ExpectStoredInOrder(wb, spellings,
                      {{false,
                        "=STRA\xE1\xBA\x9E"
                        "E*1",
                        "=stra\xC3\x9F"
                        "e*1"},
                       {false, "=\xCF\x89m+1", "=\xCE\xA9m+1"},
                       {false, "=ENAME+1", "=ename+1"},
                       {false, "=\xC3\x89NAME+1", "=\xC3\x89NAME+1"}});
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.debug_to_string(), Value::number(12.0).debug_to_string());
  EXPECT_EQ(wb.sheet(0).cell_at(1, 0)->cached_value.debug_to_string(), Value::number(16.0).debug_to_string());
}

// Mac Excel spells a typed call of a built-in name the built-in's way, with or without such a name defined, and a
// call of a deleted name keeps the name's spelling.
TEST(EnteredSpellingUnknownNames, BuiltInAndDeletedNameCallsKeepTheNameSpelling) {
  Workbook wb = TwoSheetBook();
  eval::EnteredSpellings calls;
  const auto enter = [&](std::uint32_t row, const char* typed, const char* stored_text) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, calls, 1, row, 4, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed;
    EXPECT_EQ(stored, stored_text) << typed;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, row, 4, stored))) << stored;
  };
  enter(0, "=print_area(1)", "=Print_Area(1)");
  enter(1, "=PRINT_AREA(2)", "=Print_Area(2)");
  enter(2, "=criteria(1)", "=Criteria(1)");
  enter(3, "=CRITERIA(2)", "=Criteria(2)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Print_Area", "=Sheet2!$A$1:$B$2", 1)));
  // A defined built-in name is stored under its `_xlnm.` prefix, as its other uses are; Excel shows `Print_Area(1)`.
  enter(4, "=print_area(1)", "=_xlnm.Print_Area(1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fooy", "=5")));
  enter(5, "=FOOY(1)", "=Fooy(1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Fooy", "", -1)));
  enter(6, "=FOOY(2)", "=Fooy(2)");
  enter(7, "=fooy(3)", "=Fooy(3)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ExpectFormulaCell(wb, 1, 6, "=Fooy(2)", Value::error(ErrorCode::Name));
}

// Mac Excel leaves the uses on a sheet whose local name of that spelling hides a new workbook-scope name, calls
// included, and respells them on the other sheets.
TEST(EnteredSpellingUnknownNames, ALocalNameHidesANewWorkbookName) {
  Workbook wb = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("lc", "=Sheet1!$A$1", 0)));
  for (std::size_t sheet = 0; sheet < 2U; ++sheet) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, 0, 4, "=lc(1)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, 1, 4, "=lc+1")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Lc", "=9")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ExpectFormulaCell(wb, 0, 0, "=lc(1)", Value::error(ErrorCode::Ref));
  ExpectFormulaCell(wb, 0, 1, "=lc+1", Value::number(2.0));
  ExpectFormulaCell(wb, 1, 0, "=Lc(1)", Value::error(ErrorCode::Value));
  ExpectFormulaCell(wb, 1, 1, "=Lc+1", Value::number(10.0));
}

// Calling a name whose body denotes a reference is #REF!, a 3-D span included; a value body is #VALUE!, with or
// without arguments. A value name redefined to another book's cell turns its calls to #REF!.
TEST(EnteredSpellingUnknownNames, CallingAReferenceNameIsRefError) {
  Workbook wb = TwoSheetBook();
  const struct {
    const char* name;
    const char* body;
  } names[] = {
      {"nCell", "=Sheet1!$A$1"},
      {"nRange", "=Sheet1!$A$1:$A$3"},
      {"nOther", "=Sheet2!$A$1"},
      {"nOff", "=OFFSET(Sheet1!$A$1,0,0)"},
      {"nOffR", "=OFFSET(Sheet1!$A$1,0,0,2,1)"},
      {"nIdx", "=INDEX(Sheet1!$A$1:$A$3,2)"},
      {"nSpan", "=Sheet1:Sheet2!$A$1"},
      {"nVal", "=5"},
      {"nB", "=5"},
      {"nLam", "=LAMBDA(x,x+1)"},
  };
  for (const auto& entry : names) {
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name(entry.name, entry.body))) << entry.name;
  }
  const Value ref = Value::error(ErrorCode::Ref);
  const Value value = Value::error(ErrorCode::Value);
  const struct {
    const char* formula;
    Value expected;
  } rows[] = {
      {"=nCell(1)", ref},  {"=nCell()", ref},  {"=nRange(1)", ref}, {"=nOther(1)", ref},
      {"=nOff(1)", ref},   {"=nOffR(1)", ref}, {"=nIdx(1)", ref},   {"=nSpan(1)", ref},
      {"=nVal(1)", value}, {"=nVal()", value}, {"=nLam()", value},  {"=nLam(1)", Value::number(2.0)},
      {"=nB()", ref},
  };
  std::uint32_t row = 0;
  for (const auto& entry : rows) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row++, 4, entry.formula))) << entry.formula;
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nB", "=[Ext.xlsx]Sheet1!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  row = 0;
  for (const auto& entry : rows) {
    ExpectFormulaCell(wb, 0, row++, entry.formula, entry.expected);
  }
}

// Sheet1!A1:A3 = 1..3, Sheet2!A1:A3 = 10..30, `My Sheet`!A1:A3 = 100..300.
Workbook SpanNameBook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.add_sheet("My Sheet");
  for (std::uint32_t r = 0; r < 3U; ++r) {
    const double v = static_cast<double>(r + 1U);
    wb.sheet(0).set_cell_value(r, 0, Value::number(v));
    wb.sheet(1).set_cell_value(r, 0, Value::number(v * 10.0));
    wb.sheet(2).set_cell_value(r, 0, Value::number(v * 100.0));
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("nmrng", "Sheet1!$A$1:$A$3")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("snm", "Sheet2!$A$3", 1)));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("snmtwo", "Sheet1!$A$2", 2)));
  return wb;
}

// A qualified name after a call or a qualified cell is stored bare, after a cell with a sheet
// needing quotes it keeps them.
TEST(LocalSheetQualifierThreeDName, AQualifiedNameAfterACallOrACellIsStoredAsWritten) {
  Workbook wb = SpanNameBook();
  const Value value = Value::error(ErrorCode::Value);
  ExpectEnteredRows(wb, {
                            {"=SUM(INDEX(A1:A3,1):Sheet2!snm)", "=SUM(INDEX(A1:A3,1):Sheet2!snm)", value},
                            {"=SUM(A1:'My Sheet'!snmtwo)", "=SUM(A1:'My Sheet'!snmtwo)", Value::number(3.0)},
                            {"=SUM(Sheet1!A1:Sheet2!snm)", "=SUM(Sheet1!A1:Sheet2!snm)", value},
                        });
}

// Entered in column X, rows 19-22, and stored as `A1:[0]!nmrng`: a self-book name ranged with a cell is a reference
// to ROWS and OFFSET, an `@` outside its rows is #VALUE!, and a spill X22 blocks is #SPILL!.
TEST(LocalSheetQualifierThreeDName, ASelfBookNameRangeIsAReference) {
  Workbook wb = SpanNameBook();
  const struct {
    std::uint32_t row;
    const char* typed;
    Value expected;
  } rows[] = {
      {18, "=ROWS(A1:Sheet2!nmrng)", Value::number(3.0)},
      {19, "=@A1:Sheet2!nmrng", Value::error(ErrorCode::Value)},
      {20, "=A1:Sheet2!nmrng", Value::error(ErrorCode::Spill)},
      {21, "=SUM(OFFSET(A1:Sheet2!nm,1,0))", Value::number(2.0)},
  };
  eval::EnteredSpellings spellings;
  for (const auto& r : rows) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, r.row, 23, r.typed, &stored, &failure),
              eval::EntryResult::kStored)
        << r.typed;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r.row, 23, stored))) << stored;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (const auto& r : rows) {
    const Value v = wb.sheet(0).cell_at(r.row, 23)->cached_value;
    if (r.expected.is_error()) {
      ASSERT_TRUE(v.is_error()) << r.typed << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_error(), r.expected.as_error()) << r.typed;
    } else {
      ASSERT_TRUE(v.is_number()) << r.typed << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_number(), r.expected.as_number()) << r.typed;
    }
  }
}

// Mac Excel refuses a call of a defined name spelled as a command, qualified or not, but a LET name shadows the
// command.
TEST(EnteredSpellingUnknownNames, ACommandSpelledNameIsRefusedUnlessLetBound) {
  Workbook wb = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Save", "=LAMBDA(x,x)")));
  eval::EnteredSpellings spellings;
  for (const char* typed : {"=Save(1)", "=Sheet1!Save(1)", "=LAMBDA(Goto,Goto(1))(LAMBDA(x,x))"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 4, typed, &stored, &failure), eval::EntryResult::kRefused)
        << typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::EntryMacroCall) << typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 4, "=LET(Open,LAMBDA(x,x),Open(1))", &stored, &failure),
            eval::EntryResult::kStored);
  EXPECT_EQ(stored, "=LET(Open,LAMBDA(x,x),Open(1))");
}

// Mac Excel refuses a name that opens with an R1C1 reference and goes on past it, flagging the name, and keeps the
// bare references and a `_xlfn.`-prefixed call (typed in B1). A LET name exempts only its unqualified uses, full-width
// spellings included.
TEST(EnteredSpellingUnknownNames, AnR1C1HeadedNameIsRefused) {
  Workbook wb = TwoSheetBook();
  eval::EnteredSpellings spellings;
  struct Refused {
    const char* typed;
    std::uint32_t start;
    std::uint32_t end;
  };
  for (const Refused& r :
       {Refused{"=R1X(1)", 1U, 4U}, Refused{"=R1C1X", 1U, 6U}, Refused{"=Sheet1!R1X", 8U, 11U},
        Refused{"=\"\xf0\x9f\x98\x80\"&R1X", 6U, 9U}, Refused{"=(R1X)+1", 2U, 5U}, Refused{"=(R1X(1))", 2U, 5U},
        Refused{"=LET(R1X,1,Sheet1!R1X)", 18U, 21U}, Refused{"=LAMBDA(R1X,Sheet1!R1X)(1)", 19U, 22U}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, r.typed, &stored, &failure), eval::EntryResult::kRefused)
        << r.typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::InvalidReference) << r.typed;
    EXPECT_EQ(failure.range.start, r.start) << r.typed;
    EXPECT_EQ(failure.range.end, r.end) << r.typed;
  }
  struct Stored {
    const char* typed;
    const char* stored;
  };
  for (const Stored& r : {Stored{"=RX(1)", "=RX(1)"}, Stored{"=R1(1)", "=R1(1)"},
                          Stored{"=LET(R1X,1,R1X)", "=LET(R1X,1,R1X)"}, Stored{"=RC[-1]+R1C1", "=A1+$A$1"}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, r.typed, &stored, &failure), eval::EntryResult::kStored)
        << r.typed;
    EXPECT_EQ(stored, r.stored) << r.typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, "=LET(\xef\xbc\xb2\xef\xbc\x91\xef\xbc\xb8,1,R1X)",
                                     &stored, &failure),
            eval::EntryResult::kStored);
  EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, "=_xlfn.R1X(1)", &stored, &failure),
            eval::EntryResult::kStored);
}

TEST(EnteredSpellingUnknownNames, AnInvariantR1C1ReferenceIsReadInADutchBook) {
  Workbook wb = TwoSheetBook();
  wb.set_excel_profile(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kNlNL});
  eval::EnteredSpellings spellings;
  for (const char* typed : {"=r2c1", "=r0002c01", "=R2C1"}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed;
    EXPECT_EQ(stored, "=$A$2") << typed;
  }
  for (const char* typed : {"=R1K1X", "=R1C1X", "=R1X(1)"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, typed, &stored, &failure), eval::EntryResult::kRefused)
        << typed;
  }
}

// A refused name's range starts at the name itself, past a qualifier and parentheses, with that start's line and
// column; a table reference refused under its locale reports the table name the same way.
TEST(EnteredSpellingUnknownNames, ARefusedNameReportsTheLineAndColumnOfItsOwnStart) {
  struct Refused {
    const char* typed;
    std::uint32_t start;
    std::uint32_t end;
    std::uint32_t line;
    std::uint32_t column;
  };
  const auto expect_refused = [](Workbook& wb, const Refused& r) {
    eval::EnteredSpellings spellings;
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, r.typed, &stored, &failure), eval::EntryResult::kRefused)
        << r.typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::InvalidReference) << r.typed;
    EXPECT_EQ(failure.range.start, r.start) << r.typed;
    EXPECT_EQ(failure.range.end, r.end) << r.typed;
    EXPECT_EQ(failure.range.line, r.line) << r.typed;
    EXPECT_EQ(failure.range.column, r.column) << r.typed;
  };
  Workbook names = TwoSheetBook();
  for (const Refused& r : {Refused{"=Sheet1!R1X", 8U, 11U, 1U, 9U}, Refused{"=(R1X)+1", 2U, 5U, 1U, 3U},
                           Refused{"=\"\xf0\x9f\x98\x80\"&R1X", 6U, 9U, 1U, 7U}, Refused{"=1+\nR1X", 4U, 7U, 2U, 1U}}) {
    expect_refused(names, r);
  }
  Workbook tables = TwoSheetBook();
  ASSERT_TRUE(static_cast<bool>(tables.set_cell_text(1U, 0U, 0U, "Col")));
  TableMetadata table;
  table.sheet_index = 1;
  table.name = "F";
  table.display_name = "F";
  table.ref = "A1:A3";
  TableColumn column;
  column.name = "Col";
  table.columns.push_back(std::move(column));
  ASSERT_TRUE(tables.add_table(std::move(table)).has_value());
  tables.set_excel_profile(ExcelProfile{ExcelHost::kWin365, ExcelLocale::kEsES});
  for (const Refused& r : {Refused{"=F[Col]", 1U, 2U, 1U, 2U}, Refused{"=(F[Col])", 2U, 3U, 1U, 3U},
                           Refused{"=1+\n( F[Col])", 6U, 7U, 2U, 3U}}) {
    expect_refused(tables, r);
  }
}

// A name may end in `?`: Mac Excel refuses one beside a number as it refuses any name there, keeps one intersected
// with a range, and refuses a `?` before a sheet qualifier's `!` (typed in B1).
TEST(EnteredSpellingUnknownNames, QuestionMarkNamesFollowTheNameRules) {
  Workbook wb = TwoSheetBook();
  eval::EnteredSpellings spellings;
  for (const char* typed :
       {"=Zzq? (1)", "=Sheet1!Zzq? (1)", "=LET(x?,1,x? (1))", "=\xc3\xa9?!A1", "=\xf0\x9f\x98\x80?!A1"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, typed, &stored, &failure), eval::EntryResult::kRefused)
        << typed;
  }
  for (const char* typed : {"=Zzq? (A1:B2)", "=LET(x?,A1:B2,x? (A1:B2))", "=LAMBDA(x?,x? (A1:B2))(A1:B2)",
                            "=\xc3\xa9?(1)", "=LET(x?,1,x?)+Sheet1!A1"}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 1, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed;
    EXPECT_EQ(stored, typed);
  }
}

}  // namespace
}  // namespace formulon
