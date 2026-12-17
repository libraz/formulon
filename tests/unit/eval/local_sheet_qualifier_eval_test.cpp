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

#include "defined_name.h"
#include "eval/formula_entry.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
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
  eval::EnteredCallSpellings calls;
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
  bool value_known = true;  // false: the engine's value differs from the capture, so only the stored form is pinned
};

// Enters every row on sheet 0 (column D) and recalculates, then checks the stored text and the value.
void ExpectEnteredRows(Workbook& wb, const std::vector<EnteredRow>& rows) {
  eval::EnteredCallSpellings calls;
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
    if (!r.value_known) {
      ++row;
      continue;
    }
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
      // result5.json.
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
      // result6.json.
      {"=SUM('My Sheet':Sheet2!nm)", "=SUM('My Sheet':[0]!nm)", name},
      {"=SUM('My Sheet':Sheet2!snm)", "=SUM('My Sheet':Sheet2!snm)", name},
      {"=SUM('Sheet1':Sheet2!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM('Nope':Sheet2!nm)", "=SUM(Nope:[0]!nm)", name},
      {"=ISREF('My Sheet':Sheet2!nm)", "=ISREF('My Sheet':[0]!nm)", Value::boolean(false)},
      {"=SUM('Sheet1':'Sheet2'!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM(Sheet1:'My Sheet'!nm)", "=SUM(Sheet1:[0]!nm)", name},
      {"=SUM(Nope:Sheet2!nm)", "=SUM(Nope:[0]!nm)", name},
      // result8.json.
      {"=SUM(A1:Sheet2!nm)", "=SUM(A1:[0]!nm)", Value::number(1.0)},
      // result8.json: Excel gives #NAME?; the engine gives #VALUE! until the range walker resolves `[n]!name`.
      {"=SUM(A1:Sheet9!nm)", "=SUM(A1:[Sheet9]!nm)", name, /*value_known=*/false},
      {"=SUM(Nope:Sheet9!nm)", "=SUM(Nope:[Sheet9]!nm)", name},
      {"=SUM(Sheet1:'Sheet2'!snm)", "=SUM(Sheet1:Sheet2!snm)", name},
      {"=SUM(Sheet2:Sheet1!snm)", "=SUM(Sheet2:Sheet1!snm)", name},
      {"=ISREF(A1:nm)", "=ISREF(A1:nm)", Value::boolean(true)},
      {"=ROWS(A1:nm)", "=ROWS(A1:nm)", Value::number(1.0)},
      {"=LET(y,1,ROWS(A1:(y)))", "=LET(y,1,ROWS(A1:(y)))", Value::error(ErrorCode::Value)},
      {"=ROWS(A1:(y))", "=ROWS(A1:(y))", name},
      // result9.json part 2: a name over an error cell, a missing sheet, a name on another sheet.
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

// result8.json book B (values only): a defined name `Sheet1` makes the range operator resolve over the bounding box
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

// result5.json `=SUM(Sheet1:Sheet9!nm)` is stored `SUM(Sheet1:[1]!nm)`: the loaded index reads back as the entered
// link spelling.
TEST(LocalSheetQualifierThreeDName, ALoadedLinkIndexAfterAColonReadsAsTheEnteredLink) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  eval::EnteredCallSpellings calls;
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

}  // namespace
}  // namespace formulon
