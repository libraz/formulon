// Stable C ABI tests for the formula-text entry check: every public setter
// that stores formula text rejects what the formula parser cannot parse and
// leaves the workbook unchanged, while the file-load path keeps such text.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cf/cf_types.h"
#include "defined_name.h"
#include "formulon_c_count_of.h"
#include "formulon_c_out_index.h"
#include "formulon_c_record_arg.h"
#include "formulon_c_setters.h"
#include "gtest/gtest.h"
#include "io/zip_reader.h"
#include "merge_range.h"
#include "parser/parse_status.h"
#include "sheet_metadata.h"
#include "support/ooxml_package_fixture.h"
#include "utils/error.h"
#include "workbook.h"

namespace {

constexpr fm_status_t kParserUnexpectedToken =
    static_cast<fm_status_t>(formulon::FormulonErrorCode::kParserUnexpectedToken);

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

// "Sheet1" (from create), "Data" and "S2".
void MakeWorkbook(WorkbookGuard* wb) {
  ASSERT_EQ(fm_workbook_create_default(&wb->handle), 0);
  for (const char* name : {"Data", "S2"}) {
    ASSERT_EQ(fm_workbook_add_sheet(wb->handle, name, append_position(wb->handle), ignored_index()), 0)
        << fm_get_last_error_message();
  }
}

// Checks the last failure is a formula syntax refusal: `rc` is the parser
// status of the recorded code and the recorded range lies inside `formula`.
// Call it right after the failing call.
void ExpectParseRefusal(fm_status_t rc, const std::string& formula) {
  EXPECT_STRNE(fm_get_last_error_message(), "");
  fm_parse_error_info_t err = FM_STRUCT_INIT(fm_parse_error_info_t);
  int32_t present = 0;
  ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
  ASSERT_EQ(present, 1);
  EXPECT_EQ(rc, static_cast<fm_status_t>(
                    formulon::parser::parse_error_status(static_cast<formulon::parser::ParseErrorCode>(err.code))));
  EXPECT_GE(rc, 1000);
  EXPECT_LE(rc, 1014);
  EXPECT_LE(err.start, err.end);
  EXPECT_LE(err.end, formula.size());
  EXPECT_GE(err.line, 1U);
  EXPECT_GE(err.column, 1U);
}

const std::vector<std::string>& RejectedFormulas() {
  static const std::vector<std::string> formulas = {
      "=TRUE!A1",
      "=SUM(",
      "=1+",
      "=Data!SUM(A1:A2)",
      "=SUM(Data:Sheet1!A1",
      "=(1+2",
      "SUM(",
      "=1\t+2",
      "=1+\tSUM(1,2)",
      "=SUM(1,\r\n2)",
      "=SUM (1)",
      "=SUBTOTAL(9,)",
      "=SUMIF(,1)",
      "=COUNTIF(1,1)",
      "=OFFSET(A1+0,0,0)",
      "=ROWS()",
      "=ABS(1,2)",
      "=SUM()",
      "=IF(1)",
      "=COUNTIFS(A1,1,A1)",
      "=1+ROWS()",
      "=LARGE(A1,A1,1)",
      "=#CALC!+1",
      "={#CALC!}",
      "=IFERROR(#SPILL!,\"x\")",
      "=#UNKNOWN!",
      "=ANCHORARRAY(B1)",
      "=_xlfn.ANCHORARRAY(B1)",
      "=SUM(anchorarray(B1))",
  };
  return formulas;
}

const std::vector<std::string>& AcceptedFormulas() {
  static const std::vector<std::string> formulas = {
      "='S2'!A1",
      "='S2'!$A$1",
      "='S2'!A:A",
      "='S2'!1:1",
      "=SUM(Data:Sheet1!A1)",
      "=Data!A1",
      "=Gone!A1",
      "=SUM(1,2)",
      "=ROW()",
      "=COUNTIFS(A1,1,A1,1)",
      "=SORTBY(A1,A1)",
      "=TRANSLATE(\"a\")",
      "=FOO(1,2,3)",
      "=A1B!A1",
      "=1+2",
      "=SUM(Data:Other!A1)",
      "=[1]Sheet1!A1",
      "='[Book.xlsx]Sheet'!A1",
      "SUM(1,2)",
      "=S2!A1",
      "=2024!A1",
      "=R1C1!A1",
      "=XFE1!$A$1",
      "=S2!A:A",
      "=S2!1:1",
      "=S2! A1",
      "=Data:S2!A1",
      "=[Book.xlsx]Sheet!A1",
      "=[Book.xlsx]Sheet!$A$1:B2",
      "=[Book.xlsx]Sheet!A:A",
      "=[Book.xlsx]Sheet!1:1",
      "=[Book.xlsx]S1:S2!A1",
      "='/p/[Book.xlsx]S'!A1",
      "='/p/[Book.xlsx]S1:S2'!A1",
      "=Book.xlsx!Name",
      "='/p/Book.xlsx'!Name",
      "=SUM(,)",
      "=IF(A1,,1)",
      "=AGGREGATE(9,4,)",
      "=SUBTOTAL(9,INDIRECT(\"A1\"))",
      "=SUMIF(Nope,1)",
      "=#N/A",
      "=#DIV/0!+1",
      "=#GETTING_DATA",
      "=B1#",
      "=SUM(B1#)",
      "=ANCHORARRAY",
      "=\"a\tb\"&\"c\"",
  };
  return formulas;
}

std::string GetFormula(const fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  int32_t present = 0;
  const char* text = nullptr;
  EXPECT_EQ(fm_sheet_get_formula(wb, 0, row, col, &present, &text), 0);
  return text != nullptr ? text : "";
}

TEST(FormulonCApiFormulaEntry, SetFormulaRejectsUnparseableTextAndKeepsState) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=1+2"), 0);
  for (const std::string& formula : RejectedFormulas()) {
    SCOPED_TRACE(formula);
    ExpectParseRefusal(fm_sheet_set_formula(wb.handle, 0, 0, 1, formula.c_str()), formula);
    EXPECT_NE(std::string(fm_get_last_error_context()).find("row=0 col=1"), std::string::npos);
    EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=1+2");

    ExpectParseRefusal(fm_sheet_set_formula(wb.handle, 0, 5, 5, formula.c_str()), formula);
    EXPECT_EQ(GetFormula(wb.handle, 5, 5), "");
  }
}

TEST(FormulonCApiFormulaEntry, SetFormulaAcceptedTextAlwaysHasAnR1C1) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  for (const std::string& formula : AcceptedFormulas()) {
    SCOPED_TRACE(formula);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, formula.c_str()), 0) << fm_get_last_error_message();
    int32_t present = 0;
    const char* r1c1 = nullptr;
    EXPECT_EQ(fm_sheet_get_formula_r1c1(wb.handle, 0, 2, 2, &present, &r1c1), 0) << fm_get_last_error_message();
  }
}

// `[Book]Sheet` with no `!` is accepted as a name: verbatim in A1 and R1C1,
// #NAME? (ISREF FALSE), and no external link.
TEST(FormulonCApiFormulaEntry, BracketNameWithoutBangIsAcceptedAsAName) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  constexpr const char* kFormulas[] = {"=[Book.xlsx]Sheet", "=[Book.xlsx]Sheet+1", "=ISREF([Src.xlsx]Data)"};
  for (std::uint32_t row = 0; row < 3U; ++row) {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row, 0, kFormulas[row]), 0) << fm_get_last_error_message();
  }
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  for (std::uint32_t row = 0; row < 3U; ++row) {
    SCOPED_TRACE(kFormulas[row]);
    EXPECT_EQ(GetFormula(wb.handle, row, 0), kFormulas[row]);
    int32_t present = 0;
    const char* r1c1 = nullptr;
    ASSERT_EQ(fm_sheet_get_formula_r1c1(wb.handle, 0, row, 0, &present, &r1c1), 0) << fm_get_last_error_message();
    EXPECT_STREQ(r1c1, kFormulas[row]);  // these formulas read the same in R1C1
    fm_value_t value{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, row, 0, &value), 0);
    if (row < 2U) {
      ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
      EXPECT_EQ(value.u.error_code, 4);  // #NAME?
    } else {
      ASSERT_EQ(value.kind, FM_VALUE_KIND_BOOL);
      EXPECT_EQ(value.u.boolean, 0);
    }
  }
  std::size_t links = 1;
  ASSERT_EQ(fm_workbook_get_external_link_count(wb.handle, &links), 0);
  EXPECT_EQ(links, 0U);
}

TEST(FormulonCApiFormulaEntry, DefinedNameRejectsUnparseableTextAndKeepsState) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(SetDefinedName(wb.handle, "Rate", "Sheet1!$A$1"), 0);
  ASSERT_EQ(SetDefinedName(wb.handle, "Local", "Sheet1!$B$1", 0), 0);
  ASSERT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 2U);
  for (const std::string& formula : RejectedFormulas()) {
    SCOPED_TRACE(formula);
    ExpectParseRefusal(SetDefinedName(wb.handle, "Rate", formula.c_str()), formula);
    ExpectParseRefusal(SetDefinedName(wb.handle, "Fresh", formula.c_str()), formula);
    ExpectParseRefusal(SetDefinedName(wb.handle, "Local", formula.c_str(), 0), formula);
    ExpectParseRefusal(SetDefinedName(wb.handle, "Fresh", formula.c_str(), -1), formula);
  }
  ASSERT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 2U);
  fm_defined_name_t entry = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &entry), 0);
  EXPECT_STREQ(entry.formula, "=Sheet1!$A$1");
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 1, &entry), 0);
  EXPECT_STREQ(entry.formula, "=Sheet1!$B$1");
}

TEST(FormulonCApiFormulaEntry, DefinedNameAcceptsParseableText) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  EXPECT_EQ(SetDefinedName(wb.handle, "Quoted", "'S2'!$A$1"), 0);
  EXPECT_EQ(SetDefinedName(wb.handle, "Missing", "Gone!$A$1"), 0);
  EXPECT_EQ(SetDefinedName(wb.handle, "Const", "1.5"), 0);
  EXPECT_EQ(SetDefinedName(wb.handle, "Local", "'S2'!$A$1", 1), 0);
  ASSERT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 4U);
}

// A name body may be a bare comma list of references, stored as written and
// evaluated as one multi-area reference; a dangling comma is still refused.
TEST(FormulonCApiFormulaEntry, DefinedNameAcceptsABareReferenceUnion) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 4.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 1, 6.0), 0);
  ASSERT_EQ(SetDefinedName(wb.handle, "u", "Sheet1!$A$1,Sheet1!$B$1"), 0) << fm_get_last_error_message();
  ExpectParseRefusal(SetDefinedName(wb.handle, "Fresh", "Sheet1!$A$1,"), "Sheet1!$A$1,");
  fm_defined_name_t entry = FM_STRUCT_INIT(fm_defined_name_t);
  int32_t present = 0;
  ASSERT_EQ(fm_workbook_get_defined_name(wb.handle, "u", FM_DEFINED_NAME_SCOPE_WORKBOOK, &present, &entry), 0);
  ASSERT_EQ(present, 1);
  EXPECT_STREQ(entry.formula, "=Sheet1!$A$1,Sheet1!$B$1");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 0, "=SUM(u)"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 3, 0, "=AREAS(u)"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 2, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 10.0);
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 3, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 2.0);
}

// A name qualified with a sheet that does not define it reaches the
// workbook-scope name and is stored as `[0]!Name`.
TEST(FormulonCApiFormulaEntry, QualifiedWorkbookNameIsStoredWithTheBookQualifier) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  std::size_t second = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Sheet2", 1, &second), 0);
  ASSERT_EQ(SetDefinedName(wb.handle, "wbn", "Sheet1!$A$1:$B$2"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, second, 0, 0, "=ROWS(Sheet1!WBN)"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_EQ(wb.handle->workbook().sheet(second).cell_at(0, 0)->formula_text, "=ROWS([0]!wbn)");
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, second, 0, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 2.0);
}

// A workbook of `profile`.
void MakeProfileWorkbook(WorkbookGuard* wb, const char* profile) {
  ASSERT_EQ(fm_workbook_create_for_profile(profile, &wb->handle), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiFormulaEntry, DefinedNameOpeningWithLocaleR1C1TokenIsRefused) {
  struct Case {
    const char* profile;
    const char* name;
  };
  for (const Case& c : {Case{"win-365-de_DE", "z"}, Case{"win-365-de_DE", "S"}, Case{"win-365-de_DE", "Z2S3"},
                        Case{"win-365-es_ES", "f"}, Case{"win-365-es_MX", "F"}, Case{"win-365-nl_NL", "k"},
                        Case{"win-365-nl_NL", "K"}}) {
    SCOPED_TRACE(std::string(c.profile) + " " + c.name);
    WorkbookGuard wb;
    MakeProfileWorkbook(&wb, c.profile);
    EXPECT_EQ(SetDefinedName(wb.handle, c.name, "Sheet1!$A$1"), static_cast<fm_status_t>(2));
    EXPECT_STREQ(fm_get_last_error_message(), "name is not a valid defined name");
    EXPECT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 0U);
  }
}

TEST(FormulonCApiFormulaEntry, NewDefinedNameOpeningWithProfileR1C1ReferenceIsRefusedOnlyUnderThatProfile) {
  WorkbookGuard de;
  MakeProfileWorkbook(&de, "win-365-de_DE");
  WorkbookGuard en;
  MakeProfileWorkbook(&en, "win-365-en_US");
  for (const char* name : {"Z1S1x", "z1s1"}) {
    SCOPED_TRACE(name);
    EXPECT_EQ(SetDefinedName(de.handle, name, "Sheet1!$A$1"), static_cast<fm_status_t>(2));
    EXPECT_EQ(SetDefinedName(en.handle, name, "Sheet1!$A$1"), 0) << fm_get_last_error_message();
  }
  EXPECT_EQ(count_of(fm_workbook_get_defined_name_count, de.handle), 0U);
  for (const char* name : {"Zeile", "Zone"}) {
    SCOPED_TRACE(name);
    EXPECT_EQ(SetDefinedName(de.handle, name, "Sheet1!$A$1"), 0) << fm_get_last_error_message();
  }
}

TEST(FormulonCApiFormulaEntry, RedefiningNameByCaseAfterProfileSwitchReplacesIt) {
  WorkbookGuard wb;
  MakeProfileWorkbook(&wb, "win-365-en_US");
  ASSERT_EQ(SetDefinedName(wb.handle, "Z1S1x", "Sheet1!$A$1"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-de_DE"), 0) << fm_get_last_error_message();
  ASSERT_EQ(SetDefinedName(wb.handle, "z1s1X", "Sheet1!$A$2"), 0) << fm_get_last_error_message();
  ASSERT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 1U);
  fm_defined_name_t out = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &out), 0);
  EXPECT_STREQ(out.name, "z1s1X");
}

TEST(FormulonCApiFormulaEntry, ScopedDefinedNameIsCheckedPerScope) {
  WorkbookGuard wb;
  MakeProfileWorkbook(&wb, "win-365-en_US");
  ASSERT_EQ(SetDefinedName(wb.handle, "Z1S1x", "Sheet1!$A$1", 0), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-de_DE"), 0) << fm_get_last_error_message();
  // The sheet-scoped entry exists, so it may be redefined; the workbook scope has none, so it is a new name.
  EXPECT_EQ(SetDefinedName(wb.handle, "z1s1x", "Sheet1!$A$2", 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(SetDefinedName(wb.handle, "Z1S1x", "Sheet1!$A$1", -1), static_cast<fm_status_t>(2));
  EXPECT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 1U);
}

TEST(FormulonCApiFormulaEntry, TableNamesOpeningWithProfileR1C1ReferenceAreRefused) {
  WorkbookGuard wb;
  MakeProfileWorkbook(&wb, "win-365-de_DE");
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "Col"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 0, 1.0), 0);
  const char* columns[] = {"Col"};
  std::size_t index = 0;
  EXPECT_EQ(AddTable(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 1, 0}), "Z1S1T", columns, 1, "", 1, 0, &index),
            static_cast<fm_status_t>(2));
  ASSERT_EQ(AddTable(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 1, 0}), "Sales", columns, 1, "", 1, 0, &index), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_rename_table(wb.handle, 0, index, "Z1S1T"), static_cast<fm_status_t>(2));
  EXPECT_EQ(wb.handle->workbook().tables()[index].name, "Sales");
}

// A table over A1:A3 named `table_name` (header Col, data 1 and 2), created under en-US and then
// read under `profile`, since a new table name opening with the profile's R1C1 letters is refused.
void MakeTableWorkbook(WorkbookGuard* wb, const char* profile, const char* table_name) {
  MakeProfileWorkbook(wb, "win-365-en_US");
  ASSERT_EQ(fm_sheet_set_text(wb->handle, 0, 0, 0, "Col"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb->handle, 0, 1, 0, 1.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb->handle, 0, 2, 0, 2.0), 0);
  const char* columns[] = {"Col"};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb->handle, 0, record_arg(fm_cell_rect_t{0, 0, 2, 0}), table_name, columns, 1, "", 1, 0, &index),
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(wb->handle, profile), 0) << fm_get_last_error_message();
}

// Excel takes a calculated column's formula through an entry in one of its cells.
TEST(FormulonCApiFormulaEntry, CalculatedColumnRejectsUnparseableTextAndKeepsState) {
  WorkbookGuard wb;
  MakeTableWorkbook(&wb, "win-365-en_US", "Sales");
  ASSERT_EQ(SetTableColumnCalculatedFormula(wb.handle, 0, 0, 0, "=1+2"), 0) << fm_get_last_error_message();
  for (const std::string& formula : RejectedFormulas()) {
    SCOPED_TRACE(formula);
    ExpectParseRefusal(SetTableColumnCalculatedFormula(wb.handle, 0, 0, 0, formula.c_str()), formula);
    EXPECT_NE(std::string(fm_get_last_error_context()).find("columns[0].calculated_formula"), std::string::npos);
    EXPECT_EQ(GetFormula(wb.handle, 1, 0), "=1+2");
    EXPECT_EQ(wb.handle->workbook().tables()[0].columns[0].calculated_column_formula, "1+2");
  }
}

TEST(FormulonCApiFormulaEntry, TableMayBeRenamedByCaseUnderProfileWhoseR1C1LettersItOpensWith) {
  WorkbookGuard wb;
  MakeTableWorkbook(&wb, "win-365-de_DE", "Z1S1T");
  EXPECT_EQ(fm_sheet_rename_table(wb.handle, 0, 0, "z1s1t"), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_rename_table(wb.handle, 0, 0, "Z1S1U"), static_cast<fm_status_t>(2));
}

TEST(FormulonCApiFormulaEntry, DefinedNameLocaleR1C1TokenIsAcceptedUnderOtherProfiles) {
  struct Case {
    const char* profile;
    const char* name;
  };
  for (const Case& c :
       {Case{"win-365-en_US", "z"}, Case{"win-365-en_US", "s"}, Case{"win-365-en_US", "f"}, Case{"win-365-en_US", "k"},
        Case{"win-365-ja_JP", "z"}, Case{"win-365-ja_JP", "f"}, Case{"win-365-ja_JP", "k"}, Case{"win-365-de_DE", "f"},
        Case{"win-365-es_ES", "z"}, Case{"win-365-nl_NL", "s"}}) {
    SCOPED_TRACE(std::string(c.profile) + " " + c.name);
    WorkbookGuard wb;
    MakeProfileWorkbook(&wb, c.profile);
    EXPECT_EQ(SetDefinedName(wb.handle, c.name, "Sheet1!$A$1"), 0) << fm_get_last_error_message();
  }
}

TEST(FormulonCApiFormulaEntry, DefinedNameRefusedEverywhereForRAndC) {
  for (const char* profile : {"win-365-en_US", "win-365-de_DE", "win-365-es_ES", "win-365-nl_NL"}) {
    WorkbookGuard wb;
    MakeProfileWorkbook(&wb, profile);
    EXPECT_NE(SetDefinedName(wb.handle, "r", "Sheet1!$A$1"), 0) << profile;
    EXPECT_NE(SetDefinedName(wb.handle, "c", "Sheet1!$A$1"), 0) << profile;
  }
}

TEST(FormulonCApiFormulaEntry, LoadedDefinedNameOpeningWithLocaleR1C1TokenIsKept) {
  WorkbookGuard source;
  MakeProfileWorkbook(&source, "win-365-de_DE");
  // Workbook::set_defined_names is the readers' ingestion point and stores names as given.
  formulon::DefinedName entry;
  entry.name = "z";
  entry.formula = "Sheet1!$A$1";
  source.handle->workbook().set_defined_names({entry});

  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  WorkbookGuard loaded;
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &loaded.handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(loaded.handle, "win-365-de_DE"), 0) << fm_get_last_error_message();
  ASSERT_EQ(count_of(fm_workbook_get_defined_name_count, loaded.handle), 1U);
  fm_defined_name_t out = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(loaded.handle, 0, &out), 0);
  EXPECT_STREQ(out.name, "z");
  // The loaded name stays editable under its own spelling; a new one is still refused.
  EXPECT_EQ(SetDefinedName(loaded.handle, "z", "Sheet1!$A$2"), 0) << fm_get_last_error_message();
  EXPECT_NE(SetDefinedName(loaded.handle, "s", "Sheet1!$A$2"), 0);
  EXPECT_EQ(count_of(fm_workbook_get_defined_name_count, loaded.handle), 1U);
}

TEST(FormulonCApiFormulaEntry, TableNamedLikeLocaleR1C1TokenRefusesItsReferenceOnEntry) {
  struct Case {
    const char* profile;
    const char* table;
  };
  for (const Case& c : {Case{"win-365-es_ES", "F"}, Case{"win-365-nl_NL", "K"}}) {
    SCOPED_TRACE(std::string(c.profile) + " " + c.table);
    WorkbookGuard wb;
    MakeTableWorkbook(&wb, c.profile, c.table);
    for (const std::string body : {"SUM(%s[Col])", "SUM(%s[[#Data],[Col]])"}) {
      std::string formula = "=" + body;
      formula.replace(formula.find("%s"), 2, c.table);
      SCOPED_TRACE(formula);
      ExpectParseRefusal(fm_sheet_set_formula(wb.handle, 0, 0, 3, formula.c_str()), formula);
      EXPECT_EQ(GetFormula(wb.handle, 0, 3), "");
    }
  }
}

TEST(FormulonCApiFormulaEntry, TableReferenceInStoredFormulaFieldsIsRefusedUnderItsLocale) {
  WorkbookGuard wb;
  MakeTableWorkbook(&wb, "win-365-es_ES", "F");
  const std::string formula = "=SUM(F[Col])";
  ExpectParseRefusal(SetDefinedName(wb.handle, "Rate", formula.c_str()), formula);
  EXPECT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 0U);
}

TEST(FormulonCApiFormulaEntry, ThisRowReferenceInsideTableNamedLikeLocaleR1C1TokenIsAccepted) {
  WorkbookGuard wb;
  MakeProfileWorkbook(&wb, "win-365-en_US");
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "Col"), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 1, "Other"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 0, 1.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 0, 2.0), 0);
  const char* columns[] = {"Col", "Other"};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 2, 1}), "F", columns, 2, "", 1, 0, &index), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-es_ES"), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 1, "=[@Col]"), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiFormulaEntry, TableReferenceOpeningWithR1C1TokenIsAcceptedOutsideItsLocale) {
  for (const auto& [profile, table] : {std::pair<const char*, const char*>{"win-365-en_US", "F"},
                                       {"win-365-ja_JP", "K"},
                                       {"win-365-de_DE", "F"},
                                       {"win-365-de_DE", "K"},
                                       {"win-365-es_ES", "K"},
                                       {"win-365-nl_NL", "F"}}) {
    SCOPED_TRACE(std::string(profile) + " " + table);
    WorkbookGuard wb;
    MakeTableWorkbook(&wb, profile, table);
    const std::string formula = std::string("=SUM(") + table + "[Col])";
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 3, formula.c_str()), 0) << fm_get_last_error_message();
  }
}

TEST(FormulonCApiFormulaEntry, LoadedFormulaReferencingTableNamedLikeLocaleR1C1TokenStillEvaluates) {
  WorkbookGuard source;
  MakeTableWorkbook(&source, "win-365-es_ES", "F");
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 3, "=SUM(F[Col])"));

  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  WorkbookGuard loaded;
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &loaded.handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 3, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 3.0);
}

fm_cf_rule_t MakeCfRule(const fm_cell_rect_t* sqref, const char* formula1, const char* formula2) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = formula1;
  rule.formula2 = formula2;
  rule.ranges = sqref;
  rule.range_count = 1;
  return rule;
}

TEST(FormulonCApiFormulaEntry, CfAddRuleRejectsUnparseableFormulasAndKeepsState) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const fm_cell_rect_t sqref{0, 0, 9, 0};
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "A1>0", nullptr)), ignored_id()), 0);
  for (const std::string& formula : RejectedFormulas()) {
    SCOPED_TRACE(formula);
    ExpectParseRefusal(
        fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, formula.c_str(), nullptr)), ignored_id()),
        formula);
    EXPECT_NE(std::string(fm_get_last_error_context()).find("formula1"), std::string::npos);
    ExpectParseRefusal(
        fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "A1>0", formula.c_str())), ignored_id()),
        formula);
    EXPECT_NE(std::string(fm_get_last_error_context()).find("formula2"), std::string::npos);
  }
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 1U);
}

TEST(FormulonCApiFormulaEntry, CfAddRuleAcceptsParseableFormulasAndRefusesEmptyOnes) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const fm_cell_rect_t sqref{0, 0, 9, 0};
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "'S2'!$A$1>0", nullptr)), ignored_id()),
            0);
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "Gone!$A$1>0", nullptr)), ignored_id()),
            0);
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "", nullptr)), ignored_id()),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "A1>0", "")), ignored_id()),
            FM_STATUS_INVALID_ARGUMENT);
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 2U);
}

constexpr std::int32_t kCfvoNumber = 0;
constexpr std::int32_t kCfvoPercent = 1;
constexpr std::int32_t kCfvoPercentile = 2;
constexpr std::int32_t kCfvoFormula = 5;

enum class ThresholdPayload : std::uint8_t { kColorScale2, kColorScale3, kDataBar, kIconSet };

// A CF rule whose threshold at `slot` holds `text` as `type`; the other thresholds are min / max (a colour scale's
// middle is percentile 50, an icon set's floor and thresholds percent 0 / 33 / 67).
struct ThresholdRule {
  fm_cfvo_t cfvos[3]{};
  fm_color_t colors[3]{};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
};

void BuildThresholdRule(ThresholdRule* out, const fm_cell_rect_t* range, ThresholdPayload payload, std::size_t slot,
                        std::int32_t type, const char* text) {
  const bool three = payload == ThresholdPayload::kColorScale3 || payload == ThresholdPayload::kIconSet;
  for (fm_cfvo_t& cfvo : out->cfvos) {
    cfvo.gte = FM_TRISTATE_TRUE;
  }
  if (payload == ThresholdPayload::kIconSet) {
    out->cfvos[0] = {1, FM_TRISTATE_TRUE, "0"};
    out->cfvos[1] = {1, FM_TRISTATE_TRUE, "33"};
    out->cfvos[2] = {1, FM_TRISTATE_TRUE, "67"};
  } else {
    out->cfvos[0].type = 3;  // Min
    out->cfvos[1] = three ? fm_cfvo_t{2, FM_TRISTATE_TRUE, "50"} : fm_cfvo_t{4, FM_TRISTATE_TRUE, nullptr};
    out->cfvos[2].type = 4;  // Max
  }
  out->cfvos[slot] = {type, FM_TRISTATE_TRUE, text};
  for (fm_color_t& color : out->colors) {
    color.kind = FM_COLOR_KIND_RGB;
    color.argb = 0xFF63BE7BU;
  }
  fm_cf_rule_t& rule = out->rule;
  rule.ranges = range;
  rule.range_count = 1;
  switch (payload) {
    case ThresholdPayload::kColorScale2:
    case ThresholdPayload::kColorScale3:
      rule.type = 2;  // ColorScale
      rule.color_scale_thresholds = out->cfvos;
      rule.color_scale_colors = out->colors;
      rule.color_scale_count = three ? 3U : 2U;
      break;
    case ThresholdPayload::kDataBar:
      rule.type = 3;  // DataBar
      rule.has_data_bar = 1;
      rule.data_bar_fill.kind = FM_COLOR_KIND_RGB;
      rule.data_bar_fill.argb = 0xFF638EC6U;
      rule.data_bar_show_value = FM_TRISTATE_TRUE;
      rule.data_bar_min = out->cfvos[0];
      rule.data_bar_max = out->cfvos[1];
      break;
    case ThresholdPayload::kIconSet:
      rule.type = 4;  // IconSet
      rule.has_icon_set = 1;
      rule.has_icon_set_floor = 1;
      rule.icon_set_floor = out->cfvos[0];
      rule.icon_set_thresholds = &out->cfvos[1];
      rule.icon_set_threshold_count = 2;
      rule.icon_set_show_value = FM_TRISTATE_TRUE;
      rule.icon_set_percent = FM_TRISTATE_TRUE;
      break;
  }
}

// A patch setting every threshold of `from`'s payload.
void SetThresholdPatch(const ThresholdRule& from, ThresholdPayload payload, fm_cf_rule_patch_t* patch) {
  switch (payload) {
    case ThresholdPayload::kColorScale2:
    case ThresholdPayload::kColorScale3:
      patch->color_scale.thresholds_op = FM_PATCH_OP_SET;
      patch->color_scale.thresholds = from.cfvos;
      patch->color_scale.thresholds_count = from.rule.color_scale_count;
      break;
    case ThresholdPayload::kDataBar:
      patch->data_bar.min_op = FM_PATCH_OP_SET;
      patch->data_bar.min = from.rule.data_bar_min;
      patch->data_bar.max_op = FM_PATCH_OP_SET;
      patch->data_bar.max = from.rule.data_bar_max;
      break;
    case ThresholdPayload::kIconSet:
      patch->icon_set.floor_op = FM_PATCH_OP_SET;
      patch->icon_set.floor = from.rule.icon_set_floor;
      patch->icon_set.thresholds_op = FM_PATCH_OP_SET;
      patch->icon_set.thresholds = from.rule.icon_set_thresholds;
      patch->icon_set.thresholds_count = from.rule.icon_set_threshold_count;
      break;
  }
}

fm_data_validation_t MakeValidation(const fm_cell_rect_t* range, std::uint8_t type, const char* formula1,
                                    const char* formula2) {
  fm_data_validation_t v = FM_STRUCT_INIT(fm_data_validation_t);
  v.ranges = range;
  v.range_count = 1;
  v.type = type;
  v.formula1 = formula1;
  v.formula2 = formula2;
  return v;
}

TEST(FormulonCApiFormulaEntry, AddValidationRejectsUnparseableFormulasAndKeepsState) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const fm_cell_rect_t range{0, 0, 9, 0};
  ASSERT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, 1, "0", "10")), ignored_id()), 0);
  for (const std::string& formula : RejectedFormulas()) {
    SCOPED_TRACE(formula);
    ExpectParseRefusal(fm_sheet_add_validation(
                           wb.handle, 0, record_arg(MakeValidation(&range, 1, formula.c_str(), "10")), ignored_id()),
                       formula);
    EXPECT_NE(std::string(fm_get_last_error_context()).find("formula1"), std::string::npos);
    ExpectParseRefusal(fm_sheet_add_validation(
                           wb.handle, 0, record_arg(MakeValidation(&range, 1, "0", formula.c_str())), ignored_id()),
                       formula);
    EXPECT_NE(std::string(fm_get_last_error_context()).find("formula2"), std::string::npos);
  }
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_validation_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 1U);
}

TEST(FormulonCApiFormulaEntry, AddValidationAcceptsEveryListAndScalarShape) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const fm_cell_rect_t range{0, 0, 9, 0};
  constexpr std::uint8_t kList = 3;
  EXPECT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kList, "\"a,b,c\"", nullptr)),
                                    ignored_id()),
            0);
  EXPECT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kList, "'S2'!$A$1:$A$5", nullptr)),
                                    ignored_id()),
            0);
  EXPECT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kList, "Gone!$A$1:$A$5", nullptr)),
                                    ignored_id()),
            0);
  EXPECT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kList, "ListName", nullptr)),
                                    ignored_id()),
            0);
  EXPECT_EQ(
      fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, 1, "-3.5", "TODAY()")), ignored_id()), 0);
  EXPECT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, 7, "ISNUMBER(A1)", nullptr)),
                                    ignored_id()),
            0);
  EXPECT_EQ(
      fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, 0, nullptr, nullptr)), ignored_id()), 0);
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_validation_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 7U);
}

// Excel repairs a saved book whose rule formula holds a LAMBDA, so a rule formula refuses one wherever it stands.
TEST(FormulonCApiFormulaEntry, RuleFormulaHoldingALambdaIsRefused) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const fm_cell_rect_t range{0, 0, 9, 0};
  for (const std::string formula :
       {"=LAMBDA(r,r>0)(A1)", "=LAMBDA(r,r>0)", "=LET(f,LAMBDA(r,r),A1>0)", "=SUM(MAP(A1:B1,LAMBDA(r,r)))>0"}) {
    SCOPED_TRACE(formula);
    ExpectParseRefusal(
        fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&range, formula.c_str(), nullptr)), ignored_id()),
        formula);
    fm_parse_error_info_t err = FM_STRUCT_INIT(fm_parse_error_info_t);
    int32_t present = 0;
    ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
    EXPECT_EQ(err.code, FM_PARSE_ERROR_CODE_ENTRY_LAMBDA_IN_RULE);
    ExpectParseRefusal(fm_sheet_add_validation(
                           wb.handle, 0, record_arg(MakeValidation(&range, 7, formula.c_str(), nullptr)), ignored_id()),
                       formula);
    ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
    EXPECT_EQ(err.code, FM_PARSE_ERROR_CODE_ENTRY_LAMBDA_IN_RULE);
  }
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);
  ASSERT_EQ(fm_sheet_get_validation_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);
}

// A defined name may hold a LAMBDA, and a rule or a threshold may call that name.
TEST(FormulonCApiFormulaEntry, LambdaHeldByANameIsAccepted) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
  name.name = "wpos";
  name.formula = "=LAMBDA(r,r>0)";
  name.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &name), 0) << fm_get_last_error_message();
  const fm_cell_rect_t range{0, 0, 9, 0};
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&range, "wpos(A1)", nullptr)), ignored_id()), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(
      fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, 7, "wpos(A1)", nullptr)), ignored_id()),
      0)
      << fm_get_last_error_message();
  ThresholdRule icons;
  BuildThresholdRule(&icons, &range, ThresholdPayload::kIconSet, 1, kCfvoFormula, "wpos(A1)");
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &icons.rule, ignored_id()), 0) << fm_get_last_error_message();
}

// Excel repairs a saved book whose threshold text holds a LAMBDA, of every threshold kind that holds a formula: a
// formula threshold, or formula text under a number, percent or percentile one. The same text without a LAMBDA is
// stored.
TEST(FormulonCApiFormulaEntry, ThresholdFormulaHoldingALambdaIsRefused) {
  const struct {
    ThresholdPayload payload;
    std::size_t slot;
    std::int32_t type;
    const char* add_field;
    const char* update_field;
  } kKinds[] = {
      {ThresholdPayload::kColorScale2, 0, kCfvoFormula, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale2, 1, kCfvoFormula, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale3, 0, kCfvoFormula, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale3, 1, kCfvoFormula, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale3, 2, kCfvoFormula, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale2, 1, kCfvoNumber, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale2, 1, kCfvoPercent, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kColorScale2, 1, kCfvoPercentile, "rule.color_scale_thresholds[", "color_scale.thresholds["},
      {ThresholdPayload::kDataBar, 0, kCfvoFormula, "rule.data_bar_min.", "data_bar.min."},
      {ThresholdPayload::kDataBar, 1, kCfvoFormula, "rule.data_bar_max.", "data_bar.max."},
      {ThresholdPayload::kDataBar, 1, kCfvoNumber, "rule.data_bar_max.", "data_bar.max."},
      {ThresholdPayload::kIconSet, 0, kCfvoFormula, "rule.icon_set_floor.", "icon_set.floor."},
      {ThresholdPayload::kIconSet, 1, kCfvoFormula, "rule.icon_set_thresholds[", "icon_set.thresholds["},
      {ThresholdPayload::kIconSet, 1, kCfvoNumber, "rule.icon_set_thresholds[", "icon_set.thresholds["},
  };
  const std::string lambda = "LAMBDA(r,r)(3)";
  for (const auto& kind : kKinds) {
    SCOPED_TRACE(std::string(kind.add_field) + " slot " + std::to_string(kind.slot) + " type " +
                 std::to_string(kind.type));
    WorkbookGuard wb;
    MakeWorkbook(&wb);
    const fm_cell_rect_t range{0, 0, 9, 0};
    ThresholdRule refused;
    BuildThresholdRule(&refused, &range, kind.payload, kind.slot, kind.type, lambda.c_str());
    ExpectParseRefusal(fm_sheet_add_cf_rule(wb.handle, 0, &refused.rule, ignored_id()), lambda);
    fm_parse_error_info_t err = FM_STRUCT_INIT(fm_parse_error_info_t);
    int32_t present = 0;
    ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
    EXPECT_EQ(err.code, FM_PARSE_ERROR_CODE_ENTRY_LAMBDA_IN_RULE);
    EXPECT_NE(std::string(fm_get_last_error_context()).find(kind.add_field), std::string::npos)
        << fm_get_last_error_context();
    std::size_t count = 0;
    ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
    EXPECT_EQ(count, 0U);

    ThresholdRule control;
    BuildThresholdRule(&control, &range, kind.payload, kind.slot, kind.type, "ABS(3)");
    const char* id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &control.rule, &id), 0) << fm_get_last_error_message();
    const std::string control_id = id;

    fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    SetThresholdPatch(refused, kind.payload, &patch);
    ExpectParseRefusal(fm_sheet_update_cf_rule(wb.handle, 0, control_id.c_str(), &patch), lambda);
    ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
    EXPECT_EQ(err.code, FM_PARSE_ERROR_CODE_ENTRY_LAMBDA_IN_RULE);
    EXPECT_NE(std::string(fm_get_last_error_context()).find(kind.update_field), std::string::npos)
        << fm_get_last_error_context();
    ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
    EXPECT_EQ(count, 1U);
  }
}

// An update checks the formulas it sets and none it keeps, on a conditional format and a validation alike: a loaded
// rule holding a formula entry refuses stays editable in every other field.
TEST(FormulonCApiFormulaEntry, UpdateChecksOnlyTheFormulasItSets) {
  const struct {
    const char* stored;
    const char* entered;
    std::int32_t code;
  } kRows[] = {
      {"_xlfn.LAMBDA(_xlpm.r,_xlpm.r>0)(A1)", "=LAMBDA(r,r>0)(A1)", FM_PARSE_ERROR_CODE_ENTRY_LAMBDA_IN_RULE},
      {"GOTO(A1)", "=GOTO(A1)", FM_PARSE_ERROR_CODE_ENTRY_MACRO_CALL},
  };
  for (const auto& row : kRows) {
    SCOPED_TRACE(row.stored);
    WorkbookGuard wb;
    MakeWorkbook(&wb);
    formulon::Sheet& sheet = wb.handle->workbook().sheet(0);
    formulon::cf::ConditionalFormat block;
    block.sqref = {formulon::cf::CFCellRange{formulon::CellAddress{0, 0}, formulon::CellAddress{9, 0}}};
    formulon::cf::CFRule expression;
    expression.type = formulon::cf::RuleType::Expression;
    expression.priority = 1;
    expression.formula1 = row.stored;
    block.rules.push_back(expression);
    formulon::cf::CFRule icons;
    icons.type = formulon::cf::RuleType::IconSet;
    icons.priority = 2;
    icons.icon_set.emplace();
    icons.icon_set->thresholds = {{formulon::cf::CfvoType::Percent, "33", true},
                                  {formulon::cf::CfvoType::Formula, row.stored, true}};
    block.rules.push_back(icons);
    formulon::cf::CFRule scale;
    scale.type = formulon::cf::RuleType::ColorScale;
    scale.priority = 3;
    scale.color_scale.emplace();
    scale.color_scale->thresholds = {{formulon::cf::CfvoType::Min, "", true},
                                     {formulon::cf::CfvoType::Formula, row.stored, true}};
    scale.color_scale->colors = {{255, 0, 0, 255}, {0, 255, 0, 255}};
    block.rules.push_back(scale);
    formulon::cf::CFRule bar;
    bar.type = formulon::cf::RuleType::DataBar;
    bar.priority = 4;
    bar.data_bar.emplace();
    bar.data_bar->min = {formulon::cf::CfvoType::Formula, row.stored, true};
    bar.data_bar->max = {formulon::cf::CfvoType::Max, "", true};
    block.rules.push_back(bar);
    sheet.mutable_conditional_formats().push_back(block);
    formulon::DataValidation dv;
    dv.ranges.push_back(formulon::MergeRange{0, 1, 9, 1});
    dv.type = 7;  // custom
    dv.formula1 = row.stored;
    sheet.mutable_validations().push_back(dv);

    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &rule), 0);
    const std::string cf_id = rule.id;
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 1, &rule), 0);
    const std::string icons_id = rule.id;
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 2, &rule), 0);
    const std::string scale_id = rule.id;
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 3, &rule), 0);
    const std::string bar_id = rule.id;
    fm_data_validation_t validation = FM_STRUCT_INIT(fm_data_validation_t);
    ASSERT_EQ(fm_sheet_get_validation_at(wb.handle, 0, 0, &validation), 0);
    const std::string dv_id = validation.id;

    fm_cf_rule_patch_t stop = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    stop.stop_if_true_op = FM_PATCH_OP_SET;
    stop.stop_if_true = 1;
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, cf_id.c_str(), &stop), 0) << fm_get_last_error_message();
    const fm_cell_rect_t moved{0, 2, 9, 2};
    fm_cf_rule_patch_t ranges = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    ranges.ranges_op = FM_PATCH_OP_SET;
    ranges.ranges = &moved;
    ranges.range_count = 1;
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, cf_id.c_str(), &ranges), 0) << fm_get_last_error_message();
    fm_cf_rule_patch_t show = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    show.icon_set.show_value_op = FM_PATCH_OP_SET;
    show.icon_set.show_value = 0;
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, icons_id.c_str(), &show), 0) << fm_get_last_error_message();
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, scale_id.c_str(), &stop), 0) << fm_get_last_error_message();
    fm_cf_rule_patch_t bar_show = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    bar_show.data_bar.show_value_op = FM_PATCH_OP_SET;
    bar_show.data_bar.show_value = 0;
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, bar_id.c_str(), &bar_show), 0) << fm_get_last_error_message();
    fm_data_validation_patch_t title = FM_STRUCT_INIT(fm_data_validation_patch_t);
    title.error_title_op = FM_PATCH_OP_SET;
    title.error_title = "t";
    EXPECT_EQ(fm_sheet_update_validation(wb.handle, 0, dv_id.c_str(), &title), 0) << fm_get_last_error_message();

    for (const formulon::cf::ConditionalFormat& kept : sheet.conditional_formats()) {
      for (const formulon::cf::CFRule& r : kept.rules) {
        if (r.type == formulon::cf::RuleType::Expression) {
          EXPECT_EQ(r.formula1, std::optional<std::string>(row.stored));
        } else if (r.type == formulon::cf::RuleType::ColorScale) {
          ASSERT_TRUE(r.color_scale.has_value());
          EXPECT_EQ(r.color_scale->thresholds[1].value, row.stored);
        } else if (r.type == formulon::cf::RuleType::DataBar) {
          ASSERT_TRUE(r.data_bar.has_value());
          EXPECT_EQ(r.data_bar->min.value, row.stored);
        } else {
          ASSERT_TRUE(r.icon_set.has_value());
          EXPECT_EQ(r.icon_set->thresholds[1].value, row.stored);
        }
      }
    }
    EXPECT_EQ(sheet.validations()[0].formula1, row.stored);

    fm_cf_rule_patch_t set = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    set.formula1_op = FM_PATCH_OP_SET;
    set.formula1 = row.entered;
    ExpectParseRefusal(fm_sheet_update_cf_rule(wb.handle, 0, cf_id.c_str(), &set), row.entered);
    fm_parse_error_info_t err = FM_STRUCT_INIT(fm_parse_error_info_t);
    int32_t present = 0;
    ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
    EXPECT_EQ(err.code, row.code);
    fm_data_validation_patch_t dv_set = FM_STRUCT_INIT(fm_data_validation_patch_t);
    dv_set.formula1_op = FM_PATCH_OP_SET;
    dv_set.formula1 = row.entered;
    ExpectParseRefusal(fm_sheet_update_validation(wb.handle, 0, dv_id.c_str(), &dv_set), row.entered);
    ASSERT_EQ(fm_get_last_parse_error(&present, &err), 0);
    EXPECT_EQ(err.code, row.code);
  }
}

// The setters the refused list above does not run through: a tab outside a text constant is refused and changes
// nothing, one inside is kept.
constexpr const char* kTabOutside = "=1+\tSUM(1,2)";
constexpr const char* kTabInside = "=\"a\tb\"&\"c\"";

TEST(FormulonCApiFormulaEntry, TabInAnArrayOrBlockFormulaIsRefusedOutsideText) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=1+2"), 0);
  const fm_cell_rect_t block{0, 0, 1, 0};
  fm_cell_entry_t cells[2] = {};
  cells[0].formula = "=5";
  cells[1].formula = kTabOutside;
  ExpectParseRefusal(fm_sheet_set_array_formula(wb.handle, 0, &block, kTabOutside), kTabOutside);
  ExpectParseRefusal(fm_sheet_set_cell_block(wb.handle, 0, &block, cells, 2), kTabOutside);
  EXPECT_EQ(GetFormula(wb.handle, 0, 0), "=1+2");
  EXPECT_EQ(GetFormula(wb.handle, 1, 0), "");

  cells[1].formula = kTabInside;
  ASSERT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &block, cells, 2), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 1, 0), kTabInside);
  const fm_cell_rect_t array{0, 2, 1, 2};
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, &array, kTabInside), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 0, 2), kTabInside);
}

TEST(FormulonCApiFormulaEntry, TabInANameOrRuleFormulaIsRefusedOutsideText) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(SetDefinedName(wb.handle, "Label", kTabInside), 0) << fm_get_last_error_message();
  fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &name), 0);
  EXPECT_STREQ(name.formula, kTabInside);

  const fm_cell_rect_t range{0, 0, 9, 0};
  const char* id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&range, kTabInside, nullptr)), &id), 0)
      << fm_get_last_error_message();
  const std::string rule_id = id;
  fm_cf_rule_patch_t rule_patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  rule_patch.formula1_op = FM_PATCH_OP_SET;
  rule_patch.formula1 = kTabOutside;
  ExpectParseRefusal(fm_sheet_update_cf_rule(wb.handle, 0, rule_id.c_str(), &rule_patch), kTabOutside);
  ExpectParseRefusal(fm_sheet_update_cf_rule_at(wb.handle, 0, 0, &rule_patch), kTabOutside);
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &rule), 0);
  EXPECT_STREQ(rule.formula1, kTabInside);

  ThresholdRule scale;
  BuildThresholdRule(&scale, &range, ThresholdPayload::kColorScale2, 1, kCfvoFormula, kTabOutside);
  ExpectParseRefusal(fm_sheet_add_cf_rule(wb.handle, 0, &scale.rule, ignored_id()), kTabOutside);
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 1U);

  constexpr std::uint8_t kCustom = 7;
  ASSERT_EQ(
      fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kCustom, kTabInside, nullptr)), &id), 0)
      << fm_get_last_error_message();
  const std::string validation_id = id;
  fm_data_validation_patch_t validation_patch = FM_STRUCT_INIT(fm_data_validation_patch_t);
  validation_patch.formula1_op = FM_PATCH_OP_SET;
  validation_patch.formula1 = kTabOutside;
  ExpectParseRefusal(fm_sheet_update_validation(wb.handle, 0, validation_id.c_str(), &validation_patch), kTabOutside);
  fm_data_validation_t validation = FM_STRUCT_INIT(fm_data_validation_t);
  ASSERT_EQ(fm_sheet_get_validation_at(wb.handle, 0, 0, &validation), 0);
  EXPECT_STREQ(validation.formula1, kTabInside);
}

TEST(FormulonCApiFormulaEntry, TabInATableFormulaIsRefusedOutsideText) {
  WorkbookGuard wb;
  MakeTableWorkbook(&wb, "win-365-en_US", "Sales");
  fm_table_column_patch_t column{};
  fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
  patch.totals_row_op = FM_PATCH_OP_SET;
  patch.totals_row = 1;
  patch.columns_op = FM_PATCH_OP_SET;
  patch.columns = &column;
  patch.columns_count = 1;
  column.totals_row_function_op = FM_PATCH_OP_SET;
  column.totals_row_function = FM_TABLE_TOTALS_ROW_FUNCTION_CUSTOM;
  column.totals_row_formula_op = FM_PATCH_OP_SET;
  column.totals_row_formula = kTabOutside;
  ExpectParseRefusal(fm_sheet_update_table(wb.handle, 0, 0, &patch), kTabOutside);
  EXPECT_FALSE(wb.handle->workbook().tables()[0].totals_row);
  EXPECT_EQ(GetFormula(wb.handle, 3, 0), "");
  column.totals_row_formula = kTabInside;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 3, 0), kTabInside);

  column = fm_table_column_patch_t{};
  column.calculated_formula_op = FM_PATCH_OP_SET;
  column.calculated_formula = kTabOutside;
  ExpectParseRefusal(fm_sheet_update_table(wb.handle, 0, 0, &patch), kTabOutside);
  EXPECT_EQ(GetFormula(wb.handle, 1, 0), "");
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 1, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 1.0);
  column.calculated_formula = kTabInside;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 1, 0), kTabInside);
}

TEST(FormulonCApiFormulaEntry, EveryFormulaSetterStoresTheEnteredSpelling) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  // Cell, defined name, CF rule and DV rule all take the spelling a cell does.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=SUM( +1.50 , 1E3 ) "), 0);
  EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=SUM( 1.5, 1000 )");

  ASSERT_EQ(SetDefinedName(wb.handle, "Rate", "=Sheet1!$A$1+-0 "), 0);
  ASSERT_EQ(SetDefinedName(wb.handle, "Local", " 1+ +5", 0), 0);
  fm_defined_name_t entry = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &entry), 0);
  EXPECT_STREQ(entry.formula, "=Sheet1!$A$1+0");
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 1, &entry), 0);
  EXPECT_STREQ(entry.formula, "= 1+ 5");

  const fm_cell_rect_t sqref{0, 0, 9, 0};
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "=$A$1>+1.50", "{1, 2}")), ignored_id()),
            0);
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &rule), 0);
  EXPECT_STREQ(rule.formula1, "=$A$1>1.5");
  EXPECT_STREQ(rule.formula2, "={1,2}");

  const fm_cell_rect_t range{0, 0, 9, 0};
  constexpr std::uint8_t kList = 3;
  constexpr std::uint8_t kCustom = 7;
  ASSERT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kList, "\"1.50,1E3,+5\"", nullptr)),
                                    ignored_id()),
            0);
  ASSERT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&range, kList, "+$A$1:$A$3", nullptr)),
                                    ignored_id()),
            0);
  ASSERT_EQ(fm_sheet_add_validation(
                wb.handle, 0, record_arg(MakeValidation(&range, kList, "OFFSET($A$1,+0,-0,1E3/1E3+2,1)", nullptr)),
                ignored_id()),
            0);
  ASSERT_EQ(
      fm_sheet_add_validation(
          wb.handle, 0, record_arg(MakeValidation(&range, kCustom, "SUM(A1 : A2)>-1E-309", nullptr)), ignored_id()),
      0);
  const char* const expected[] = {"=\"1.50,1E3,+5\"", "=+$A$1:$A$3", "=OFFSET($A$1,0,0,1000/1000+2,1)",
                                  "=SUM(A1:A2)>0"};
  for (std::uint32_t i = 0; i < 4U; ++i) {
    fm_data_validation_t v = FM_STRUCT_INIT(fm_data_validation_t);
    ASSERT_EQ(fm_sheet_get_validation_at(wb.handle, 0, i, &v), 0);
    EXPECT_STREQ(v.formula1, expected[i]);
  }
}

// A 3-D span typed last-to-first is stored in tab order by every setter; an
// external span is ordered by a loaded link's sheet list, so one whose sheet
// names were all added by entry stays as typed. A span with an end that is no
// local sheet is a name before a qualified reference.
TEST(FormulonCApiFormulaEntry, ReversedSheetSpanIsStoredInTabOrder) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 1, 0, 0, 2.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 2, 0, 0, 3.0), 0);
  // Two references that create the link `Src.xlsx` with sheets X then Y.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 5, "=[Src.xlsx]X!A1+[Src.xlsx]Y!A1"), 0);
  const std::pair<const char*, const char*> cases[] = {
      {"=SUM(Data:Sheet1!A1)", "=SUM(Sheet1:Data!A1)"},
      {"=SUM(data:sheet1!A1)", "=SUM(Sheet1:Data!A1)"},
      {"=SUM('S2:Sheet1'!A1)", "=SUM('Sheet1:S2'!A1)"},
      {"=SUM(Sheet1:Data!A1)", "=SUM(Sheet1:Data!A1)"},
      {"=SUM([Src.xlsx]Y:X!A1)", "=SUM([Src.xlsx]Y:X!A1)"},
      {"=SUM('[Src.xlsx]Y:X'!A1)", "=SUM('[Src.xlsx]Y:X'!A1)"},
      {"=SUM([Other.xlsx]B:A!A1)", "=SUM([Other.xlsx]B:A!A1)"},
      {"=SUM(Data:Nope!A1)", "=SUM(Data:Nope!A1)"},
  };
  std::uint32_t row = 10;
  for (const auto& [typed, stored] : cases) {
    SCOPED_TRACE(typed);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row, 2, typed), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(wb.handle, row, 2), stored);
    ++row;
  }
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 10, 2, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 2.0);

  ASSERT_EQ(SetDefinedName(wb.handle, "Span", "=SUM(Data:Sheet1!$A$1)"), 0);
  fm_defined_name_t entry = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &entry), 0);
  EXPECT_STREQ(entry.formula, "=SUM(Sheet1:Data!$A$1)");

  const fm_cell_rect_t sqref{0, 0, 9, 0};
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "=SUM(Data:Sheet1!$A$1)>0", nullptr)),
                                 ignored_id()),
            0);
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &rule), 0);
  EXPECT_STREQ(rule.formula1, "=SUM(Sheet1:Data!$A$1)>0");

  constexpr std::uint8_t kCustom = 7;
  ASSERT_EQ(
      fm_sheet_add_validation(
          wb.handle, 0, record_arg(MakeValidation(&sqref, kCustom, "SUM(Data:Sheet1!$A$1)>0", nullptr)), ignored_id()),
      0);
  fm_data_validation_t v = FM_STRUCT_INIT(fm_data_validation_t);
  ASSERT_EQ(fm_sheet_get_validation_at(wb.handle, 0, 0, &v), 0);
  EXPECT_STREQ(v.formula1, "=SUM(Sheet1:Data!$A$1)>0");
}

// Excel stores the span A:C in the source's tab order; entering C then A
// first says nothing about that order, so a span typed A:C is kept.
TEST(FormulonCApiFormulaEntry, SpanTypedInTabOrderIsKeptAfterReversedSingleEntries) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "='/d/[Src.xlsx]C'!A1"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "='/d/[Src.xlsx]A'!A1"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 0, "=SUM('/d/[Src.xlsx]A:C'!A1)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 2, 0), "=SUM('/d/[Src.xlsx]A:C'!A1)");
}

// Whitespace Excel keeps is stored as typed; spaces before a line feed go.
TEST(FormulonCApiFormulaEntry, EnteredWhitespaceTakesTheStoredSpelling) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const std::pair<const char*, const char*> cases[] = {
      {"=1+ (2)", "=1+ (2)"},
      {"=SUM(1\n)", "=SUM(1\n)"},
      {"=NOW( )", "=NOW( )"},
      {"=1+ \n2", "=1+\n2"},
      {"=LET(x, 1,\n x)", "=LET(x, 1,\n x)"},
      {"=(A1, A2)", "=(A1, A2)"},
  };
  std::uint32_t row = 10;
  for (const auto& [typed, stored] : cases) {
    SCOPED_TRACE(typed);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row, 2, typed), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(wb.handle, row, 2), stored);
    ++row;
  }
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  for (const auto& [r, expected] : {std::pair<std::uint32_t, double>{10, 3.0}, {11, 1.0}, {13, 3.0}, {14, 1.0}}) {
    fm_value_t value{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, r, 2, &value), 0);
    ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER) << "row " << r;
    EXPECT_EQ(value.u.number, expected) << "row " << r;
  }
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 15, 2, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(value.u.error_code, 2);  // #VALUE!
}

// Names, references, errors and booleans take the spelling Excel stores on
// entry, an unknown function the first one the workbook saw; strings and
// whitespace stay as typed.
TEST(FormulonCApiFormulaEntry, EnteredNamesAndReferencesTakeTheStoredSpelling) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  const std::pair<const char*, const char*> cases[] = {
      {"=sum(1,2)", "=SUM(1,2)"},
      {"=_xlfn.xlookup(1,{1},{2})", "=XLOOKUP(1,{1},{2})"},
      {"=IFERROR(FOO(1)+fOo(2),0)", "=IFERROR(FOO(1)+FOO(2),0)"},
      {"=IFERROR(foo(1),0)", "=IFERROR(FOO(1),0)"},
      {"=pi( )", "=PI( )"},
      {"=sum(a2,$c$2:d3)+sum(c:c)+sum(3:3)", "=SUM(A2,$C$2:D3)+SUM(C:C)+SUM(3:3)"},
      {"=IFERROR(a2:c3 b2:d4,0)", "=IFERROR(A2:C3 B2:D4,0)"},
      {"=data!a1+'s2'!b2", "=Data!A1+'S2'!B2"},
      {"=sum(SHEET1:data!a2)", "=SUM(Sheet1:Data!A2)"},
      {"=iserror(#div/0!)", "=ISERROR(#DIV/0!)"},
      {"=true", "=TRUE"},
      {"=false()", "=FALSE()"},
      {"=\"abc\"&indirect(\"a2\")", "=\"abc\"&INDIRECT(\"a2\")"},
      {"=let(Xy,1,xY+1)", "=LET(Xy,1,Xy+1)"},
      {"=lambda(Ab,aB+1)(2)", "=LAMBDA(Ab,Ab+1)(2)"},
      {"=concat(\"a\" , \"b\")", "=CONCAT(\"a\", \"b\")"},
      {"=r2c1", "=$A$2"},
  };
  std::uint32_t row = 20;
  for (const auto& [typed, stored] : cases) {
    SCOPED_TRACE(typed);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row, 2, typed), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(wb.handle, row, 2), stored);
    ++row;
  }

  ASSERT_EQ(SetDefinedName(wb.handle, "Total", "=sum(data!a1:a3)"), 0);
  fm_defined_name_t entry = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &entry), 0);
  EXPECT_STREQ(entry.formula, "=SUM(Data!A1:A3)");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 40, 2, "=total*2"), 0);
  EXPECT_EQ(GetFormula(wb.handle, 40, 2), "=Total*2");

  // `Workbook::set_cell_formula` stores the spelling it is given.
  ASSERT_TRUE(wb.handle->workbook().set_cell_formula(0, 50, 2, "=sum(data!a1)"));
  EXPECT_EQ(GetFormula(wb.handle, 50, 2), "=sum(data!a1)");
}

// An unknown function entered takes the spelling of its first stored
// occurrence: sheets in tab order, each read row by row.
TEST(FormulonCApiFormulaEntry, EnteredUnknownCallTakesTheFirstStoredSpelling) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  formulon::Workbook& book = wb.handle->workbook();
  // Stored as a reader stores them. Sheet1 precedes Data in tab order, and
  // within Sheet1 the row-2 cell B2 is read before the row-3 cell A3.
  ASSERT_TRUE(book.set_cell_formula(1, 0, 0, "=IFERROR(FOo(1),0)"));
  ASSERT_TRUE(book.set_cell_formula(0, 2, 0, "=IFERROR(Foo(1),0)"));
  ASSERT_TRUE(book.set_cell_formula(0, 1, 1, "=IFERROR(fOO(1),0)"));
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 3, "=IFERROR(foo(3),0)"), 0);
  EXPECT_EQ(GetFormula(wb.handle, 0, 3), "=IFERROR(fOO(3),0)");
}

TEST(FormulonCApiFormulaEntry, LoadedUnparseableFormulaIsKeptVerbatim) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  // Workbook::set_cell_formula is the reader's ingestion point and stores text as given.
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, "=TRUE!A1"));
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 1, 1, "=SUM("));

  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  WorkbookGuard loaded;
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &loaded.handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();

  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  for (const auto& [row, text] : {std::pair<std::uint32_t, const char*>{0, "=TRUE!A1"}, {1, "=SUM("}}) {
    SCOPED_TRACE(text);
    EXPECT_EQ(GetFormula(loaded.handle, row, 1), text);
    fm_value_t value{};
    ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, row, 1, &value), 0);
    ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
    EXPECT_EQ(value.u.error_code, 4);  // #NAME?
    int32_t present = 0;
    const char* r1c1 = nullptr;
    EXPECT_EQ(fm_sheet_get_formula_r1c1(loaded.handle, 0, row, 1, &present, &r1c1), kParserUnexpectedToken);
  }
}

TEST(FormulonCApiFormulaEntry, LoadedWrongArityFormulaKeepsEvaluatingButIsRefusedOnEntry) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, "=ROWS()"));

  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  WorkbookGuard loaded;
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &loaded.handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();

  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=ROWS()");
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 1, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(fm_sheet_set_formula(loaded.handle, 0, 0, 1, "=ROWS()"), kParserUnexpectedToken);
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=ROWS()");
}

TEST(FormulonCApiFormulaEntry, NewerErrorLiteralsAreRefusedOnEntryButLoadAndStoreAsValues) {
  constexpr std::int32_t kCalc = static_cast<std::int32_t>(formulon::ErrorCode::Calc);
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, "=#CALC!+1"));
  ASSERT_EQ(fm_sheet_set_error(source.handle, 0, 1, 1, kCalc), 0);
  fm_value_t stored{};
  ASSERT_EQ(fm_sheet_get_value(source.handle, 0, 1, 1, &stored), 0);
  ASSERT_EQ(stored.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(stored.u.error_code, kCalc);

  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  WorkbookGuard loaded;
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &loaded.handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();

  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=#CALC!+1");
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 1, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(value.u.error_code, kCalc);
  EXPECT_EQ(fm_sheet_set_formula(loaded.handle, 0, 0, 1, "=#CALC!+1"), kParserUnexpectedToken);
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=#CALC!+1");
}

// A sheet of another workbook named past 31 UTF-16 units is refused when
// typed, in every formula setter, and kept verbatim on load.
TEST(FormulonCApiFormulaEntry, OverlongExternalSheetNameIsRefusedOnEntryButLoads) {
  constexpr fm_status_t kInvalidReference =
      static_cast<fm_status_t>(formulon::FormulonErrorCode::kParserInvalidReference);
  const std::string at_limit(31, 'a');
  const std::string over(32, 'a');
  // 30 ASCII units plus one astral character: 32 UTF-16 units in 31 code points.
  const std::string astral = std::string(30, 'b') + "\xF0\x9F\x98\x80";
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  for (const std::string& accepted :
       {"=[Src.xlsx]" + at_limit + "!A1", "='C:\\x\\[Src.xlsx]" + at_limit + "'!A1",
        "=SUM([Src.xlsx]X:" + at_limit + "!A1)", "='[Src.xlsx]" + std::string(29, 'b') + "\xF0\x9F\x98\x80'!A1"}) {
    SCOPED_TRACE(accepted);
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, accepted.c_str()), 0) << fm_get_last_error_message();
  }
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=1"), 0);
  for (const std::string& refused :
       {"=[Src.xlsx]" + over + "!A1", "='C:\\x\\[Src.xlsx]" + over + "'!A1", "=SUM([Src.xlsx]X:" + over + "!A1)",
        "=SUM([Src.xlsx]" + over + ":X!A1)", "='[Src.xlsx]" + astral + "'!A1", "=[Src.xlsx]" + over + "!Total",
        "=[Src.xlsx]" + over + "!#REF!"}) {
    SCOPED_TRACE(refused);
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, refused.c_str()), kInvalidReference);
    EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=1");
    EXPECT_EQ(SetDefinedName(wb.handle, "Long", refused.c_str()), kInvalidReference);
  }
  const fm_cell_rect_t sqref{0, 0, 9, 0};
  const std::string cf = "=[Src.xlsx]" + over + "!A1>0";
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, cf.c_str(), nullptr)), ignored_id()),
            kInvalidReference);

  WorkbookGuard source;
  MakeWorkbook(&source);
  const std::string loaded_text = "=[Src.xlsx]" + over + "!A1";
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, loaded_text));
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  WorkbookGuard loaded;
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &loaded.handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), loaded_text);
}

// A typed qualifier holding `?` or `*` names no sheet a workbook can have, so
// the entry is refused as Excel refuses it; a path qualifier is accepted.
TEST(FormulonCApiFormulaEntry, WildcardSheetQualifierIsRefusedAtEntry) {
  constexpr fm_status_t kInvalidReference =
      static_cast<fm_status_t>(formulon::FormulonErrorCode::kParserInvalidReference);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=1"), 0);
  for (const char* refused : {"='Sheet?'!A1", "='a*b'!A1", "='a*b'!R1C1"}) {
    SCOPED_TRACE(refused);
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, refused), kInvalidReference);
    EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=1");
  }
  EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 1, "='a\\b'!A1"), 0);
  // A defined name's text is refused the same way.
  ASSERT_EQ(SetDefinedName(wb.handle, "Ctl", "=Sheet1!$A$1"), 0);
  EXPECT_EQ(SetDefinedName(wb.handle, "Wild", "='a*b'!A1"), kInvalidReference);
  EXPECT_EQ(count_of(fm_workbook_get_defined_name_count, wb.handle), 1U);
}

// A chartsheet holds no cells: a formula naming one as a reference's sheet is
// refused when typed, a reference that reaches one is #REF!, and a 3-D span
// counts it as a tab while it adds nothing to an aggregate.
TEST(FormulonCApiFormulaEntry, ChartsheetIsNoReferenceTarget) {
  constexpr fm_status_t kInvalidReference =
      static_cast<fm_status_t>(formulon::FormulonErrorCode::kParserInvalidReference);
  constexpr std::int32_t kRef = static_cast<std::int32_t>(formulon::ErrorCode::Ref);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  for (const char* name : {"Chart1", "Sheet2"}) {
    ASSERT_EQ(fm_workbook_add_sheet(wb.handle, name, append_position(wb.handle), ignored_index()), 0);
  }
  wb.handle->workbook().sheet(1).set_opaque_ooxml_sheet(
      "xl/chartsheets/sheet1.xml", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet");
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 2, 0, 0, 2.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=1"), 0);
  for (const char* refused :
       {"=Chart1!A1", "=SUM(Chart1!A1:B2)", "=ISREF(Chart1!A1)", "=CELL(\"address\",Chart1!A1)", "=chart1!A1#"}) {
    SCOPED_TRACE(refused);
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, refused), kInvalidReference);
    EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=1");
    EXPECT_EQ(SetDefinedName(wb.handle, "Chart", refused), kInvalidReference);
  }
  for (const char* refused : {"=Chart1!R1C1", "=SUM(Chart1!R1C1:R2C2)"}) {
    SCOPED_TRACE(refused);
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, refused), kInvalidReference);
    EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=1");
  }
  const fm_cell_rect_t sqref{0, 0, 9, 0};
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&sqref, "=Chart1!A1>0", nullptr)), ignored_id()),
            kInvalidReference);

  const char* const accepted[] = {"=INDIRECT(\"Chart1!A1\")",  "=SHEET(\"Chart1\")",
                                  "=SHEET(Sheet2!A1)",         "=SHEETS()",
                                  "=SHEETS(Sheet1:Sheet2!A1)", "=SUM(Sheet1:Sheet2!A1)"};
  std::uint32_t row = 10;
  for (const char* formula : accepted) {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row++, 1, formula), 0) << formula;
  }
  // Excel stores no formula reading a chartsheet; one carried in anyway reads #REF!.
  ASSERT_TRUE(wb.handle->workbook().set_cell_formula(0, row, 1, "=Chart1!A1"));
  ASSERT_TRUE(wb.handle->workbook().set_cell_formula(0, row + 1, 1, "=SUM(Chart1!A1:B2)"));
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  const auto value_at = [&](std::uint32_t r) {
    fm_value_t v{};
    EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, r, 1, &v), 0);
    return v;
  };
  EXPECT_EQ(value_at(10).kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(value_at(10).u.error_code, kRef);
  const double counts[] = {2.0, 3.0, 3.0, 3.0, 3.0};
  for (std::uint32_t i = 0; i < 5U; ++i) {
    SCOPED_TRACE(accepted[i + 1]);
    ASSERT_EQ(value_at(11 + i).kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(value_at(11 + i).u.number, counts[i]);
  }
  for (std::uint32_t r = row; r < row + 2U; ++r) {
    EXPECT_EQ(value_at(r).kind, FM_VALUE_KIND_ERROR);
    EXPECT_EQ(value_at(r).u.error_code, kRef);
  }
}

// `wb` saved as .xlsx: the package bytes and its first worksheet part.
std::pair<std::vector<std::uint8_t>, std::string> SaveXlsx(fm_workbook_t* wb) {
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  std::vector<std::uint8_t> package(bytes, bytes + len);
  fm_buffer_destroy(bytes);
  formulon::io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(formulon::io::ByteSpan{package.data(), package.size()})));
  auto part = zip.read_entry("xl/worksheets/sheet1.xml");
  EXPECT_TRUE(static_cast<bool>(part));
  std::string xml = part ? std::string(part.value().begin(), part.value().end()) : std::string();
  return {std::move(package), std::move(xml)};
}

// A sheet-qualified right operand of `:` is stored quoted (`&apos;` in the
// part) and shown by the local rule, whether entered or loaded.
TEST(FormulonCApiFormulaEntry, QualifiedRightOperandIsShownByTheLocalRule) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  const struct {
    const char* typed;
    const char* stored;
  } cases[] = {
      {"=SUM(Sheet1!F3:Sheet1!D1)", "<f>SUM(Sheet1!F3:&apos;Sheet1&apos;!D1)</f>"},
      {"=SUM(Sheet1!F3:Data!D1)", "<f>SUM(Sheet1!F3:&apos;Data&apos;!D1)</f>"},
      {"=SUM(A1:Data!B2)", "<f>SUM(A1:&apos;Data&apos;!B2)</f>"},
  };
  std::uint32_t row = 0;
  for (const auto& c : cases) {
    SCOPED_TRACE(c.typed);
    ASSERT_EQ(fm_sheet_set_formula(source.handle, 0, row, 10, c.typed), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(source.handle, row, 10), c.typed);
    ++row;
  }
  const auto [package, source_xml] = SaveXlsx(source.handle);
  for (const auto& c : cases) {
    EXPECT_NE(source_xml.find(c.stored), std::string::npos) << c.stored << "\n" << source_xml;
  }
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  row = 0;
  for (const auto& c : cases) {
    EXPECT_EQ(GetFormula(loaded.handle, row, 10), c.typed);
    ++row;
  }
}

// An area token typed corner-reversed is stored top-left first by entry, a
// single cell write and a block write alike, and by load.
TEST(FormulonCApiFormulaEntry, EnteredAreaTokenIsStoredTopLeftFirst) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 10, "=SUM($D$3:F1)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 0, 10), "=SUM($D1:F$3)");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 10, "=SUM(Data!F3:D1:H2)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 1, 10), "=SUM(Data!D1:F3:H2)");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 10, "=SUM(Data!F3:Data!D1)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 2, 10), "=SUM(Data!F3:Data!D1)");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 10, "=SUM(S2!D3:F1#)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 4, 10), "=SUM('S2'!D1:F3#)");
  fm_cell_entry_t entry{};
  entry.formula = "=SUM(3:$1)";
  const fm_cell_rect_t rect{3, 10, 3, 10};
  ASSERT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &rect, &entry, 1), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 3, 10), "=SUM($1:3)");

  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, "=SUM(F3:D1)"));
  const auto [package, source_xml] = SaveXlsx(source.handle);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=SUM(D1:F3)");
}

// Names, rules and formulas typed in R1C1 store their area tokens top-left corner first too, and so does load. A
// loaded conditional format is measured; a loaded name and validation follow the shared rule.
TEST(FormulonCApiFormulaEntry, AreaTokenOutsideACellIsStoredTopLeftFirst) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 11, "=SUM(R3C6:R1C4)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 0, 11), "=SUM($D$1:$F$3)");
  ASSERT_EQ(SetDefinedName(wb.handle, "corner", "Sheet1!$F$3:$D$1"), 0) << fm_get_last_error_message();
  fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(wb.handle, 0, &name), 0);
  EXPECT_STREQ(name.formula, "=Sheet1!$D$1:$F$3");
  const fm_cell_rect_t area{0, 12, 3, 12};
  ASSERT_EQ(
      fm_sheet_add_cf_rule(wb.handle, 0, record_arg(MakeCfRule(&area, "COUNTA(F3:.D1)>0", nullptr)), ignored_id()), 0)
      << fm_get_last_error_message();
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &rule), 0);
  EXPECT_STREQ(rule.formula1, "=COUNTA(D1:.F3)>0");
  constexpr std::uint8_t kCustom = 7;
  ASSERT_EQ(fm_sheet_add_validation(wb.handle, 0, record_arg(MakeValidation(&area, kCustom, "COUNTA(F:D)>0", nullptr)),
                                    ignored_id()),
            0)
      << fm_get_last_error_message();
  fm_data_validation_t validation = FM_STRUCT_INIT(fm_data_validation_t);
  ASSERT_EQ(fm_sheet_get_validation_at(wb.handle, 0, 0, &validation), 0);
  EXPECT_STREQ(validation.formula1, "=COUNTA(D:F)>0");

  WorkbookGuard source;
  MakeWorkbook(&source);
  formulon::Workbook& book = source.handle->workbook();
  ASSERT_TRUE(book.set_defined_name("corner", "Sheet1!$F$3:$D$1"));
  formulon::cf::ConditionalFormat block;
  formulon::cf::CFCellRange cf_area;
  cf_area.first = {0, 12};
  cf_area.last = {3, 12};
  block.sqref = {cf_area};
  formulon::cf::CFRule cf_rule;
  cf_rule.type = formulon::cf::RuleType::Expression;
  cf_rule.priority = 1;
  cf_rule.formula1 = "COUNTA(F3:D1)>0";
  block.rules.push_back(cf_rule);
  book.sheet(0).mutable_conditional_formats().push_back(block);
  formulon::DataValidation rule_text;
  rule_text.ranges = {formulon::MergeRange{0, 12, 3, 12}};
  rule_text.type = kCustom;
  rule_text.formula1 = "COUNTA(F3:D1)>0";
  book.sheet(0).mutable_validations().push_back(rule_text);
  const auto [package, source_xml] = SaveXlsx(source.handle);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_get_defined_name_at(loaded.handle, 0, &name), 0);
  EXPECT_STREQ(name.formula, "=Sheet1!$D$1:$F$3");
  ASSERT_EQ(fm_sheet_get_cf_rule_at(loaded.handle, 0, 0, &rule), 0);
  EXPECT_STREQ(rule.formula1, "=COUNTA(D1:F3)>0");
  ASSERT_EQ(fm_sheet_get_validation_at(loaded.handle, 0, 0, &validation), 0);
  EXPECT_STREQ(validation.formula1, "=COUNTA(D1:F3)>0");
}

// Excel respells a cell formula on open as it does on entry, and saves that
// spelling.
TEST(FormulonCApiFormulaEntry, LoadedCellFormulaTakesTheEnteredSpelling) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, "=sum(a1)"));
  const auto [package, source_xml] = SaveXlsx(source.handle);
  ASSERT_NE(source_xml.find("<f>sum(a1)</f>"), std::string::npos) << source_xml;

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=SUM(A1)");

  const std::string saved_xml = SaveXlsx(loaded.handle).second;
  EXPECT_NE(saved_xml.find("<f>SUM(A1)</f>"), std::string::npos) << saved_xml;
  EXPECT_EQ(saved_xml.find("sum(a1)"), std::string::npos) << saved_xml;
}

// A quoted first sheet and a bare second one make one span, stored in tab
// order and quoted as a unit only when a sheet needs quotes.
TEST(FormulonCApiFormulaEntry, QuotedFirstReversedSpanIsStoredQuotedAsOne) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  for (const char* name : {"Mid", "My Sheet"}) {
    ASSERT_EQ(fm_workbook_add_sheet(wb.handle, name, append_position(wb.handle), ignored_index()), 0)
        << fm_get_last_error_message();
  }
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=SUM('My Sheet':Mid!A1:A2)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 0, 1), "=SUM('Mid:My Sheet'!A1:A2)");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 1, "='My Sheet':Data!A1"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 1, 1), "='Data:My Sheet'!A1");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 1, "='Data':Mid!A1"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 2, 1), "=Data:Mid!A1");
}

// A span quoted as a unit keeps its quotes only when a sheet needs them.
TEST(FormulonCApiFormulaEntry, SpanQuotedAsAUnitKeepsOnlyNeededQuotes) {
  WorkbookGuard wb;
  MakeWorkbook(&wb);
  for (const char* name : {"Mid", "My Sheet"}) {
    ASSERT_EQ(fm_workbook_add_sheet(wb.handle, name, append_position(wb.handle), ignored_index()), 0)
        << fm_get_last_error_message();
  }
  const char* const rows[][2] = {{"=SUM('Data:Mid'!A1)", "=SUM(Data:Mid!A1)"},
                                 {"=SUM('Mid:Data'!A1)", "=SUM(Data:Mid!A1)"},
                                 {"=SUM('Data:My Sheet'!A1)", "=SUM('Data:My Sheet'!A1)"},
                                 {"=SUM('S2:Data'!A1)", "=SUM('Data:S2'!A1)"}};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row, 1, rows[row][0]), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(wb.handle, row, 1), rows[row][1]);
  }
}

// Excel puts a cell formula's reversed 3-D span in tab order on open and saves
// that order, in a defined name's body too.
TEST(FormulonCApiFormulaEntry, LoadedReversedSpanInACellIsReadInTabOrder) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_EQ(fm_workbook_add_sheet(source.handle, "Mid", append_position(source.handle), ignored_index()), 0);
  for (const std::size_t sheet : {1U, 3U}) {
    for (const std::uint32_t row : {0U, 1U}) {
      ASSERT_EQ(fm_sheet_set_number(source.handle, sheet, row, 0, 20.0), 0);
    }
  }
  ASSERT_TRUE(source.handle->workbook().set_cell_formula(0, 0, 1, "=SUM(Mid:Data!A1:A2)"));
  ASSERT_TRUE(source.handle->workbook().set_defined_name("Span", "SUM(Mid:Data!$A$1)"));
  const auto [package, source_xml] = SaveXlsx(source.handle);
  ASSERT_NE(source_xml.find("<f>SUM(Mid:Data!A1:A2)</f>"), std::string::npos) << source_xml;

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=SUM(Data:Mid!A1:A2)");
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 1, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 80.0);
  fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name_at(loaded.handle, 0, &name), 0);
  EXPECT_STREQ(name.formula, "=SUM(Data:Mid!$A$1)");

  const std::string saved_xml = SaveXlsx(loaded.handle).second;
  EXPECT_NE(saved_xml.find("<f>SUM(Data:Mid!A1:A2)</f>"), std::string::npos) << saved_xml;
  EXPECT_EQ(saved_xml.find("Mid:Data"), std::string::npos) << saved_xml;

  // The ordered span round-trips through .xlsb, whose writer stores every sheet
  // pair first-to-last.
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(loaded.handle, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len), 0) << fm_get_last_error_message();
  const std::vector<std::uint8_t> xlsb(bytes, bytes + len);
  fm_buffer_destroy(bytes);
  WorkbookGuard reread;
  ASSERT_EQ(fm_workbook_load(xlsb.data(), xlsb.size(), nullptr, &reread.handle), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(reread.handle, 0, 1), "=SUM(Data:Mid!A1:A2)");
}

// The `path` part of .xlsx `package`.
std::string ReadPart(const std::vector<std::uint8_t>& package, const char* path) {
  formulon::io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(formulon::io::ByteSpan{package.data(), package.size()})));
  auto part = zip.read_entry(path);
  EXPECT_TRUE(static_cast<bool>(part)) << path;
  return part ? std::string(part.value().begin(), part.value().end()) : std::string();
}

// On open Excel writes every 3-D span of a cell formula, a defined name, a
// conditional format and a validation in tab order, quoted as a unit only when
// a sheet needs quotes, and saves that text; nothing else of a validation is
// respelled.
TEST(FormulonCApiFormulaEntry, LoadedSpansAreReadInTabOrderWithNeededQuotesOnly) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  for (const char* name : {"Mid", "My Sheet"}) {
    ASSERT_EQ(fm_workbook_add_sheet(source.handle, name, append_position(source.handle), ignored_index()), 0)
        << fm_get_last_error_message();
  }
  formulon::Workbook& book = source.handle->workbook();
  const char* const cells[][2] = {{"'Data':Mid!A1", "=Data:Mid!A1"},
                                  {"SUM('My Sheet':Mid!A1:A2)", "=SUM('Mid:My Sheet'!A1:A2)"},
                                  {"SUM('Mid:Data'!A1)", "=SUM(Data:Mid!A1)"},
                                  {"SUM('Data:Mid'!A1)", "=SUM(Data:Mid!A1)"}};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    ASSERT_TRUE(book.set_cell_formula(0, row, 1, std::string("=") + cells[row][0]));
  }
  const char* const names[][3] = {{"SpanA", "SUM(Mid:Data!$A$1)", "=SUM(Data:Mid!$A$1)"},
                                  {"SpanB", "SUM('Mid:Data'!$A$1)", "=SUM(Data:Mid!$A$1)"},
                                  {"SpanC", "SUM('My Sheet':Mid!$A$1)", "=SUM('Mid:My Sheet'!$A$1)"}};
  for (const auto& name : names) {
    ASSERT_TRUE(book.set_defined_name(name[0], name[1]));
  }
  formulon::cf::ConditionalFormat format;
  format.sqref.push_back(formulon::cf::CFCellRange{{0, 2}, {0, 2}});
  formulon::cf::CFRule rule;
  rule.formula1 = "SUM(Mid:Data!$A$1)>0";
  format.rules.push_back(rule);
  book.sheet(0).mutable_conditional_formats().push_back(format);
  formulon::DataValidation validation;
  validation.ranges.push_back(formulon::MergeRange{0, 3, 0, 3});
  validation.type = 7;
  validation.formula1 = "SUM(Mid:Data!$A$1)>0";
  book.sheet(0).mutable_validations().push_back(validation);
  const auto [package, source_xml] = SaveXlsx(source.handle);
  ASSERT_NE(source_xml.find("<f>SUM(&apos;Mid:Data&apos;!A1)</f>"), std::string::npos) << source_xml;

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  for (std::uint32_t row = 0; row < 4U; ++row) {
    EXPECT_EQ(GetFormula(loaded.handle, row, 1), cells[row][1]);
  }
  for (std::size_t i = 0; i < 3U; ++i) {
    fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
    ASSERT_EQ(fm_workbook_get_defined_name_at(loaded.handle, i, &name), 0);
    EXPECT_STREQ(name.name, names[i][0]);
    EXPECT_STREQ(name.formula, names[i][2]);
  }
  fm_cf_rule_t loaded_rule = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(loaded.handle, 0, 0, &loaded_rule), 0) << fm_get_last_error_message();
  EXPECT_STREQ(loaded_rule.formula1, "=SUM(Data:Mid!$A$1)>0");
  fm_data_validation_t loaded_validation = FM_STRUCT_INIT(fm_data_validation_t);
  ASSERT_EQ(fm_sheet_get_validation_at(loaded.handle, 0, 0, &loaded_validation), 0) << fm_get_last_error_message();
  EXPECT_STREQ(loaded_validation.formula1, "=SUM(Data:Mid!$A$1)>0");

  // The saved file holds no span last-to-first and no needless quotes.
  const auto [saved, saved_xml] = SaveXlsx(loaded.handle);
  const std::string saved_book = ReadPart(saved, "xl/workbook.xml");
  for (const std::string* xml : {&saved_xml, &saved_book}) {
    for (const char* text : {"Mid:Data", "My Sheet:Mid", "&apos;My Sheet&apos;", "&apos;Data", "Mid&apos;"}) {
      EXPECT_EQ(xml->find(text), std::string::npos) << text << "\n" << *xml;
    }
  }
  EXPECT_NE(saved_xml.find("<f>SUM(&apos;Mid:My Sheet&apos;!A1:A2)</f>"), std::string::npos) << saved_xml;
  EXPECT_NE(saved_book.find("SUM(&apos;Mid:My Sheet&apos;!$A$1)"), std::string::npos) << saved_book;
}

// On open Excel keeps only the quotes the first sheet of a span written as two
// separately quoted sheets needs, and the last sheet as written.
TEST(FormulonCApiFormulaEntry, LoadedSplitQuotedSpanKeepsOnlyTheFirstSheetsNeededQuotes) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  for (const char* name : {"Mid", "My Sheet"}) {
    ASSERT_EQ(fm_workbook_add_sheet(source.handle, name, append_position(source.handle), ignored_index()), 0)
        << fm_get_last_error_message();
  }
  formulon::Workbook& book = source.handle->workbook();
  const char* const cells[][2] = {{"SUM('Data':'Mid'!A1)", "SUM(Data:&apos;Mid&apos;!A1)"},
                                  {"SUM('Data':'My Sheet'!A1)", "SUM(Data:&apos;My Sheet&apos;!A1)"},
                                  {"SUM('My Sheet':'Data'!A1)", "SUM(&apos;My Sheet&apos;:&apos;Data&apos;!A1)"},
                                  {"SUM(Data:'My Sheet'!A1)", "SUM(Data:&apos;My Sheet&apos;!A1)"}};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    ASSERT_TRUE(book.set_cell_formula(0, row, 1, std::string("=") + cells[row][0]));
  }
  const auto package = SaveXlsx(source.handle).first;

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  const std::string saved_xml = SaveXlsx(loaded.handle).second;
  for (std::uint32_t row = 0; row < 4U; ++row) {
    EXPECT_NE(saved_xml.find(std::string("<f>") + cells[row][1] + "</f>"), std::string::npos) << cells[row][0] << "\n"
                                                                                              << saved_xml;
  }

  // The getter and FORMULATEXT show each sheet with only the quotes it needs, in the order written.
  const char* const shown[] = {"=SUM(Data:Mid!A1)", "=SUM(Data:'My Sheet'!A1)", "=SUM('My Sheet':Data!A1)",
                               "=SUM(Data:'My Sheet'!A1)"};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    EXPECT_EQ(GetFormula(loaded.handle, row, 1), shown[row]) << cells[row][0];
    const std::string formulatext = "=FORMULATEXT(B" + std::to_string(row + 1U) + ")";
    ASSERT_EQ(fm_sheet_set_formula(loaded.handle, 0, row, 2, formulatext.c_str()), 0) << fm_get_last_error_message();
  }
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  for (std::uint32_t row = 0; row < 4U; ++row) {
    fm_value_t value{};
    ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, row, 2, &value), 0);
    ASSERT_EQ(value.kind, FM_VALUE_KIND_TEXT);
    EXPECT_STREQ(value.u.text, shown[row]);
  }

  // The shown text entered again is stored as entry writes a span.
  ASSERT_EQ(fm_sheet_set_formula(loaded.handle, 0, 0, 3, shown[0]), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 3), "=SUM(Data:Mid!A1)");
  ASSERT_EQ(fm_sheet_set_formula(loaded.handle, 0, 2, 3, shown[2]), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 2, 3), "=SUM('Data:My Sheet'!A1)");
}

// A package of sheets Main and `second_sheet`, with Main!B1 holding the stored text `b1_formula`.
std::vector<std::uint8_t> TwoSheetPackageWithB1(const std::string& second_sheet, const std::string& b1_formula) {
  const std::string content_types =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
      "<Override PartName=\"/xl/workbook.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
      "<Override PartName=\"/xl/worksheets/sheet1.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
      "<Override PartName=\"/xl/worksheets/sheet2.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
      "</Types>";
  const std::string workbook_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
      "<sheets><sheet name=\"Main\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"" +
      second_sheet +
      "\" sheetId=\"2\" r:id=\"rId2\"/>"
      "</sheets></workbook>";
  const std::string workbook_rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
      "Target=\"worksheets/sheet1.xml\"/>"
      "<Relationship Id=\"rId2\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
      "Target=\"worksheets/sheet2.xml\"/>"
      "</Relationships>";
  const std::string sheet_xml =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
      "<row r=\"1\"><c r=\"B1\"><f>" +
      b1_formula +
      "</f></c></row>"
      "</sheetData></worksheet>";
  return formulon::test::BuildOoxmlPackage(content_types, sheet_xml, workbook_xml, workbook_rels,
                                           {{"xl/worksheets/sheet2.xml", formulon::test::kEmptySheetXml}});
}

// A span whose first sheet is quoted and whose last names no sheet of the book
// opens with the first sheet's needless quotes dropped, as Excel shows it.
TEST(FormulonCApiFormulaEntry, LoadedSpanToAMissingSheetDropsTheFirstSheetsNeedlessQuotes) {
  const std::vector<std::uint8_t> package =
      TwoSheetPackageWithB1("Data", "SUM(&apos;Data&apos;:&apos;Nowhere&apos;!A1)");
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=SUM(Data:Nowhere!A1)");
  ASSERT_EQ(fm_sheet_set_formula(loaded.handle, 0, 0, 2, "=FORMULATEXT(B1)"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 2, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(value.u.text, "=SUM(Data:Nowhere!A1)");
  const std::string saved_xml = SaveXlsx(loaded.handle).second;
  EXPECT_NE(saved_xml.find("<f>SUM(Data:&apos;[1]Nowhere&apos;!A1)</f>"), std::string::npos) << saved_xml;
}

// A loaded qualifier naming no sheet becomes another book's sheet: `?` leaves
// it bare, as Excel writes `[1]Sheet?!A1`, while `*` keeps it quoted.
TEST(FormulonCApiFormulaEntry, LoadedMissingSheetWithQuestionMarkWritesBare) {
  struct Row {
    const char* stored;
    const char* shown;
    const char* saved;
  };
  for (const Row& row : {Row{"&apos;Sheet?&apos;!A1", "=Sheet?!A1", "<f>[1]Sheet?!A1</f>"},
                         Row{"&apos;a*b&apos;!A1", "='a*b'!A1", "<f>&apos;[1]a*b&apos;!A1</f>"}}) {
    SCOPED_TRACE(row.stored);
    const std::vector<std::uint8_t> package = TwoSheetPackageWithB1("Data", row.stored);
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(loaded.handle, 0, 1), row.shown);
    const auto [saved, saved_xml] = SaveXlsx(loaded.handle);
    EXPECT_NE(saved_xml.find(row.saved), std::string::npos) << saved_xml;
    WorkbookGuard reread;
    ASSERT_EQ(fm_workbook_load(saved.data(), saved.size(), nullptr, &reread.handle), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(reread.handle, 0, 1), row.shown);
    EXPECT_NE(SaveXlsx(reread.handle).second.find(row.saved), std::string::npos);
  }
}

// A quoted qualifier holding `/` or `\` names a file: the text after the last
// separator is the book and its sheet, the rest its folder, and the link
// targets the folder and book (`'a/b'!A1` is `'a/[b]b'!A1`, saved `[1]b!A1`).
TEST(FormulonCApiFormulaEntry, PathShapedSheetQualifierBindsALinkToThatFile) {
  struct Row {
    const char* stored;
    const char* shown;
    const char* target;
  };
  for (const Row& row : {Row{"&apos;a/b&apos;!A1", "='a/[b]b'!A1", "Target=\"a/b\""},
                         Row{"&apos;a\\b&apos;!A1", "='a\\[b]b'!A1", "Target=\"a\\b\""}}) {
    SCOPED_TRACE(row.stored);
    const std::vector<std::uint8_t> package = TwoSheetPackageWithB1("Data", row.stored);
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(loaded.handle, 0, 1), row.shown);
    const auto [saved, saved_xml] = SaveXlsx(loaded.handle);
    EXPECT_NE(saved_xml.find("<f>[1]b!A1</f>"), std::string::npos) << saved_xml;
    const std::string rels = ReadPart(saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    EXPECT_NE(rels.find(row.target), std::string::npos) << rels;
    // A relative target is the link's only path: no alternate absolute URL.
    EXPECT_EQ(rels.find("rId2"), std::string::npos) << rels;
    const std::string link = ReadPart(saved, "xl/externalLinks/externalLink1.xml");
    EXPECT_EQ(link.find("alternateUrls"), std::string::npos) << link;
    WorkbookGuard reread;
    ASSERT_EQ(fm_workbook_load(saved.data(), saved.size(), nullptr, &reread.handle), 0) << fm_get_last_error_message();
    EXPECT_NE(SaveXlsx(reread.handle).second.find("<f>[1]b!A1</f>"), std::string::npos);
  }

  WorkbookGuard entered;
  ASSERT_EQ(fm_workbook_create_default(&entered.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(entered.handle, 0, 0, 1, "='a\\b'!A1"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(entered.handle, 0, 1), "='a\\[b]b'!A1");
  const std::string entered_xml = SaveXlsx(entered.handle).second;
  EXPECT_NE(entered_xml.find("<f>[1]b!A1</f>"), std::string::npos) << entered_xml;
}

// A loaded span whose first sheet needs its quotes keeps them in the stored
// text when the last end names no sheet, as it does beside a local last end.
TEST(FormulonCApiFormulaEntry, LoadedSpanToAMissingSheetKeepsTheFirstSheetsNeededQuotes) {
  const std::vector<std::uint8_t> package =
      TwoSheetPackageWithB1("My Sheet", "SUM(&apos;My Sheet&apos;:&apos;Nowhere&apos;!A1)");
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(loaded.handle, 0, 1), "=SUM('My Sheet':Nowhere!A1)");
  const std::string saved_xml = SaveXlsx(loaded.handle).second;
  EXPECT_NE(saved_xml.find("<f>SUM(&apos;My Sheet&apos;:&apos;[1]Nowhere&apos;!A1)</f>"), std::string::npos)
      << saved_xml;
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(loaded.handle, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len), 0) << fm_get_last_error_message();
  const std::vector<std::uint8_t> xlsb(bytes, bytes + len);
  fm_buffer_destroy(bytes);
  WorkbookGuard reread;
  ASSERT_EQ(fm_workbook_load(xlsb.data(), xlsb.size(), nullptr, &reread.handle), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(reread.handle, 0, 1), "=SUM('My Sheet':Nowhere!A1)");
  EXPECT_NE(SaveXlsx(reread.handle).second.find("<f>SUM(&apos;My Sheet&apos;:&apos;[1]Nowhere&apos;!A1)</f>"),
            std::string::npos);

  const std::vector<std::uint8_t> local =
      TwoSheetPackageWithB1("My Sheet", "SUM(&apos;My Sheet&apos;:&apos;Main&apos;!A1)");
  WorkbookGuard local_loaded;
  ASSERT_EQ(fm_workbook_load(local.data(), local.size(), nullptr, &local_loaded.handle), 0)
      << fm_get_last_error_message();
  const std::string local_xml = SaveXlsx(local_loaded.handle).second;
  EXPECT_NE(local_xml.find("<f>SUM(&apos;My Sheet&apos;:&apos;Main&apos;!A1)</f>"), std::string::npos) << local_xml;
}

// On open Excel writes a table column's calculated formula with its spans in
// tab order, as it writes the column's cells.
TEST(FormulonCApiFormulaEntry, LoadedCalculatedColumnSpanIsReadInTabOrder) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_EQ(fm_workbook_add_sheet(source.handle, "Mid", append_position(source.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 0, 0, "x"), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 0, 1, "y"), 0);
  fm_table_spec_t spec = FM_STRUCT_INIT(fm_table_spec_t);
  spec.range = fm_cell_rect_t{0, 0, 2, 1};
  spec.name = "Spans";
  std::size_t table = 0;
  ASSERT_EQ(fm_sheet_add_table(source.handle, 0, &spec, &table), 0) << fm_get_last_error_message();
  formulon::Workbook& book = source.handle->workbook();
  for (const std::uint32_t row : {1U, 2U}) {
    ASSERT_TRUE(book.set_cell_formula(0, row, 1, "=SUM(Mid:Data!$A$1)"));
  }
  book.mutable_tables()[0].columns[1].calculated_column_formula = "SUM(Mid:Data!$A$1)";
  const auto package = SaveXlsx(source.handle).first;
  ASSERT_NE(ReadPart(package, "xl/tables/table1.xml").find("SUM(Mid:Data!$A$1)"), std::string::npos);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(loaded.handle->workbook().tables()[0].columns[1].calculated_column_formula, "SUM(Data:Mid!$A$1)");
  EXPECT_EQ(GetFormula(loaded.handle, 1, 1), "=SUM(Data:Mid!$A$1)");
  const std::string table_xml = ReadPart(SaveXlsx(loaded.handle).first, "xl/tables/table1.xml");
  EXPECT_NE(table_xml.find("<calculatedColumnFormula>SUM(Data:Mid!$A$1)</calculatedColumnFormula>"), std::string::npos)
      << table_xml;
}

// Only the setter refuses: a loaded column formula with a wrong argument count stays, also through another patch.
TEST(FormulonCApiFormulaEntry, LoadedCalculatedColumnThatEntryRefusesIsKept) {
  WorkbookGuard source;
  MakeTableWorkbook(&source, "win-365-en_US", "Sales");
  formulon::Workbook& book = source.handle->workbook();
  for (const std::uint32_t row : {1U, 2U}) {
    ASSERT_TRUE(book.set_cell_formula(0, row, 0, "=ABS(1,2)"));
  }
  formulon::TableMetadata& table = book.mutable_tables()[0];
  table.columns[0].calculated_column_formula = "ABS(1,2)";
  table.columns[0].totals_function = "custom";
  table.columns[0].totals_row_formula = "ABS(1,3)";
  table.totals_row_shown = true;
  const auto package = SaveXlsx(source.handle).first;

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  const auto mark = [&] { return loaded.handle->workbook().tables()[0].columns[0].calculated_column_formula; };
  EXPECT_EQ(mark(), "ABS(1,2)");
  EXPECT_EQ(GetFormula(loaded.handle, 1, 0), "=ABS(1,2)");
  ExpectParseRefusal(SetTableColumnCalculatedFormula(loaded.handle, 0, 0, 0, "=ABS(1,4)"), "=ABS(1,4)");

  // The settings as read are accepted back.
  fm_table_column_info_t read = FM_STRUCT_INIT(fm_table_column_info_t);
  ASSERT_EQ(fm_sheet_get_table_column_at(loaded.handle, 0, 0, 0, &read), 0);
  ASSERT_STREQ(read.calculated_formula, "=ABS(1,2)");
  ASSERT_STREQ(read.totals_row_formula, "=ABS(1,3)");
  const std::string calculated = read.calculated_formula;
  const std::string totals = read.totals_row_formula;
  TableColumnElement same{};
  same.calculated_formula_op = FM_PATCH_OP_SET;
  same.calculated_formula = calculated.c_str();
  same.totals_row_function_op = FM_PATCH_OP_SET;
  same.totals_row_function = FM_TABLE_TOTALS_ROW_FUNCTION_CUSTOM;
  same.totals_row_formula_op = FM_PATCH_OP_SET;
  same.totals_row_formula = totals.c_str();
  ASSERT_EQ(UpdateTableColumns(loaded.handle, 0, 0, {same}), 0) << fm_get_last_error_message();
  EXPECT_EQ(mark(), "ABS(1,2)");
  EXPECT_EQ(loaded.handle->workbook().tables()[0].columns[0].totals_row_formula, "ABS(1,3)");
}

// An R1C1 formula is read from the first data row the whole patch leaves.
TEST(FormulonCApiFormulaEntry, CalculatedColumnR1C1IsReadFromTheRowThePatchLeaves) {
  for (const std::uint32_t last_row : {2U, 1U}) {  // two data rows, then one
    for (const std::string tail : {"", "+[@Col]"}) {
      SCOPED_TRACE(std::to_string(last_row) + tail);
      WorkbookGuard wb;
      MakeTableWorkbook(&wb, "win-365-en_US", "Sales");
      ASSERT_EQ(SetTableColumnCalculatedFormula(wb.handle, 0, 0, 0, "=RC[1]"), 0) << fm_get_last_error_message();
      EXPECT_EQ(GetFormula(wb.handle, 1, 0), "=B2");
      ASSERT_EQ(UpdateTableRange(wb.handle, 0, 0, fm_cell_rect_t{0, 0, last_row, 0}), 0) << fm_get_last_error_message();
      fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
      patch.header_row_op = FM_PATCH_OP_SET;
      ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
      patch.header_row = 1;
      const std::string formula = "=RC[2]" + tail;
      ASSERT_EQ(UpdateTableColumns(wb.handle, 0, 0, {TableColumnCalculated(formula.c_str())}, patch), 0)
          << fm_get_last_error_message();
      const std::optional<formulon::MergeRange> rect =
          formulon::parse_a1_rectangle(wb.handle->workbook().tables()[0].ref);
      ASSERT_TRUE(rect.has_value());
      const std::uint32_t first = rect->first_row + 1U;
      EXPECT_EQ(GetFormula(wb.handle, first, 0), "=C" + std::to_string(first + 1U) + tail);
    }
  }
}

// A loaded table column's calculated and totals formulas store their area tokens top-left corner first, as the
// column's cells do.
TEST(FormulonCApiFormulaEntry, LoadedTableColumnFormulasStoreAreaTokensTopLeftFirst) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 0, 0, "x"), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 0, 1, "y"), 0);
  fm_table_spec_t spec = FM_STRUCT_INIT(fm_table_spec_t);
  spec.range = fm_cell_rect_t{0, 0, 2, 1};
  spec.name = "Corners";
  std::size_t table = 0;
  ASSERT_EQ(fm_sheet_add_table(source.handle, 0, &spec, &table), 0) << fm_get_last_error_message();
  formulon::TableColumn& column = source.handle->workbook().mutable_tables()[0].columns[1];
  column.calculated_column_formula = "SUM(F3:D1)";
  column.totals_function = "custom";
  column.totals_row_formula = "COUNTA($F:D)";
  const auto package = SaveXlsx(source.handle).first;
  ASSERT_NE(ReadPart(package, "xl/tables/table1.xml").find("SUM(F3:D1)"), std::string::npos);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  const formulon::TableColumn& read = loaded.handle->workbook().tables()[0].columns[1];
  EXPECT_EQ(read.calculated_column_formula, "SUM(D1:F3)");
  EXPECT_EQ(read.totals_row_formula, "COUNTA(D:$F)");
}

// On open Excel drops the quotes a qualifier of this workbook does not need in a
// defined name and a conditional format as in a cell, and keeps only the quotes
// the first sheet of a separately quoted span needs; a validation keeps its text.
TEST(FormulonCApiFormulaEntry, LoadedNameAndFormatQualifiersKeepOnlyNeededQuotes) {
  WorkbookGuard source;
  MakeWorkbook(&source);
  ASSERT_EQ(fm_workbook_add_sheet(source.handle, "Mid", append_position(source.handle), ignored_index()), 0);
  formulon::Workbook& book = source.handle->workbook();
  ASSERT_TRUE(book.set_cell_formula(0, 0, 1, "='Data'!A1"));
  ASSERT_TRUE(book.set_defined_name("NmQ", "'Data'!$A$1:$C$21"));
  ASSERT_TRUE(book.set_defined_name("NmS", "'Data':'Mid'!$A$1"));
  formulon::cf::ConditionalFormat format;
  format.sqref.push_back(formulon::cf::CFCellRange{{0, 2}, {0, 2}});
  formulon::cf::CFRule rule;
  rule.formula1 = "'Data'!$A$1>0";
  format.rules.push_back(rule);
  book.sheet(0).mutable_conditional_formats().push_back(format);
  formulon::DataValidation validation;
  validation.ranges.push_back(formulon::MergeRange{0, 3, 0, 3});
  validation.type = 7;
  validation.formula1 = "'Data'!$A$1>0";
  book.sheet(0).mutable_validations().push_back(validation);
  const auto package = SaveXlsx(source.handle).first;

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
      << fm_get_last_error_message();
  const formulon::Workbook& read = loaded.handle->workbook();
  EXPECT_EQ(read.sheet(0).cell_at(0, 1)->formula_text, "=Data!A1");
  const char* const names[][2] = {{"NmQ", "Data!$A$1:$C$21"}, {"NmS", "Data:'Mid'!$A$1"}};
  for (const auto& expected : names) {
    const auto it = std::find_if(read.defined_names().begin(), read.defined_names().end(),
                                 [&](const formulon::DefinedName& name) { return name.name == expected[0]; });
    ASSERT_NE(it, read.defined_names().end()) << expected[0];
    EXPECT_EQ(it->formula, expected[1]);
  }
  EXPECT_EQ(read.sheet(0).conditional_formats().at(0).rules.at(0).formula1, std::optional<std::string>("Data!$A$1>0"));
  EXPECT_EQ(read.sheet(0).validations().at(0).formula1, "'Data'!$A$1>0");
}

// A quoted name ranged with a name on a missing sheet binds that sheet as a
// book's link, as the bare form does, and keeps its quotes in the stored text.
TEST(FormulonCApiFormulaEntry, QuotedNameRangedWithANameOnAMissingSheetBindsALink) {
  struct Row {
    const char* typed;
    const char* saved;
  };
  for (const Row& row : {Row{"=SUM('My Sheet':Sheet9!nm)", "<f>SUM(&apos;My Sheet&apos;:[1]!nm)</f>"},
                         Row{"=SUM('My Sheet':'Sheet 9'!nm)", "<f>SUM(&apos;My Sheet&apos;:[1]!nm)</f>"},
                         Row{"=SUM(Sheet1:Sheet9!nm)", "<f>SUM(Sheet1:[1]!nm)</f>"}}) {
    SCOPED_TRACE(row.typed);
    WorkbookGuard wb;
    MakeWorkbook(&wb);
    ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "My Sheet", append_position(wb.handle), ignored_index()), 0);
    ASSERT_EQ(SetDefinedName(wb.handle, "nm", "Sheet1!$A$1"), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 2, row.typed), 0) << fm_get_last_error_message();
    EXPECT_EQ(GetFormula(wb.handle, 0, 2), row.typed);
    const auto [saved, saved_xml] = SaveXlsx(wb.handle);
    EXPECT_NE(saved_xml.find(row.saved), std::string::npos) << saved_xml;
    EXPECT_FALSE(ReadPart(saved, "xl/externalLinks/externalLink1.xml").empty());
  }
}

// A sign inside an array constant is taken in front of a number only.
TEST(FormulonCApiFormulaEntry, SignOnLogicalOrErrorArrayElementIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  struct Case {
    const char* formula;
    uint32_t start;
    uint32_t end;
  };
  for (const Case& c : {Case{"={-TRUE}", 3U, 7U}, Case{"={+#N/A}", 3U, 7U}, Case{"=SUM({-TRUE,2})", 7U, 11U}}) {
    SCOPED_TRACE(c.formula);
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, c.formula), FM_STATUS_PARSER_UNEXPECTED_TOKEN);
    EXPECT_STREQ(fm_get_last_error_message(), "expected expression");
    fm_parse_error_info_t error = FM_STRUCT_INIT(fm_parse_error_info_t);
    int32_t present = 0;
    ASSERT_EQ(fm_get_last_parse_error(&present, &error), 0);
    ASSERT_EQ(present, 1);
    EXPECT_EQ(error.code, FM_PARSE_ERROR_CODE_EXPECTED_EXPRESSION);
    EXPECT_EQ(error.start, c.start);
    EXPECT_EQ(error.end, c.end);
    EXPECT_EQ(GetFormula(wb.handle, 0, 0), "");
  }
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "={-1}"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 0, 0), "={-1}");
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "={+1}"), 0) << fm_get_last_error_message();
  EXPECT_EQ(GetFormula(wb.handle, 1, 0), "={1}");
}

}  // namespace
