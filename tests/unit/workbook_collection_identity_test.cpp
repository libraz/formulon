#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "cf/validation_eval.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/sparkline_groups.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/error.h"
#include "workbook.h"

namespace formulon {
namespace {

FormulonErrorCode Code(const Expected<void, Error>& r) {
  return r ? FormulonErrorCode::kOk : r.error().code;
}

TableMetadata Table(std::string name, std::string ref) {
  TableMetadata table;
  table.sheet_index = 0;
  table.name = name;
  table.display_name = std::move(name);
  table.ref = std::move(ref);
  for (const char* column : {"C1", "C2"}) {
    TableColumn c;
    c.name = column;
    table.columns.push_back(std::move(c));
  }
  return table;
}

DataValidation Validation(std::uint32_t row) {
  DataValidation dv;
  dv.type = 1;
  dv.formula1 = "1";
  dv.ranges.push_back(MergeRange{row, 0, row, 0});
  return dv;
}

io::SparklineGroup Group(const std::string& location) {
  io::SparklineGroup group;
  group.items.push_back(io::SparklineItem{"Sheet1!A1:C1", location});
  return group;
}

Workbook ForProfile(const char* id) {
  ExcelProfile profile;
  EXPECT_TRUE(parse_excel_profile_id(id, &profile));
  return Workbook::create_for_profile(profile);
}

// --- Collection names fold like sheet names ---

TEST(CollectionIdentity, TableNamesCollideUnderUnicodeCaseFolding) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(Table("Äpfel", "A1:B5")).has_value());
  auto clash = wb.add_table(Table("äPFEL", "D1:E5"));
  ASSERT_FALSE(clash.has_value());
  EXPECT_EQ(clash.error().code, FormulonErrorCode::kAlreadyExists);
  EXPECT_EQ(Code(wb.set_defined_name_scoped("äpfel", "1", -1)), FormulonErrorCode::kAlreadyExists);
}

TEST(CollectionIdentity, DefinedNamesFoldBeyondAscii) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Ölpreis", "1", -1)));
  // The other casing names the same entry: it is updated, not appended, and takes the new spelling.
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("ölPREIS", "2", -1)));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  EXPECT_EQ(wb.defined_names()[0].name, "ölPREIS");
  EXPECT_EQ(wb.defined_names()[0].formula, "2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_hidden("ÖLPREIS", -1, true)));
  EXPECT_TRUE(wb.defined_names()[0].hidden);
  auto table = wb.add_table(Table("ölpreis", "A1:B5"));
  ASSERT_FALSE(table.has_value());
  EXPECT_EQ(table.error().code, FormulonErrorCode::kAlreadyExists);
}

TEST(CollectionIdentity, PivotNamesFoldOnTheirSheet) {
  Workbook wb = Workbook::create();
  auto pivot = std::make_unique<pivot::PivotTable>();
  pivot->set_name("Übersicht");
  wb.sheet(0).add_pivot_table(std::move(pivot));
  const Sheet& sheet = wb.sheet(0);
  EXPECT_TRUE(pivot::pivot_name_taken(sheet, "üBERSICHT", sheet.pivot_tables().size()));
  EXPECT_FALSE(pivot::pivot_name_taken(sheet, "üBERSICHT", 0));
  EXPECT_FALSE(pivot::pivot_name_taken(sheet, "Other", sheet.pivot_tables().size()));
}

// --- Default sheet names ---

TEST(CollectionIdentity, DefaultSheetNameTakesTheSmallestFreeNumber) {
  Workbook en = Workbook::create();
  EXPECT_EQ(en.next_default_sheet_name(), "Sheet2");

  Workbook de = ForProfile("win-365-de_DE");
  ASSERT_EQ(de.sheet(0).name(), "Tabelle1");
  EXPECT_EQ(de.next_default_sheet_name(), "Tabelle2");
  ASSERT_TRUE(static_cast<bool>(de.add_sheet_entered("tabelle2")));
  EXPECT_EQ(de.next_default_sheet_name(), "Tabelle3");
  ASSERT_TRUE(static_cast<bool>(de.add_sheet_entered("Tabelle4")));
  ASSERT_TRUE(static_cast<bool>(de.remove_sheet(0)));
  EXPECT_EQ(de.next_default_sheet_name(), "Tabelle1");
}

// --- Data-validation ids ---

TEST(CollectionIdentity, ValidationIdsSurviveEditsAndRemovals) {
  Workbook wb = Workbook::create();
  auto first = wb.add_validation(0, Validation(4));
  auto second = wb.add_validation(0, Validation(6));
  ASSERT_TRUE(first.has_value());
  ASSERT_TRUE(second.has_value());
  EXPECT_NE(first.value(), second.value());

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  EXPECT_EQ(wb.find_validation(0, first.value()), std::optional<std::size_t>(0));
  EXPECT_EQ(wb.sheet(0).validations()[0].ranges[0].first_row, 6U);

  ASSERT_TRUE(static_cast<bool>(wb.remove_validation(0, first.value())));
  EXPECT_EQ(wb.find_validation(0, second.value()), std::optional<std::size_t>(0));
  EXPECT_EQ(Code(wb.remove_validation(0, first.value())), FormulonErrorCode::kNotFound);
  EXPECT_EQ(Code(wb.remove_validation(5, second.value())), FormulonErrorCode::kSheetIndexOutOfRange);

  // A fresh id is never one handed out before.
  auto third = wb.add_validation(0, Validation(9));
  ASSERT_TRUE(third.has_value());
  EXPECT_NE(third.value(), first.value());
  EXPECT_NE(third.value(), second.value());
}

TEST(CollectionIdentity, ValidationIdsAreAssignedOnRequestAndFreshOnACopy) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_validations().push_back(Validation(0));
  const std::uint32_t id = wb.validation_runtime_id(0, 0);
  EXPECT_NE(id, 0U);
  EXPECT_EQ(wb.validation_runtime_id(0, 0), id);

  auto copy = wb.copy_sheet(0, 1, std::nullopt);
  ASSERT_TRUE(copy.has_value());
  const std::uint32_t copied = wb.validation_runtime_id(copy.value(), 0);
  EXPECT_NE(copied, id);
  EXPECT_EQ(wb.find_validation(copy.value(), id), std::nullopt);
  EXPECT_EQ(wb.find_validation(0, id), std::optional<std::size_t>(0));
}

DataValidation ColumnValidation(std::uint8_t type, const char* formula1) {
  DataValidation dv;
  dv.type = type;
  dv.formula1 = formula1;
  dv.ranges.push_back(MergeRange{1, 3, 4, 3});
  return dv;
}

TEST(CollectionIdentity, ACutValidationKeepsItsIdOnTheKeptPieces) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_validations().push_back(ColumnValidation(7, "A1>0"));
  const std::uint32_t id = wb.validation_runtime_id(0, 0);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 2, 1)));
  const std::vector<DataValidation>& dvs = wb.sheet(0).validations();
  ASSERT_EQ(dvs.size(), 2U);
  EXPECT_EQ(dvs[0].formula1, "A1>0");
  EXPECT_EQ(dvs[1].formula1, "#REF!>0");
  EXPECT_EQ(wb.find_validation(0, id), std::optional<std::size_t>(0));
  const std::uint32_t split = wb.validation_runtime_id(0, 1);
  EXPECT_NE(split, 0U);
  EXPECT_NE(split, id);
}

// The saved id is one per validation, so only the pieces kept as the validation itself carry it.
TEST(CollectionIdentity, ACutValidationKeepsItsSavedIdOnTheKeptPiecesOnly) {
  Workbook wb = Workbook::create();
  DataValidation dv = ColumnValidation(7, "A1>0");
  dv.extra_attrs = " imeMode=\"off\" xr:uid=\"{6B4D1F2A-0C3E-4A5B-9D8E-7F6A5B4C3D2E}\"";
  const std::string attrs = dv.extra_attrs;
  wb.sheet(0).mutable_validations().push_back(std::move(dv));
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 2, 1)));
  const std::vector<DataValidation>& dvs = wb.sheet(0).validations();
  ASSERT_EQ(dvs.size(), 2U);
  EXPECT_EQ(dvs[0].extra_attrs, attrs);
  EXPECT_EQ(dvs[1].extra_attrs, " imeMode=\"off\"");
}

TEST(CollectionIdentity, ACutValidationKeepsItsIdAfterTheUntouchedOnes) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_validations().push_back(ColumnValidation(7, "A1>0"));
  DataValidation above = ColumnValidation(7, "A1>1");
  above.ranges[0] = MergeRange{1, 5, 1, 5};
  wb.sheet(0).mutable_validations().push_back(above);
  const std::uint32_t cut = wb.validation_runtime_id(0, 0);
  const std::uint32_t untouched = wb.validation_runtime_id(0, 1);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 2, 1)));
  const std::vector<DataValidation>& dvs = wb.sheet(0).validations();
  ASSERT_EQ(dvs.size(), 3U);
  EXPECT_EQ(dvs[0].formula1, "A1>1");
  EXPECT_EQ(dvs[1].formula1, "A1>0");
  EXPECT_EQ(dvs[2].formula1, "#REF!>0");
  EXPECT_EQ(wb.find_validation(0, untouched), std::optional<std::size_t>(0));
  EXPECT_EQ(wb.find_validation(0, cut), std::optional<std::size_t>(1));
}

TEST(CollectionIdentity, AValidationWithoutReferencesStaysOneThroughACut) {
  for (const auto& [type, formula] : {std::pair<std::uint8_t, const char*>{3, "\"a,b,c\""}, {1, "0"}, {2, "1.5"}}) {
    SCOPED_TRACE(formula);
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_validations().push_back(ColumnValidation(type, formula));
    const std::uint32_t id = wb.validation_runtime_id(0, 0);
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 2, 1)));
    const std::vector<DataValidation>& dvs = wb.sheet(0).validations();
    ASSERT_EQ(dvs.size(), 1U);
    EXPECT_EQ(dvs[0].formula1, formula);
    ASSERT_EQ(dvs[0].ranges.size(), 1U);
    EXPECT_EQ(dvs[0].ranges[0].last_row, 3U);
    EXPECT_EQ(wb.find_validation(0, id), std::optional<std::size_t>(0));
  }
}

// An insert that pushes an untouched item off the grid drops it. The kept and re-adjusted items around it keep their
// order: the re-adjusted one (its formula reads a cell) before the untouched one after it.
struct PushOffCase {
  bool row_axis;
  MergeRange last_line;  // pushed off by the insert
  MergeRange readjusted;
  MergeRange untouched;
  MergeRange probe;  // a cell the re-adjusted and untouched items share after the insert
};

std::vector<PushOffCase> PushOffCases() {
  return {{true, MergeRange{Sheet::kMaxRows - 1U, 0, Sheet::kMaxRows - 1U, 0}, MergeRange{0, 0, 0, 0},
           MergeRange{0, 0, 2, 0}, MergeRange{1, 0, 1, 0}},
          {false, MergeRange{0, Sheet::kMaxCols - 1U, 0, Sheet::kMaxCols - 1U}, MergeRange{0, 0, 0, 0},
           MergeRange{0, 0, 0, 2}, MergeRange{0, 1, 0, 1}}};
}

Expected<void, Error> InsertOneLine(Workbook& wb, bool row_axis) {
  return row_axis ? wb.insert_rows(0, 0, 1) : wb.insert_cols(0, 0, 1);
}

TEST(CollectionIdentity, AValidationPushedOffTheGridLeavesTheOthersInOrder) {
  for (const PushOffCase& c : PushOffCases()) {
    SCOPED_TRACE(c.row_axis ? "rows" : "columns");
    Workbook wb = Workbook::create();
    std::vector<DataValidation>& dvs = wb.sheet(0).mutable_validations();
    DataValidation pushed;
    pushed.type = 1;
    pushed.formula1 = "Lim";
    pushed.ranges.push_back(c.last_line);
    DataValidation readjusted;
    readjusted.type = 7;
    readjusted.formula1 = "LEN(A1)<3";
    readjusted.ranges.push_back(c.readjusted);
    DataValidation untouched;
    untouched.ranges.push_back(c.untouched);
    dvs = {pushed, readjusted, untouched};
    ASSERT_TRUE(static_cast<bool>(InsertOneLine(wb, c.row_axis)));
    const std::vector<DataValidation>& after = wb.sheet(0).validations();
    ASSERT_EQ(after.size(), 2U);
    EXPECT_EQ(after[0].type, 7U);
    EXPECT_EQ(after[1].type, 0U);
    // The first validation over a cell decides it: the re-adjusted one refuses a four-character entry.
    const Expected<ValidationOutcome, Error> outcome =
        validate_value(wb, wb.sheet(0), c.probe.first_row, c.probe.first_col, Value::text("abcd"));
    ASSERT_TRUE(static_cast<bool>(outcome));
    EXPECT_FALSE(outcome.value().valid);
  }
}

TEST(CollectionIdentity, AConditionalFormatPushedOffTheGridLeavesTheOthersInOrder) {
  const auto format = [](const MergeRange& r, const char* formula) {
    cf::ConditionalFormat f;
    f.sqref.push_back(cf::CFCellRange{CellAddress{r.first_row, r.first_col}, CellAddress{r.last_row, r.last_col}});
    cf::CFRule rule;
    rule.type = cf::RuleType::Expression;
    rule.formula1 = formula;
    f.rules.push_back(rule);
    return f;
  };
  for (const PushOffCase& c : PushOffCases()) {
    SCOPED_TRACE(c.row_axis ? "rows" : "columns");
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_conditional_formats() = {format(c.last_line, "Lim"), format(c.readjusted, "A1>0"),
                                                 format(c.untouched, "Kept")};
    ASSERT_TRUE(static_cast<bool>(InsertOneLine(wb, c.row_axis)));
    const std::vector<cf::ConditionalFormat>& after = wb.sheet(0).conditional_formats();
    ASSERT_EQ(after.size(), 2U);
    EXPECT_EQ(after[0].rules[0].formula1.value_or(""), c.row_axis ? "A2>0" : "B1>0");
    EXPECT_EQ(after[1].rules[0].formula1.value_or(""), "Kept");
  }
}

// --- Sparkline-group ids ---

TEST(CollectionIdentity, SparklineGroupIdsFollowTheirGroups) {
  Workbook wb = Workbook::create();
  auto top = io::add_sheet_sparkline_group(wb, 0, Group("D1"));
  auto middle = io::add_sheet_sparkline_group(wb, 0, Group("D3"));
  auto bottom = io::add_sheet_sparkline_group(wb, 0, Group("D5"));
  ASSERT_TRUE(top.has_value());
  ASSERT_TRUE(middle.has_value());
  ASSERT_TRUE(bottom.has_value());
  EXPECT_EQ(wb.sparkline_group_runtime_id(0, 2), bottom.value());

  // Deleting the middle group's row drops it; the groups after it keep their ids.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 2, 1)));
  ASSERT_EQ(io::read_sparkline_groups(wb.sheet(0).ext_lst_xml()).size(), 2U);
  EXPECT_EQ(wb.find_sparkline_group(0, middle.value()), std::nullopt);
  EXPECT_EQ(wb.find_sparkline_group(0, bottom.value()), std::optional<std::size_t>(1));

  ASSERT_TRUE(static_cast<bool>(io::remove_sheet_sparkline_group(wb, 0, top.value())));
  EXPECT_EQ(wb.find_sparkline_group(0, bottom.value()), std::optional<std::size_t>(0));
  EXPECT_EQ(Code(io::remove_sheet_sparkline_group(wb, 0, top.value())), FormulonErrorCode::kNotFound);

  auto copy = wb.copy_sheet(0, 1, std::nullopt);
  ASSERT_TRUE(copy.has_value());
  EXPECT_NE(wb.sparkline_group_runtime_id(copy.value(), 0), bottom.value());
  EXPECT_EQ(wb.find_sparkline_group(copy.value(), bottom.value()), std::nullopt);
}

TEST(CollectionIdentity, SparklineGroupAddRefusesWithoutChangingTheSheet) {
  Workbook wb = Workbook::create();
  auto refused = io::add_sheet_sparkline_group(wb, 0, io::SparklineGroup{});
  ASSERT_FALSE(refused.has_value());
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(wb.sheet(0).ext_lst_xml().empty());
  EXPECT_TRUE(wb.sheet(0).sparkline_group_ids().empty());
}

}  // namespace
}  // namespace formulon
