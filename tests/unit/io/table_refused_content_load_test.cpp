// A loaded table that holds content Excel never lets a table hold -- a merge, a multi-cell array formula, or a
// data table inside its range -- keeps that content on load, and the setter of the same kind still refuses.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "data_table.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "merge_range.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "table.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

constexpr MergeRange kLastDataRow{4U, 0U, 4U, 1U};  // A5:B5

// Rows 1-5 of a table A1:B6 (headers h1/h2, data 1/10 .. 4/40, totals row 6 left empty), with `row5` as row 5 and
// `extra1` appended to row 1.
std::string SheetData(std::string_view row5, std::string_view extra1 = {}) {
  std::string out =
      "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>h1</t></is></c>"
      "<c r=\"B1\" t=\"inlineStr\"><is><t>h2</t></is></c>";
  out.append(extra1).append("</row>");
  for (int row = 2; row <= 4; ++row) {
    const std::string num = std::to_string(row);
    const std::string val = std::to_string(row - 1);
    out.append("<row r=\"").append(num).append("\"><c r=\"A").append(num).append("\"><v>").append(val);
    out.append("</v></c><c r=\"B").append(num).append("\"><v>").append(val).append("0</v></c></row>");
  }
  out.append("<row r=\"5\">").append(row5).append("</row></sheetData>");
  return out;
}

constexpr std::string_view kPlainRow5 = "<c r=\"A5\"><v>4</v></c><c r=\"B5\"><v>40</v></c>";

// The package of a workbook holding the table A1:B6 with a totals row, its sheet data replaced by `sheet_data`
// followed by `after_sheet_data`.
std::vector<std::uint8_t> TableBook(const std::string& sheet_data, std::string_view after_sheet_data = {}) {
  Workbook wb = Workbook::create();
  for (std::uint32_t col = 0; col < 2U; ++col) {
    EXPECT_TRUE(wb.set_cell_text(0, 0U, col, col == 0U ? "h1" : "h2").has_value());
    for (std::uint32_t row = 1; row <= 4U; ++row) {
      const double v = static_cast<double>(row) * (col == 0U ? 1.0 : 10.0);
      EXPECT_TRUE(wb.set_cell_value(0, row, col, Value::number(v)).has_value());
    }
  }
  TableMetadata table;
  table.sheet_index = 0;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A1:B6";
  table.totals_row = true;
  for (const char* name : {"h1", "h2"}) {
    TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  EXPECT_TRUE(wb.add_table(std::move(table)).has_value());
  auto saved = wb.save();
  EXPECT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string sheet;
  EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &sheet));
  const std::size_t begin = sheet.find("<sheetData");
  const std::size_t end = sheet.find("</sheetData>");
  EXPECT_NE(begin, std::string::npos);
  EXPECT_NE(end, std::string::npos);
  if (begin == std::string::npos || end == std::string::npos) {
    return {};
  }
  sheet.replace(begin, end + std::string_view("</sheetData>").size() - begin,
                sheet_data + std::string(after_sheet_data));
  return test::replace_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", sheet);
}

struct Loaded {
  Workbook wb;
  std::uint32_t skipped = 0;
};

Loaded Load(const std::vector<std::uint8_t>& pkg) {
  auto read = read_ooxml(test::span_of(pkg));
  EXPECT_TRUE(static_cast<bool>(read)) << read.error().message();
  if (!read) {
    return {Workbook::create(), 0};
  }
  const std::uint32_t skipped = read.value().diagnostics.skipped_feature_count;
  return {std::move(read.value().workbook), skipped};
}

std::uint32_t PlainSkipped() {
  return Load(TableBook(SheetData(kPlainRow5))).skipped;
}

void ExpectTheTableHolds(const Workbook& wb) {
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.tables()[0].ref, "A1:B6");
  EXPECT_TRUE(wb.tables()[0].totals_row);
}

TEST(TableRefusedContentLoad, AMergeInsideTheTableIsKeptAndANewOneIsRefused) {
  Loaded loaded =
      Load(TableBook(SheetData(kPlainRow5), "<mergeCells count=\"1\"><mergeCell ref=\"A5:B5\"/></mergeCells>"));
  ExpectTheTableHolds(loaded.wb);
  EXPECT_EQ(loaded.wb.sheet(0).merges(), std::vector<MergeRange>{kLastDataRow});
  EXPECT_EQ(loaded.skipped, PlainSkipped());

  auto merged = loaded.wb.add_merge(0, MergeRange{2U, 0U, 2U, 1U});
  ASSERT_FALSE(merged.has_value());
  EXPECT_EQ(merged.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(merged.error().message(), "merge overlaps a table");
}

TEST(TableRefusedContentLoad, AnArrayFormulaInsideTheTableIsKeptAndANewOneIsRefused) {
  Loaded loaded =
      Load(TableBook(SheetData("<c r=\"A5\"><f t=\"array\" ref=\"A5:B5\">{4,40}</f><v>4</v></c>"
                               "<c r=\"B5\"><v>40</v></c>")));
  ExpectTheTableHolds(loaded.wb);
  EXPECT_EQ(loaded.wb.sheet(0).array_blocks(), std::vector<MergeRange>{kLastDataRow});
  EXPECT_EQ(loaded.skipped, PlainSkipped());

  auto entered = loaded.wb.set_array_formula(0, 2U, 0U, 1U, 2U, "{1,2}");
  ASSERT_FALSE(entered.has_value());
  EXPECT_EQ(entered.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(entered.error().message(), "range must not span several cells inside a table");
}

TEST(TableRefusedContentLoad, ADataTableInsideTheTableIsKeptAndANewOneIsRefused) {
  Loaded loaded =
      Load(TableBook(SheetData("<c r=\"A5\"><v>4</v></c><c r=\"B5\"><f t=\"dataTable\" ref=\"B5\" "
                               "dt2D=\"0\" dtr=\"0\" r1=\"D1\"/><v>40</v></c>",
                               "<c r=\"D1\"><v>3</v></c>")));
  ExpectTheTableHolds(loaded.wb);
  ASSERT_EQ(loaded.wb.sheet(0).data_tables().size(), 1U);
  EXPECT_EQ(loaded.wb.sheet(0).data_tables()[0].ref, (MergeRange{4U, 1U, 4U, 1U}));
  EXPECT_EQ(loaded.skipped, PlainSkipped());

  auto added =
      loaded.wb.add_data_table(0, MergeRange{2U, 1U, 3U, 1U}, DataTableInput{}, DataTableInput{true, false, 0U, 4U});
  ASSERT_FALSE(added.has_value());
  EXPECT_EQ(added.error().code, FormulonErrorCode::kDataTableInvalid);
  EXPECT_EQ(added.error().message(), "ref overlaps a table");
}

}  // namespace
}  // namespace io
}  // namespace formulon
