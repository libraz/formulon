// Conditional format ranges over the sheet's last row through row deletes. Expected values are Excel measurements.

#include <algorithm>
#include <cstddef>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/a1_ref.h"
#include "workbook.h"

namespace formulon {
namespace {

MergeRange Rect(std::string_view a1) {
  const std::size_t colon = a1.find(':');
  CellAddress first{0U, 0U};
  EXPECT_TRUE(a1::parse_a1_ref(a1.substr(0, colon), &first.row, &first.col)) << a1;
  CellAddress last = first;
  if (colon != std::string_view::npos) {
    EXPECT_TRUE(a1::parse_a1_ref(a1.substr(colon + 1U), &last.row, &last.col)) << a1;
  }
  return MergeRange{first.row, first.col, last.row, last.col};
}

void AddCf(Workbook& wb, std::string_view range) {
  const MergeRange r = Rect(range);
  cf::ConditionalFormat format;
  cf::CFCellRange cell_range;
  cell_range.first = CellAddress{r.first_row, r.first_col};
  cell_range.last = CellAddress{r.last_row, r.last_col};
  format.sqref.push_back(cell_range);
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "1=1";
  format.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
}

// The sheet's one conditional format's ranges, sorted and space-separated.
std::string CfSqref(const Workbook& wb) {
  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  if (formats.size() != 1U) {
    return "<" + std::to_string(formats.size()) + " formats>";
  }
  std::vector<std::string> parts;
  for (const cf::CFCellRange& r : formats.front().sqref) {
    std::string part = a1::encode_a1(r.first.row, r.first.col);
    if (r.first.row != r.last.row || r.first.col != r.last.col) {
      part += ":" + a1::encode_a1(r.last.row, r.last.col);
    }
    parts.push_back(std::move(part));
  }
  std::sort(parts.begin(), parts.end());
  std::string out;
  for (const std::string& part : parts) {
    out += out.empty() ? part : " " + part;
  }
  return out;
}

struct DeleteCase {
  const char* sqref;
  const char* deleted;
  const char* excel;
};

// A rule over the last row keeps covering it after the rows close up, and also covers the row that moved up.
TEST(WorkbookCfGridEnd, ARowDeleteKeepsARuleOverTheLastRowThere) {
  const DeleteCase cases[] = {
      {"B1048576", "B1048574", "B1048575:B1048576"},
      {"B1048575:B1048576", "B1048570", "B1048574:B1048576"},
      {"B1048576", "A1048570:XFD1048570", "B1048575:B1048576"},
  };
  for (const DeleteCase& c : cases) {
    SCOPED_TRACE(std::string(c.sqref) + " / " + c.deleted);
    Workbook wb = Workbook::create();
    AddCf(wb, c.sqref);
    ASSERT_TRUE(wb.delete_cells(0U, Rect(c.deleted), CellShift::kUp).has_value());
    EXPECT_EQ(CfSqref(wb), c.excel);
  }
}

}  // namespace
}  // namespace formulon
