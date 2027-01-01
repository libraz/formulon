// Filtering a chart's categories enumerates every cell of the series references, so it is held to the same cell
// budget as reading the chart's data.

#include <cstdint>
#include <regex>
#include <string>
#include <vector>

#include "chart/chart_edit.h"
#include "chart_edit_test_helpers.h"
#include "gtest/gtest.h"
#include "utils/error.h"
#include "workbook.h"

namespace formulon {
namespace {
using namespace chart_edit_test;

TEST(ChartFilterBudget, WholeColumnUnionIsRefusedBeforeExpansion) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const Located c = Find(wb);
  std::string whole_columns;
  for (const char* col : {"H", "I", "J", "K", "L", "M", "N", "O", "P", "Q"}) {
    whole_columns += std::string(whole_columns.empty() ? "" : ",") + "Sheet1!$" + col + ":$" + col;
  }
  const std::string xml = PartText(wb, c.path);
  const std::string edited = std::regex_replace(xml, std::regex(R"(Sheet1!\$A\$2:\$A\$5)"), "(" + whole_columns + ")");
  ASSERT_NE(edited, xml);
  MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(edited.begin(), edited.end())));

  const auto filtered = set_chart_filter(wb, c.sheet, id, {}, {1});
  ExpectCode(filtered, Code::kSecurityResourceLimit);
  EXPECT_EQ(filtered.error().message(), "Source exceeds materialization limit");
  // The tenth whole column takes the running total to 10 * 1,048,576 cells.
  EXPECT_EQ(filtered.error().context(), "part=chart_range_cells requested=10485760 limit=10000000");
  EXPECT_EQ(PartText(wb, c.path), edited);
}

}  // namespace
}  // namespace formulon
