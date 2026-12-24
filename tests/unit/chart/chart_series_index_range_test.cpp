// Adding a series numbers it one past the chart's largest series index and order and writes that one series; a chart
// whose stored index or order leaves no next value refuses the add with nothing changed.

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

void Rewrite(Workbook& wb, const Located& c, const std::string& pattern, const std::string& replacement) {
  const std::string xml = PartText(wb, c.path);
  const std::string edited =
      std::regex_replace(xml, std::regex(pattern), replacement, std::regex_constants::format_first_only);
  ASSERT_NE(edited, xml);
  MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(edited.begin(), edited.end())));
}

ChartSeriesPatch Added() {
  ChartSeriesPatch added;
  added.val = ChartSeriesSource::Ref("Sheet1!$B$2:$B$5");
  return added;
}

TEST(ChartSeriesIndexRange, LastIndexRefusesAnotherSeries) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const Located c = Find(wb);
  Rewrite(wb, c, R"(<c:idx val="0"/>)", R"(<c:idx val="4294967295"/>)");
  const std::string before = PartText(wb, c.path);
  ExpectCode(add_chart_series(wb, c.sheet, id, 0, Added()), Code::kInvalidArgument);
  EXPECT_EQ(PartText(wb, c.path), before);
}

TEST(ChartSeriesIndexRange, LastOrderRefusesAnotherSeries) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const Located c = Find(wb);
  Rewrite(wb, c, R"(<c:order val="0"/>)", R"(<c:order val="4294967295"/>)");
  const std::string before = PartText(wb, c.path);
  ExpectCode(add_chart_series(wb, c.sheet, id, 0, Added()), Code::kInvalidArgument);
  EXPECT_EQ(PartText(wb, c.path), before);
}

TEST(ChartSeriesIndexRange, IndexBelowTheLastStillTakesTheNext) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const Located c = Find(wb);
  Rewrite(wb, c, R"(<c:idx val="2"/>)", R"(<c:idx val="40"/>)");
  EXPECT_EQ(Must(add_chart_series(wb, c.sheet, id, 0, Added())), 41U);
}

// A far index adds one series, not one per index below it.
TEST(ChartSeriesIndexRange, FarIndexAddsOneSeries) {
  for (const std::uint32_t last : {99999U, 4294967293U, 4294967294U}) {
    Workbook wb = GridBook();
    const std::uint32_t id = Insert(wb, K::kColumn);
    const Located c = Find(wb);
    Rewrite(wb, c, R"(<c:idx val="2"/>)", "<c:idx val=\"" + std::to_string(last) + "\"/>");
    const std::size_t before = CountOf(PartText(wb, c.path), "<c:ser>");
    EXPECT_EQ(Must(add_chart_series(wb, c.sheet, id, 0, Added())), last + 1U);
    const std::string after = PartText(wb, c.path);
    EXPECT_EQ(CountOf(after, "<c:ser>"), before + 1U) << last;
    EXPECT_NE(after.find("<c:idx val=\"" + std::to_string(last + 1U) + "\"/>"), std::string::npos) << last;
  }
}

}  // namespace
}  // namespace formulon
