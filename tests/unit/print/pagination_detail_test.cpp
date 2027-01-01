#include <algorithm>
#include <cstdint>
#include <set>
#include <string>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/print_settings_parse.h"
#include "print/page_setup.h"
#include "print/pagination.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace print {
namespace {

constexpr double kPointsPerMm = 72.0 / 25.4;

DefinedName SheetName(std::string name, std::string formula) {
  DefinedName dn;
  dn.name = std::move(name);
  dn.formula = std::move(formula);
  dn.local_sheet_id = 0;
  return dn;
}

// A4 portrait with 60-character columns and 300 pt rows: one column and two
// rows fit per page, so an A1:D4 area is a 4-wide by 2-tall page grid.
// States `xml` as the sheet's `<pageSetup>`, as reading it from a file does.
void SetPageSetup(Sheet& sheet, const char* xml) {
  SheetPrintSettings& settings = sheet.mutable_print_settings();
  settings.page_setup_xml = xml;
  io::ooxml::refresh_structured_views("pageSetup", xml, settings);
}

Workbook MakeGridWorkbook() {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  SetPageSetup(sheet, "<pageSetup paperSize=\"9\"/>");
  ColumnLayout span;
  span.first = 0;
  span.last = 3;
  span.width = 15542.0 / 256.0;  // Stored width of a 60-character Calibri 11 column.
  span.has_width = true;
  sheet.mutable_layout().columns.push_back(span);
  sheet.mutable_format_defaults().has_default_row_height = true;
  sheet.mutable_format_defaults().default_row_height = 300.0;
  wb.set_defined_names({SheetName("_xlnm.Print_Area", "Sheet1!$A$1:$D$4")});
  return wb;
}

TEST(PaginationDetail, OverThenDownOrdersPages) {
  Workbook wb = MakeGridWorkbook();
  wb.sheet(0).mutable_print_settings().page_setup.page_order = PageOrder::kOverThenDown;
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  EXPECT_EQ(r.page_order, PageOrder::kOverThenDown);
  ASSERT_EQ(r.pages.size(), 8U);

  // Rows 0-1 left to right, then rows 2-3 left to right.
  for (std::uint32_t i = 0; i < 8U; ++i) {
    EXPECT_EQ(r.pages[i].first_row, (i / 4U) * 2U) << i;
    EXPECT_EQ(r.pages[i].first_col, i % 4U) << i;
  }
}

TEST(PaginationDetail, DownThenOverIsTheDefaultOrder) {
  Workbook wb = MakeGridWorkbook();
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  EXPECT_EQ(r.page_order, PageOrder::kDownThenOver);
  ASSERT_EQ(r.pages.size(), 8U);
  for (std::uint32_t i = 0; i < 8U; ++i) {
    EXPECT_EQ(r.pages[i].first_col, i / 2U) << i;
    EXPECT_EQ(r.pages[i].first_row, (i % 2U) * 2U) << i;
  }
}

TEST(PaginationDetail, PagesAgreeWithBreaks) {
  Workbook wb = MakeGridWorkbook();
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  ASSERT_EQ(r.pages.size(), r.page_count);

  std::set<std::uint32_t> row_starts;
  std::set<std::uint32_t> col_starts;
  for (const PageLayout& page : r.pages) {
    EXPECT_LE(page.first_row, page.last_row);
    EXPECT_LE(page.first_col, page.last_col);
    row_starts.insert(page.first_row);
    col_starts.insert(page.first_col);
  }
  // Every page boundary after the first is a reported break, and vice versa.
  row_starts.erase(row_starts.begin());
  col_starts.erase(col_starts.begin());
  EXPECT_EQ(std::vector<std::uint32_t>(row_starts.begin(), row_starts.end()), r.h_breaks);
  EXPECT_EQ(std::vector<std::uint32_t>(col_starts.begin(), col_starts.end()), r.v_breaks);

  // The pages tile the print area exactly.
  std::uint32_t covered_rows = 0;
  for (const PageLayout& page : r.pages) {
    if (page.first_col == 0U) {
      covered_rows += page.last_row - page.first_row + 1U;
    }
  }
  EXPECT_EQ(covered_rows, 4U);
  EXPECT_EQ(r.pages.back().last_row, 3U);
  EXPECT_EQ(r.pages.back().last_col, 3U);
}

TEST(PaginationDetail, PageRectanglesStartAtTheMargins) {
  Workbook wb = MakeGridWorkbook();
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  const PageLayout& first = r.pages.front();
  // Default margins: 0.7 in left, 0.75 in top.
  EXPECT_EQ(first.origin_x_pt, 0.7 * 72.0);
  EXPECT_EQ(first.origin_y_pt, 0.75 * 72.0);
  EXPECT_EQ(first.height_pt, 600.0);
  // One 425-pixel column: 420 px past the 5 px padding at 39/7 pt per 7 px, plus 27/7 pt padding.
  EXPECT_EQ(first.width_pt, (425.0 - 5.0) * (39.0 / 7.0 / 7.0) + 27.0 / 7.0);
}

TEST(PaginationDetail, ReportsPaperMarginsPrintableAndScale) {
  Workbook wb = MakeGridWorkbook();
  PageSetup& setup = wb.sheet(0).mutable_print_settings().page_setup;
  setup.orientation = Orientation::kLandscape;
  setup.scale = 50;
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();

  EXPECT_TRUE(r.paper.landscape);
  EXPECT_TRUE(r.paper.known);
  // mm * 72 / 25.4, in that order.
  EXPECT_EQ(r.paper.width_pt, 841.88976377952758);
  EXPECT_EQ(r.paper.height_pt, 210.0 * kPointsPerMm);
  EXPECT_EQ(r.margins.left, 0.7 * 72.0);
  EXPECT_EQ(r.margins.top, 0.75 * 72.0);
  EXPECT_EQ(r.margins.header, 0.3 * 72.0);
  EXPECT_EQ(r.printable.x, r.margins.left);
  EXPECT_EQ(r.printable.y, r.margins.top);
  EXPECT_EQ(r.printable.width, 741.08976377952763);
  EXPECT_EQ(r.scale, 0.5);
}

TEST(PaginationDetail, UnknownPaperCodeIsFlagged) {
  Workbook wb = MakeGridWorkbook();
  SetPageSetup(wb.sheet(0), "<pageSetup paperSize=\"9999\"/>");
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_FALSE(result.value().paper.known);
  EXPECT_NEAR(result.value().paper.width_pt, 210.0 * kPointsPerMm, 1e-9);
}

// A1:AD200 under the default margins, portrait, 100%, on `paper`, with the Mac ja_JP column geometry.
PaginationResult PaginateOnPaper(std::uint32_t paper) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  wb.set_defined_names({SheetName("_xlnm.Print_Area", "Sheet1!$A$1:$AD$200")});
  SetPageSetup(wb.sheet(0), ("<pageSetup paperSize=\"" + std::to_string(paper) + "\"/>").c_str());
  auto result = paginate(wb, 0);
  EXPECT_TRUE(static_cast<bool>(result)) << result.error().message();
  return result ? std::move(result.value()) : PaginationResult{};
}

// A stored code lays the sheet out on its own paper, with the column and row breaks inside the area where Excel puts
// them; a code Mac Excel has no paper for lays out on Letter. Excel also lists a break at 30 when a page ends at the
// last column (3, 7, 34, 29) when the sheet has no print area; under this print area neither lists one.
TEST(PaginationDetail, StoredPaperCodesLayOutOnTheirOwnSize) {
  const std::vector<std::uint32_t> sevens = {7U, 14U, 21U, 28U};
  const std::vector<std::uint32_t> sixes = {6U, 12U, 18U, 24U};
  const std::vector<std::uint32_t> a4_rows = {52U, 104U, 156U};
  const std::vector<std::uint32_t> letter_rows = {48U, 96U, 144U, 192U};
  const struct {
    std::uint32_t code;
    std::vector<std::uint32_t> columns;
    std::vector<std::uint32_t> rows;
  } papers[] = {{9U, sevens, a4_rows},
                {10U, sevens, a4_rows},
                {1U, sevens, letter_rows},
                {3U, {10U, 20U}, {79U, 158U}},
                {4U, {17U}, letter_rows},
                {7U, sixes, {46U, 92U, 138U, 184U}},
                {34U, sixes, {42U, 84U, 126U, 168U}},
                {29U, {3U, 6U, 9U, 12U, 15U, 18U, 21U, 24U, 27U}, {39U, 78U, 117U, 156U, 195U}}};
  for (const auto& paper : papers) {
    SCOPED_TRACE(paper.code);
    const PaginationResult r = PaginateOnPaper(paper.code);
    EXPECT_TRUE(r.paper.known);
    EXPECT_EQ(r.v_breaks, paper.columns);
    EXPECT_EQ(r.h_breaks, paper.rows);
  }

  for (const std::uint32_t code : {66U, 15U, 999U}) {
    SCOPED_TRACE(code);
    const PaginationResult r = PaginateOnPaper(code);
    EXPECT_FALSE(r.paper.known);
    EXPECT_EQ(r.paper.width_pt, 612.0);
    EXPECT_EQ(r.paper.height_pt, 792.0);
    EXPECT_EQ(r.v_breaks, sevens);
    EXPECT_EQ(r.h_breaks, letter_rows);
  }
}

// Rows 1..`rows` and columns 1..`cols` filled, the default margins, portrait, 100%, on `paper`, with the Mac ja_JP
// geometry; `area` is the print area, or none when empty.
PaginationResult PaginateFilled(std::uint32_t paper, std::uint32_t rows, std::uint32_t cols, const std::string& area) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  for (std::uint32_t row = 0; row < rows; ++row) {
    for (std::uint32_t col = 0; col < cols; ++col) {
      wb.sheet(0).set_cell_value(row, col, Value::number(1.0));
    }
  }
  if (!area.empty()) {
    wb.set_defined_names({SheetName("_xlnm.Print_Area", area)});
  }
  SetPageSetup(wb.sheet(0), ("<pageSetup paperSize=\"" + std::to_string(paper) + "\"/>").c_str());
  auto result = paginate(wb, 0);
  EXPECT_TRUE(static_cast<bool>(result)) << result.error().message();
  return result ? std::move(result.value()) : PaginationResult{};
}

// Without a print area, a last page the next row or column would overflow lists a break before it; a print area's
// edge lists none, whatever lies past it.
TEST(PaginationDetail, AFullLastPageListsTheEdgeBreakOnlyWithoutAPrintArea) {
  const struct {
    const char* name;
    std::uint32_t paper;
    std::uint32_t rows;
    std::uint32_t cols;
    const char* area;
    std::vector<std::uint32_t> h_breaks;
    std::vector<std::uint32_t> v_breaks;
  } cases[] = {
      {"PE1", 3U, 200U, 30U, "", {79U, 158U}, {10U, 20U, 30U}},
      {"PE2", 3U, 200U, 30U, "Sheet1!$A$1:$AD$200", {79U, 158U}, {10U, 20U}},
      {"PE3", 3U, 200U, 29U, "", {79U, 158U}, {10U, 20U}},
      {"PE4", 9U, 208U, 7U, "", {52U, 104U, 156U, 208U}, {7U}},
      {"PE5", 9U, 208U, 7U, "Sheet1!$A$1:$G$208", {52U, 104U, 156U}, {}},
      {"PE6", 9U, 207U, 7U, "", {52U, 104U, 156U}, {7U}},
      {"PE7", 3U, 200U, 34U, "Sheet1!$A$1:$AD$200", {79U, 158U}, {10U, 20U}},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.name);
    const PaginationResult r = PaginateFilled(c.paper, c.rows, c.cols, c.area);
    EXPECT_EQ(r.h_breaks, c.h_breaks);
    EXPECT_EQ(r.v_breaks, c.v_breaks);
    EXPECT_EQ(r.h_break_manual, std::vector<bool>(c.h_breaks.size(), false));
    EXPECT_EQ(r.v_break_manual, std::vector<bool>(c.v_breaks.size(), false));
  }
  // The edge break starts no page.
  EXPECT_EQ(PaginateFilled(9U, 208U, 7U, "").page_count, 4U);
}

// Codes laid out on Mac Excel's own sizes in whole points, portrait.
TEST(PaginationDetail, EnumeratedPaperCodesTakeTheirDefinedSize) {
  const struct {
    std::uint32_t code;
    double width_pt;
    double height_pt;
  } papers[] = {{3U, 792.0, 1224.0}, {4U, 1224.0, 792.0}, {7U, 522.0, 756.0},  {10U, 595.0, 842.0},
                {34U, 499.0, 709.0}, {20U, 297.0, 684.0}, {27U, 312.0, 624.0}, {29U, 340.0, 666.0}};
  for (const auto& paper : papers) {
    SCOPED_TRACE(paper.code);
    const PaginationResult r = PaginateOnPaper(paper.code);
    EXPECT_TRUE(r.paper.known);
    EXPECT_EQ(r.paper.width_pt, paper.width_pt);
    EXPECT_EQ(r.paper.height_pt, paper.height_pt);
  }
}

TEST(PaginationDetail, ManualBreaksAreFlaggedPerBreak) {
  Workbook wb = MakeGridWorkbook();
  // Row 3 starts a new page even though it would fit after row 2's page.
  ManualBreak brk;
  brk.id = 1;
  brk.manual = true;
  wb.sheet(0).mutable_print_settings().manual_row_breaks.push_back(brk);
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  ASSERT_EQ(r.h_break_manual.size(), r.h_breaks.size());
  ASSERT_EQ(r.v_break_manual.size(), r.v_breaks.size());
  for (std::size_t i = 0; i < r.h_breaks.size(); ++i) {
    EXPECT_EQ(r.h_break_manual[i], r.h_breaks[i] == 1U) << i;
  }
  for (const bool manual : r.v_break_manual) {
    EXPECT_FALSE(manual);
  }
  EXPECT_NE(std::find(r.h_breaks.begin(), r.h_breaks.end(), 1U), r.h_breaks.end());
}

TEST(PaginationDetail, UnsortedDuplicateManualBreaksIgnoreAutomaticEntries) {
  Workbook wb = MakeGridWorkbook();
  auto& breaks = wb.sheet(0).mutable_print_settings().manual_row_breaks;

  ManualBreak before_row_three;
  before_row_three.id = 2U;
  before_row_three.manual = true;
  breaks.push_back(before_row_three);

  ManualBreak automatic;
  automatic.id = 3U;
  automatic.manual = false;
  breaks.push_back(automatic);

  ManualBreak before_row_two;
  before_row_two.id = 1U;
  before_row_two.manual = true;
  breaks.push_back(before_row_two);
  breaks.push_back(before_row_three);  // Duplicate user entry.

  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  EXPECT_EQ(r.h_breaks, (std::vector<std::uint32_t>{1U, 2U}));
  EXPECT_EQ(r.h_break_manual, (std::vector<bool>{true, true}));
}

TEST(PaginationDetail, PrintTitlesAndRepeatedOffsetsAreReported) {
  Workbook wb = MakeGridWorkbook();
  wb.set_defined_names({SheetName("_xlnm.Print_Area", "Sheet1!$A$1:$D$4"),
                        SheetName("_xlnm.Print_Titles", "Sheet1!$A:$A,Sheet1!$1:$1")});
  auto result = paginate(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const PaginationResult& r = result.value();
  EXPECT_TRUE(r.print_titles.has_rows);
  EXPECT_EQ(r.print_titles.first_row, 0U);
  EXPECT_EQ(r.print_titles.last_row, 0U);
  EXPECT_TRUE(r.print_titles.has_cols);
  EXPECT_EQ(r.print_titles.first_col, 0U);
  EXPECT_EQ(r.print_titles.last_col, 0U);

  // A page past the title row / column sits behind the reprinted titles;
  // the first page holds them itself.
  const PageLayout& first = r.pages.front();
  EXPECT_EQ(first.origin_x_pt, r.printable.x);
  EXPECT_EQ(first.origin_y_pt, r.printable.y);
  const PageLayout& last = r.pages.back();
  EXPECT_GT(last.origin_x_pt, r.printable.x);
  EXPECT_GT(last.origin_y_pt, r.printable.y);
}

TEST(PaginationDetail, PageOrderParsesFromPageSetup) {
  SheetPrintSettings settings;
  EXPECT_EQ(settings.page_setup.page_order, PageOrder::kDownThenOver);
  io::ooxml::refresh_structured_views("pageSetup", "<pageSetup orientation=\"landscape\" pageOrder=\"overThenDown\"/>",
                                      settings);
  EXPECT_EQ(settings.page_setup.page_order, PageOrder::kOverThenDown);
  // A fragment that omits the attribute reverts to the schema default.
  io::ooxml::refresh_structured_views("pageSetup", "<pageSetup paperSize=\"9\"/>", settings);
  EXPECT_EQ(settings.page_setup.page_order, PageOrder::kDownThenOver);
}

// Numeric page-setup attributes take plain decimal digits; any other text keeps the default, and a break whose
// id is not one is dropped, as Excel reads them.
TEST(PaginationDetail, MalformedPageSetupNumbersReadAsAbsent) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(
      "<r><pageSetup paperSize=\"0x9\" scale=\" 50\" fitToWidth=\"2px\" fitToHeight=\"-1\"/>"
      "<rowBreaks><brk id=\"20\" max=\"16383\" man=\"1\"/><brk id=\"0x30\"/><brk id=\"+5\"/><brk id=\" 6\"/>"
      "<brk id=\"007\" min=\"\" max=\"9x\"/></rowBreaks></r>"));
  PageSetup setup;
  const PageSetup defaults;
  io::ooxml::apply_structured_page_setup(doc.child("r").child("pageSetup"), setup);
  EXPECT_EQ(setup.paper_size, defaults.paper_size);
  EXPECT_EQ(setup.scale, defaults.scale);
  EXPECT_EQ(setup.fit_to_width, defaults.fit_to_width);
  EXPECT_EQ(setup.fit_to_height, defaults.fit_to_height);
  std::vector<ManualBreak> breaks;
  EXPECT_EQ(io::ooxml::read_manual_breaks(doc.child("r").child("rowBreaks"), breaks), 3U);
  ASSERT_EQ(breaks.size(), 2U);
  EXPECT_EQ(breaks[0].id, 7U);
  EXPECT_EQ(breaks[0].min, 0U);
  EXPECT_EQ(breaks[0].max, 0U);
  EXPECT_EQ(breaks[1].id, 20U);
  EXPECT_EQ(breaks[1].max, 16383U);
}

}  // namespace
}  // namespace print
}  // namespace formulon
