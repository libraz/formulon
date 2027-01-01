#include "chart/chart_cache.h"

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <limits>
#include <string>
#include <utility>
#include <vector>

#include "../small_stack.h"
#include "chart/chart_model.h"
#include "drawing/drawing_xml.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_reader.h"
#include "io/passthrough_part_index.h"
#include "io/xlsb/reader.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "styles.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

/// Loads an Excel-saved fixture under the Mac ja-JP profile it was saved with.
Workbook LoadFixture(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + name);
  Workbook wb = Workbook::create_empty();
  if (!bytes.empty()) {
    const io::ByteSpan span{bytes.data(), bytes.size()};
    if (name.size() > 5 && name.substr(name.size() - 5) == ".xlsb") {
      auto read = io::xlsb::read_xlsb(span);
      EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
      if (read) {
        wb = std::move(read.value().workbook);
      }
    } else {
      auto read = io::read_ooxml(span);
      EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
      if (read) {
        wb = std::move(read.value().workbook);
      }
    }
  }
  wb.set_excel_profile(mac_365_ja_jp_profile());
  return wb;
}

bool Contains(const std::string& text, const std::string& needle) {
  return text.find(needle) != std::string::npos;
}

std::string DeepXml(std::size_t depth, const std::string& body) {
  std::string xml;
  xml.reserve(depth * 20U + body.size());
  for (std::size_t i = 0; i < depth; ++i) {
    xml.append("<x:deep>");
  }
  xml.append(body);
  for (std::size_t i = 0; i < depth; ++i) {
    xml.append("</x:deep>");
  }
  return xml;
}

std::string PartText(const Workbook& wb, const std::string& path) {
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  EXPECT_NE(part, nullptr) << path;
  return part == nullptr ? std::string() : std::string(part->bytes.begin(), part->bytes.end());
}

std::string Text(const PassthroughPart& part) {
  return std::string(part.bytes.begin(), part.bytes.end());
}

TEST(ChartCache, PassthroughPathIndexKeepsFirstDuplicate) {
  std::vector<PassthroughPart> parts;
  parts.emplace_back("xl/charts/chart1.xml", "application/xml", std::vector<std::uint8_t>{'f', 'i', 'r', 's', 't'});
  parts.emplace_back("xl/charts/chart1.xml", "application/xml",
                     std::vector<std::uint8_t>{'s', 'e', 'c', 'o', 'n', 'd'});
  parts.emplace_back("xl/charts/chart2.xml", "application/xml", std::vector<std::uint8_t>{'t', 'w', 'o'});

  const io::PassthroughPartIndex index(parts);
  const PassthroughPart* first = index.find("xl/charts/chart1.xml");
  ASSERT_NE(first, nullptr);
  EXPECT_EQ(Text(*first), "first");
  EXPECT_EQ(index.find("xl/charts/missing.xml"), nullptr);
}

/// Path of the first chart part whose text contains `needle`.
std::string ChartPathWith(const Workbook& wb, const std::string& needle) {
  auto refs = all_chart_parts(wb);
  for (const SheetChartPartRef& entry : refs) {
    const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, entry.ref.part_path);
    if (part != nullptr && Contains(std::string(part->bytes.begin(), part->bytes.end()), needle)) {
      return entry.ref.part_path;
    }
  }
  ADD_FAILURE() << "no chart part with " << needle;
  return {};
}

TEST(ChartCache, RefreshUsesFirstDuplicateChartPart) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  std::vector<PassthroughPart> parts = wb.passthrough_parts();
  std::size_t position = parts.size();
  for (std::size_t i = 0; i < parts.size(); ++i) {
    if (parts[i].path == path) {
      position = i;
      break;
    }
  }
  ASSERT_LT(position, parts.size());
  wb.sheet(0).set_cell_value(1, 1, Value::number(99));
  ASSERT_FALSE(refreshed_chart_parts(wb).empty());
  PassthroughPart duplicate = parts[position];
  duplicate.bytes = {'n', 'o', 't', ' ', 'x', 'm', 'l'};
  parts.insert(parts.begin() + static_cast<std::ptrdiff_t>(position), std::move(duplicate));
  wb.set_passthrough_parts(std::move(parts));
  ASSERT_FALSE(all_chart_parts(wb).empty());

  // Refresh reads the first duplicate, so its malformed bytes suppress
  // replacement for this path; other charts still refresh.
  bool duplicate_was_refreshed = false;
  for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
    duplicate_was_refreshed = duplicate_was_refreshed || part.path == path;
  }
  EXPECT_FALSE(duplicate_was_refreshed);
}

/// The refreshed part at `path`, or an empty string when it was not rewritten.
std::string RefreshedText(const Workbook& wb, const std::string& path) {
  for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
    if (part.path == path) {
      return Text(part);
    }
  }
  return {};
}

void Replace(std::string& text, const std::string& from, const std::string& to) {
  const std::size_t at = text.find(from);
  ASSERT_NE(at, std::string::npos) << from;
  text.replace(at, from.size(), to);
}

void SetPart(Workbook& wb, const std::string& path, const std::string& text) {
  auto stored = wb.replace_passthrough_part(path, std::vector<std::uint8_t>(text.begin(), text.end()));
  ASSERT_TRUE(static_cast<bool>(stored));
}

/// Gives cell (`row`, `col`) of sheet 0 the number format `code` under custom id `id`.
void SetFormat(Workbook& wb, std::uint32_t row, std::uint32_t col, std::uint16_t id, const char* code) {
  StylesTable& st = wb.mutable_styles();
  if (code != nullptr) {
    st.num_fmt_strings.emplace_back(code);
    st.num_fmts.push_back(NumFmtRecord{id, static_cast<std::uint32_t>(st.num_fmt_strings.size() - 1U)});
  }
  CellXf xf;
  xf.num_fmt_id = id;
  xf.apply_number_format = true;
  st.cell_xfs.push_back(xf);
  ASSERT_TRUE(
      static_cast<bool>(wb.set_cell_xf_index(0, row, col, static_cast<std::uint32_t>(st.cell_xfs.size() - 1U))));
}

// Excel's own caches already match its cells: nothing is rewritten.
TEST(ChartCache, ExcelSavedFixturesNeedNoRefresh) {
  const char* const names[] = {"chart_area.xlsx",       "chart_bar.xlsx",    "chart_cache.xlsx",  "chart_chartex.xlsx",
                               "chart_chartsheet.xlsx", "chart_column.xlsx", "chart_combo.xlsx",  "chart_doughnut.xlsx",
                               "chart_data.xlsx",       "chart_filter.xlsx", "chart_format.xlsx", "chart_line.xlsx",
                               "chart_pie.xlsx",        "chart_pivot.xlsx",  "chart_refs.xlsx",   "chart_scatter.xlsx",
                               "chart_xlsb.xlsb"};
  for (const char* name : names) {
    const Workbook wb = LoadFixture(name);
    for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
      ADD_FAILURE() << name << " refreshed " << part.path << "\n" << Text(part);
    }
  }
}

// Built-in ids 1-81, one per cell, saved by Mac Excel 365 16.118 in the UI locale each file is named after:
// every cached code, the locale's currency and escaped literals included, is what we would write.
TEST(ChartCache, BuiltinIdsCacheTheLocaleSpelling) {
  const std::pair<const char*, ExcelProfile> cases[] = {
      {"chart_builtin_codes/ja_jp.xlsx", mac_365_ja_jp_profile()},
      {"chart_builtin_codes/ja_jp.xlsb", mac_365_ja_jp_profile()},
      {"chart_builtin_codes/en_us.xlsx", mac_365_en_us_profile()},
      {"chart_builtin_codes/en_us.xlsb", mac_365_en_us_profile()},
      {"chart_builtin_codes/de_de.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kDeDE}},
      {"chart_builtin_codes/fr_fr.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kFrFR}},
      {"chart_builtin_codes/zh_cn.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN}},
      {"chart_builtin_codes/ko_kr.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kKoKR}},
      {"chart_builtin_codes/th_th.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kThTH}},
      {"chart_builtin_codes/es_es.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEsES}},
      {"chart_builtin_codes/es_mx.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEsMX}},
      {"chart_builtin_codes/pt_br.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kPtBR}},
      {"chart_builtin_codes/ru_ru.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kRuRU}},
      {"chart_builtin_codes/zh_tw.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhTW}},
      {"chart_builtin_codes/it_it.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kItIT}},
      {"chart_builtin_codes/nl_nl.xlsx", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kNlNL}},
  };
  for (const auto& [name, profile] : cases) {
    Workbook wb = LoadFixture(name);
    wb.set_excel_profile(profile);
    for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
      ADD_FAILURE() << name << " refreshed " << part.path << "\n" << Text(part);
    }
  }
}

// A chart's c:date1904 is saved as the workbook's date system, as Excel rewrites it; Excel's saves stay as they are.
TEST(ChartCache, DateSystemFlagIsSavedAsTheWorkbooks) {
  const std::pair<const char*, const char*> stale[] = {
      {"chart_date_system/part1904_book1900.xlsx", "<c:date1904 val=\"0\"/>"},
      {"chart_date_system/part1900_book1904.xlsx", "<c:date1904 val=\"1\"/>"},
  };
  for (const auto& [name, flag] : stale) {
    Workbook wb = LoadFixture(name);
    wb.set_excel_profile(mac_365_ja_jp_profile());
    const std::vector<PassthroughPart> got = refreshed_chart_parts(wb);
    ASSERT_EQ(got.size(), 1U) << name;
    EXPECT_TRUE(Contains(Text(got[0]), flag)) << name;
  }
  for (const char* name :
       {"chart_date_system/part1904_book1900_excel.xlsx", "chart_date_system/part1900_book1904_excel.xlsx"}) {
    Workbook wb = LoadFixture(name);
    wb.set_excel_profile(mac_365_ja_jp_profile());
    for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
      ADD_FAILURE() << name << " refreshed " << part.path << "\n" << Text(part);
    }
  }
}

// A two-level category over whole columns (or rows) keeps that orientation however few cells hold data; its cache
// stops at the last populated point, a bounded reference's too, while the values' cache spans the reference, as Excel
// saves them.
TEST(ChartCache, MultiLevelCategoryCacheMatchesExcelSaves) {
  for (const char* name : {"chart_multilevel_extent/row1_excel.xlsx", "chart_multilevel_extent/rows_excel.xlsx",
                           "chart_multilevel_extent/cols3_excel.xlsx", "chart_multilevel_extent/bounded_excel.xlsx"}) {
    Workbook wb = LoadFixture(name);
    wb.set_excel_profile(mac_365_ja_jp_profile());
    for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
      ADD_FAILURE() << name << " refreshed " << part.path << "\n" << Text(part);
    }
  }
}

// A square two-level category runs its points along the series' values: across for a value row, down for a value
// column; a non-square one runs along its longer side whatever the values do (Excel saves).
TEST(ChartCache, SquareMultiLevelCategoryFollowsTheValuesInExcelSaves) {
  for (const char* name :
       {"chart_multilevel_extent/square2_row_excel.xlsx", "chart_multilevel_extent/square2_col_excel.xlsx",
        "chart_multilevel_extent/square3_row_excel.xlsx", "chart_multilevel_extent/square3_col_excel.xlsx",
        "chart_multilevel_extent/wide_row_excel.xlsx", "chart_multilevel_extent/tall_col_excel.xlsx"}) {
    Workbook wb = LoadFixture(name);
    wb.set_excel_profile(mac_365_ja_jp_profile());
    for (const PassthroughPart& part : refreshed_chart_parts(wb)) {
      ADD_FAILURE() << name << " refreshed " << part.path << "\n" << Text(part);
    }
  }
}

// A changed cell is cached in Excel's notation: 15 digits when they round-trip, else 17.
TEST(ChartCache, ChangedCellsAreCachedInExcelNotation) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  wb.sheet(0).set_cell_value(1, 1, Value::number(0.1 + 0.2));
  wb.sheet(0).set_cell_value(2, 1, Value::number(1.0 / 3.0));
  wb.sheet(0).set_cell_value(3, 1, Value::number(1e-20));
  wb.sheet(0).set_cell_value(4, 1, Value::number(0.1));
  const std::string text = RefreshedText(wb, path);
  ASSERT_FALSE(text.empty());
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"0\"><c:v>0.30000000000000004</c:v></c:pt>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>0.33333333333333331</c:v></c:pt>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"2\"><c:v>9.9999999999999995E-21</c:v></c:pt>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"3\"><c:v>0.1</c:v></c:pt>"));
  // The rewrite is idempotent: stored back, nothing is left to refresh for that part.
  SetPart(wb, path, text);
  EXPECT_EQ(RefreshedText(wb, path), "");
}

TEST(ChartCache, NonNormalNumbersMatchNumErrorAndRefreshOnce) {
  Workbook num_error = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(num_error, "Sheet1!$B$2:$B$5");
  num_error.sheet(0).set_cell_value(1U, 1U, Value::error(ErrorCode::Num));
  const std::string num_error_cache = RefreshedText(num_error, path);
  ASSERT_FALSE(num_error_cache.empty());
  EXPECT_TRUE(Contains(num_error_cache, "<c:pt idx=\"0\"><c:v>0</c:v></c:pt>"));

  const double nonfinite_values[] = {
      std::numeric_limits<double>::quiet_NaN(),  std::numeric_limits<double>::infinity(),
      -std::numeric_limits<double>::infinity(),  -0.0,
      std::numeric_limits<double>::denorm_min(), -std::numeric_limits<double>::denorm_min()};
  for (const double value : nonfinite_values) {
    SCOPED_TRACE(value);
    Workbook wb = LoadFixture("chart_column.xlsx");
    const std::string nonfinite_path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
    ASSERT_EQ(nonfinite_path, path);
    wb.sheet(0).set_cell_value(1U, 1U, Value::number(value));

    const std::vector<PassthroughPart> refreshed = refreshed_chart_parts(wb);
    ASSERT_FALSE(refreshed.empty());
    bool found_target = false;
    for (const PassthroughPart& part : refreshed) {
      if (part.path == nonfinite_path) {
        found_target = true;
        EXPECT_EQ(Text(part), num_error_cache);
      }
      SetPart(wb, part.path, Text(part));
    }
    EXPECT_TRUE(found_target);
    EXPECT_TRUE(refreshed_chart_parts(wb).empty());
  }
}

TEST(ChartCache, NormalMinAndFiniteExtremesRemainNumeric) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  wb.sheet(0).set_cell_value(1U, 1U, Value::number(std::numeric_limits<double>::min()));
  wb.sheet(0).set_cell_value(2U, 1U, Value::number(std::numeric_limits<double>::max()));
  wb.sheet(0).set_cell_value(3U, 1U, Value::number(std::numeric_limits<double>::lowest()));
  wb.sheet(0).set_cell_value(4U, 1U, Value::number(1.0));

  const std::string refreshed = RefreshedText(wb, path);
  ASSERT_FALSE(refreshed.empty());
  const auto numeric_point = [&](std::uint32_t idx) {
    const std::string prefix = "<c:pt idx=\"" + std::to_string(idx) + "\"><c:v>";
    const std::size_t cache_start = refreshed.find("<c:numCache>");
    EXPECT_NE(cache_start, std::string::npos);
    if (cache_start == std::string::npos) {
      return 0.0;
    }
    const std::size_t start = refreshed.find(prefix, cache_start);
    EXPECT_NE(start, std::string::npos) << "idx=" << idx;
    if (start == std::string::npos) {
      return 0.0;
    }
    const std::size_t value_start = start + prefix.size();
    const std::size_t end = refreshed.find("</c:v>", value_start);
    EXPECT_NE(end, std::string::npos) << "idx=" << idx;
    if (end == std::string::npos) {
      return 0.0;
    }
    return std::stod(refreshed.substr(value_start, end - value_start));
  };
  EXPECT_EQ(numeric_point(0U), std::numeric_limits<double>::min());
  EXPECT_EQ(numeric_point(1U), std::numeric_limits<double>::max());
  EXPECT_EQ(numeric_point(2U), std::numeric_limits<double>::lowest());
  SetPart(wb, path, refreshed);
  EXPECT_EQ(RefreshedText(wb, path), "");
}

TEST(ChartCache, DeepExtensionWalkKeepsMatchedReferenceSubtreesPruned) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  std::string chart = PartText(wb, path);

  const std::size_t root_close = chart.rfind("</c:chartSpace>");
  ASSERT_NE(root_close, std::string::npos);
  chart.insert(root_close, DeepXml(10000U, "<x:leaf/>"));

  const std::size_t num_ref = chart.find("<c:numRef>");
  ASSERT_NE(num_ref, std::string::npos);
  const std::size_t num_ref_close = chart.find("</c:numRef>", num_ref);
  ASSERT_NE(num_ref_close, std::string::npos);
  chart.insert(num_ref_close, "<c:ser><c:val><c:numRef><c:f>Sheet1!$Z$1:$Z$1</c:f></c:numRef></c:val></c:ser>");
  SetPart(wb, path, chart);
  wb.sheet(0).set_cell_value(1, 1, Value::number(50));
  wb.sheet(0).set_cell_value(0, 25, Value::number(7777777.25));

  std::string refreshed;
  testing_support::RunOnSmallStack([&] { refreshed = RefreshedText(wb, path); });
  ASSERT_FALSE(refreshed.empty());
  EXPECT_TRUE(Contains(refreshed, "<c:pt idx=\"0\"><c:v>50</c:v></c:pt>"));
  EXPECT_FALSE(Contains(refreshed, "7777777.25"));
}

// A cache gone stale is rewritten to what Excel wrote for the same cells.
TEST(ChartCache, StaleCacheIsRefreshedToTheOriginal) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  const std::string original = PartText(wb, path);
  std::string stale = original;
  Replace(stale, "<c:v>S1</c:v>", "<c:v>OLD</c:v>");
  Replace(stale, "<c:v>7</c:v>", "<c:v>111</c:v>");
  Replace(stale, "<c:ptCount val=\"4\"/><c:pt idx=\"0\"><c:v>a</c:v>",
          "<c:ptCount val=\"9\"/><c:pt idx=\"0\"><c:v>a</c:v>");
  SetPart(wb, path, stale);
  const std::string refreshed = RefreshedText(wb, path);
  ASSERT_FALSE(refreshed.empty());
  EXPECT_TRUE(Contains(refreshed, "<c:v>S1</c:v>"));
  EXPECT_FALSE(Contains(refreshed, "OLD"));
  EXPECT_TRUE(Contains(refreshed, "<c:v>7</c:v>"));
  EXPECT_FALSE(Contains(refreshed, "111"));
  EXPECT_FALSE(Contains(refreshed, "<c:ptCount val=\"9\"/>"));
  // The same refresh applied to the original yields the same bytes as Excel's part.
  SetPart(wb, path, refreshed);
  EXPECT_EQ(RefreshedText(wb, path), "");
}

TEST(ChartCache, RefAndExternalReferencesAreLeftAlone) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  std::string text = PartText(wb, path);
  Replace(text, "<c:f>Sheet1!$B$2:$B$5</c:f>", "<c:f>#REF!</c:f>");
  Replace(text, "<c:f>Sheet1!$A$2:$A$5</c:f>", "<c:f>[1]Sheet1!$A$2:$A$5</c:f>");
  Replace(text, "<c:v>S1</c:v>", "<c:v>OLD</c:v>");  // the one reference still resolvable
  SetPart(wb, path, text);
  wb.sheet(0).set_cell_value(1, 1, Value::number(50));
  const std::string refreshed = RefreshedText(wb, path);
  ASSERT_FALSE(refreshed.empty());
  EXPECT_TRUE(Contains(refreshed, "<c:v>S1</c:v>"));
  EXPECT_FALSE(Contains(refreshed, "<c:v>50</c:v>"));
  EXPECT_TRUE(Contains(refreshed, "<c:f>#REF!</c:f>"));
  EXPECT_TRUE(Contains(refreshed, "<c:v>d</c:v>"));
}

TEST(ChartCache, PivotAndChartexPartsAreNotRefreshed) {
  for (const char* name : {"chart_pivot.xlsx", "chart_chartex.xlsx"}) {
    Workbook wb = LoadFixture(name);
    auto refs = all_chart_parts(wb);
    for (const SheetChartPartRef& entry : refs) {
      std::string text = PartText(wb, entry.ref.part_path);
      const std::size_t at = text.find("<c:v>");
      if (at != std::string::npos) {
        text.replace(at, 5, "<c:v>x");  // stale the first cached value
        SetPart(wb, entry.ref.part_path, text);
      }
    }
    EXPECT_TRUE(refreshed_chart_parts(wb).empty()) << name;
  }
}

// A whole-column reference keeps Excel's full count; only non-blank cells carry a point.
TEST(ChartCache, WholeColumnUsesTheFullPointCount) {
  Workbook wb = LoadFixture("chart_refs.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$B:$B</c:f>");
  wb.sheet(0).set_cell_value(1, 1, Value::number(100));
  const std::string text = RefreshedText(wb, path);
  ASSERT_FALSE(text.empty());
  EXPECT_TRUE(Contains(text, "<c:ptCount val=\"1048576\"/>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>100</c:v></c:pt>"));
  EXPECT_FALSE(Contains(text, "<c:pt idx=\"1048575\">"));
}

// A ref whose populated cells exceed the range-expansion budget keeps its cache.
TEST(ChartCache, OverBudgetReferenceKeepsItsExistingCache) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  std::string text = PartText(wb, path);
  Replace(text, "<c:f>Sheet1!$B$2:$B$5</c:f>", "<c:f>Sheet1!$B$2:$XFD$1048575</c:f>");
  Replace(text, "<c:v>7</c:v>", "<c:v>111</c:v>");
  Replace(text, "<c:v>S1</c:v>", "<c:v>OLD</c:v>");  // forces the part to be rewritten
  SetPart(wb, path, text);
  wb.sheet(0).set_cell_value(Sheet::kMaxRows - 2U, Sheet::kMaxCols - 1U, Value::number(1));
  const std::string refreshed = RefreshedText(wb, path);
  ASSERT_FALSE(refreshed.empty());
  EXPECT_TRUE(Contains(refreshed, "<c:v>S1</c:v>"));
  EXPECT_TRUE(Contains(refreshed, "<c:v>111</c:v>"));
}

TEST(ChartCache, OverBudgetMultiLevelReferenceKeepsItsExistingCache) {
  Workbook wb = LoadFixture("chart_data.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$F$2:$G$9</c:f>");
  std::string text = PartText(wb, path);
  Replace(text, "<c:f>Sheet1!$F$2:$G$9</c:f>", "<c:f>Sheet1!$F$2:$XFD$1048575</c:f>");
  SetPart(wb, path, text);
  const std::size_t open = text.find("<c:multiLvlStrCache>");
  const std::size_t close = text.find("</c:multiLvlStrCache>");
  ASSERT_NE(open, std::string::npos);
  ASSERT_NE(close, std::string::npos);
  const std::string cache = text.substr(open, close - open);
  wb.sheet(0).set_cell_value(Sheet::kMaxRows - 2U, Sheet::kMaxCols - 1U, Value::number(1));
  const std::string refreshed = RefreshedText(wb, path);
  EXPECT_TRUE(refreshed.empty() || Contains(refreshed, cache));
}

TEST(ChartCache, MultiLevelCategoryRefreshesBothLevels) {
  Workbook wb = LoadFixture("chart_data.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$F$2:$G$9</c:f>");
  wb.sheet(0).set_cell_value(1, 5, Value::text("Z1"));
  wb.sheet(0).set_cell_value(2, 6, Value::text("new"));
  const std::string text = RefreshedText(wb, path);
  ASSERT_FALSE(text.empty());
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>new</c:v></c:pt>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"0\"><c:v>Z1</c:v></c:pt>"));
  EXPECT_FALSE(Contains(text, "<c:v>G1</c:v>"));
}

// A two-level category's points stop at its last populated cell: a hidden row before it drops out, rows past it
// never count, hidden or not.
TEST(ChartCache, MultiLevelCategoryStopsAtItsPopulatedCells) {
  Workbook wb = LoadFixture("chart_data.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$F$2:$G$9</c:f>");
  std::string text = PartText(wb, path);
  Replace(text, "<c:f>Sheet1!$F$2:$G$9</c:f>", "<c:f>Sheet1!$F$2:$G$100000</c:f>");
  SetPart(wb, path, text);
  const auto set_row = [&wb](std::uint32_t row, bool hidden) {
    RowLayout entry;
    entry.row = row;
    entry.hidden = hidden;
    insert_row_override(wb.sheet(0).mutable_layout(), entry);
  };
  set_row(4U, true);
  set_row(70000U, false);
  // F2:G9 holds the cells: rows 2..9 less the hidden row 5.
  std::string refreshed = RefreshedText(wb, path);
  ASSERT_FALSE(refreshed.empty());
  EXPECT_TRUE(Contains(refreshed, "<c:multiLvlStrCache><c:ptCount val=\"7\"/>"));

  // Rows hidden by default: the visible overrides inside the populated part count, the one past it does not, so
  // the stored 8-point cache of F2:G9 stays current.
  wb.sheet(0).mutable_format_defaults().zero_height = true;
  wb.sheet(0).mutable_layout().row_overrides.clear();
  for (const std::uint32_t row : {1U, 2U, 3U, 4U, 5U, 6U, 7U, 8U, 70000U}) {
    set_row(row, false);
  }
  ASSERT_TRUE(Contains(text, "<c:multiLvlStrCache><c:ptCount val=\"8\"/>"));
  EXPECT_TRUE(RefreshedText(wb, path).empty());
}

// A series hidden by a chart filter keeps its cache current.
TEST(ChartCache, FilteredSeriesIsRefreshed) {
  Workbook wb = LoadFixture("chart_filter.xlsx");
  const std::string path = ChartPathWith(wb, "<c15:sqref>Sheet1!$C$2:$C$5</c15:sqref>");
  wb.sheet(0).set_cell_value(2, 2, Value::number(99));
  const std::string text = RefreshedText(wb, path);
  ASSERT_FALSE(text.empty());
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>99</c:v></c:pt>"));
  EXPECT_FALSE(Contains(text, "<c:v>5</c:v></c:pt><c:pt idx=\"2\"><c:v>6"));
}

// A numeric category that gains text becomes a string reference.
TEST(ChartCache, NumericCategoryWithTextBecomesStringReference) {
  Workbook wb = LoadFixture("chart_cache.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$J$2:$J$5</c:f>");
  wb.sheet(0).set_cell_value(2, 9, Value::text("x"));
  const std::string text = RefreshedText(wb, path);
  ASSERT_FALSE(text.empty());
  EXPECT_TRUE(Contains(text, "<c:cat><c:strRef><c:f>Sheet1!$J$2:$J$5</c:f><c:strCache><c:ptCount val=\"4\"/>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>x</c:v></c:pt>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"0\"><c:v>10</c:v></c:pt>"));
}

TEST(ChartCache, LegacyStringCacheEscapesOoxmlNotationOnceAcrossMutation) {
  Workbook wb = LoadFixture("chart_cache.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$J$2:$J$5</c:f>");
  const std::string first_value = "literal _x0041_ _x005F_x0041_ & <猫>\r\x01";
  wb.sheet(0).set_cell_value(2, 9, Value::text(first_value));

  const std::string first = RefreshedText(wb, path);
  ASSERT_FALSE(first.empty());
  EXPECT_TRUE(Contains(first,
                       "<c:v>literal _x005F_x0041_ _x005F_x005F_x005F_x0041_ &amp; &lt;猫&gt;"
                       "_x000D__x0001_</c:v>"));
  EXPECT_FALSE(Contains(first, "&amp;amp;"));
  SetPart(wb, path, first);
  EXPECT_TRUE(RefreshedText(wb, path).empty());

  const std::string changed_value = "changed _x0041_ _x005F_x0041_ & <魚>\r\x02";
  wb.sheet(0).set_cell_value(2, 9, Value::text(changed_value));
  const std::string second = RefreshedText(wb, path);
  ASSERT_FALSE(second.empty());
  EXPECT_TRUE(Contains(second,
                       "<c:v>changed _x005F_x0041_ _x005F_x005F_x005F_x0041_ &amp; &lt;魚&gt;"
                       "_x000D__x0002_</c:v>"));
  EXPECT_FALSE(Contains(second, "&amp;amp;"));
  SetPart(wb, path, second);
  EXPECT_TRUE(RefreshedText(wb, path).empty());
}

// A formula's "" in a value range is a 0 point; in a category it is no point.
TEST(ChartCache, EmptyStringIsZeroInValuesAndAbsentInCategories) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "Sheet1!$B$2:$B$5");
  Sheet& s = wb.sheet(0);
  for (std::uint32_t col : {0U, 1U}) {
    s.set_cell_formula(2, col, "=\"\"");
    s.set_cell_cached_value(2, col, Value::text(""));
  }
  const std::string text = RefreshedText(wb, path);
  ASSERT_FALSE(text.empty());
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>0</c:v></c:pt>"));
  EXPECT_FALSE(Contains(text, "<c:v>b</c:v>"));
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"2\"><c:v>c</c:v></c:pt>"));
}

// With every point hidden, a reference keeps `c:f` and loses its cache.
TEST(ChartCache, FullyHiddenReferencesLoseTheirCache) {
  Workbook wb = LoadFixture("chart_data.xlsx");
  const std::string multi = ChartPathWith(wb, "<c:f>Sheet1!$F$2:$G$9</c:f>");
  const std::string flat = ChartPathWith(wb, "<c:f>Sheet1!$A$2:$A$9</c:f>");
  for (std::uint32_t row = 1; row <= 8; ++row) {
    RowLayout entry;
    entry.row = row;
    entry.hidden = true;
    insert_row_override(wb.sheet(0).mutable_layout(), entry);
  }
  for (const std::string& path : {multi, flat}) {
    const std::string text = RefreshedText(wb, path);
    ASSERT_FALSE(text.empty()) << path;
    EXPECT_FALSE(Contains(text, "multiLvlStrCache")) << path;
    EXPECT_FALSE(Contains(text, "<c:v>i1</c:v>")) << path;
  }
  EXPECT_TRUE(Contains(RefreshedText(wb, multi), "<c:f>Sheet1!$F$2:$G$9</c:f></c:multiLvlStrRef>"));
}

// Excel's save refreshes a linked chart or axis title like a series name.
TEST(ChartCache, LinkedTitlesAreRefreshed) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$C$2:$C$5</c:f>");
  const auto title = [](const char* ref) {
    return std::string("<c:title><c:tx><c:strRef><c:f>") + ref +
           "</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>STALE</c:v></c:pt></c:strCache>"
           "</c:strRef></c:tx><c:overlay val=\"0\"/></c:title>";
  };
  std::string text = PartText(wb, path);
  Replace(text, "<c:chart><c:autoTitleDeleted", "<c:chart>" + title("Sheet1!$B$1") + "<c:autoTitleDeleted");
  Replace(text, "<c:axPos val=\"b\"/>", "<c:axPos val=\"b\"/>" + title("Sheet1!$C$1"));
  SetPart(wb, path, text);
  const std::string out = RefreshedText(wb, path);
  EXPECT_FALSE(Contains(out, "STALE")) << out;
  for (const char* name : {"S1", "S2"}) {
    EXPECT_TRUE(Contains(out, std::string("<c:pt idx=\"0\"><c:v>") + name +
                                  "</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val=\"0\"/></c:title>"))
        << name;
  }
  SetPart(wb, path, out);
  EXPECT_TRUE(RefreshedText(wb, path).empty());
}

// Excel caches text through its format: `"Item "@` over `b` is cached as `Item b`.
TEST(ChartCache, TextIsCachedAsItsFormatDisplaysIt) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$C$2:$C$5</c:f>");
  SetFormat(wb, 2, 0, 200, "\"Item \"@");
  const std::string text = RefreshedText(wb, path);
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"1\"><c:v>Item b</c:v></c:pt>")) << text;
  EXPECT_TRUE(Contains(text, "<c:pt idx=\"0\"><c:v>a</c:v></c:pt>"));
}

// Measured on Excel: the cache takes the second cell's format, and a point whose format differs carries its own.
TEST(ChartCache, ValueCacheTakesTheSecondCellFormat) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const std::string path = ChartPathWith(wb, "<c:f>Sheet1!$B$2:$B$5</c:f>");
  SetFormat(wb, 1, 1, 14, nullptr);
  SetFormat(wb, 2, 1, 201, "yyyy\\-mm\\-dd");
  SetFormat(wb, 3, 1, 202, "0.0");
  const std::string text = RefreshedText(wb, path);
  EXPECT_TRUE(Contains(text,
                       "<c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>yyyy\\-mm\\-dd</c:formatCode>"
                       "<c:ptCount val=\"4\"/><c:pt idx=\"0\" formatCode=\"m/d/yy\"><c:v>1</c:v></c:pt>"
                       "<c:pt idx=\"1\"><c:v>2</c:v></c:pt><c:pt idx=\"2\" formatCode=\"0.0\"><c:v>3</c:v></c:pt>"
                       "<c:pt idx=\"3\" formatCode=\"General\"><c:v>7</c:v></c:pt>"))
      << text;
}

/// A `plot` element over value refs `refs` on axes 1 (category) and 2 (value, `linked` to the source).
std::string ValueAxisPart(const std::vector<std::string>& refs, bool linked = true,
                          const std::string& plot = "barChart", const std::string& grouping = "clustered") {
  std::string xml =
      "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:" +
      plot + "><c:grouping val=\"" + grouping + "\"/>";
  for (const std::string& ref : refs) {
    xml += "<c:ser><c:val><c:numRef><c:f>" + ref + "</c:f></c:numRef></c:val></c:ser>";
  }
  xml += "<c:axId val=\"1\"/><c:axId val=\"2\"/></c:" + plot +
         "><c:catAx><c:axId val=\"1\"/></c:catAx><c:valAx><c:axId val=\"2\"/>"
         "<c:numFmt formatCode=\"General\" sourceLinked=\"";
  xml += linked ? "1" : "0";
  return xml + "\"/></c:valAx></c:plotArea></c:chart></c:chartSpace>";
}

/// The value-axis code of `xml` after a save-time refresh over sheet 0.
std::string SavedAxisCode(const Workbook& wb, const std::string& xml, pugi::xml_document& doc) {
  EXPECT_TRUE(static_cast<bool>(doc.load_string(xml.c_str())));
  refresh_chart_caches(wb, 0, doc);
  return doc.select_node("//*[local-name()='valAx']/*[local-name()='numFmt']").node().attribute("formatCode").value();
}

std::string SavedAxisCode(const Workbook& wb, const std::string& xml) {
  pugi::xml_document doc;
  return SavedAxisCode(wb, xml, doc);
}

// A linked value axis takes the first cell's format; the cache keeps the second cell's.
TEST(ChartCache, LinkedValueAxisTakesTheFirstCellFormat) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 1, Value::number(1));
  SetFormat(wb, 0, 1, 2, nullptr);  // B1 0.00
  SetFormat(wb, 1, 1, 9, nullptr);  // B2 0%
  pugi::xml_document doc;
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B:$B"}), doc), "0.00");
  EXPECT_STREQ(doc.select_node("//*[local-name()='numCache']/*[local-name()='formatCode']").node().text().get(), "0%");
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B$1:$B$6"})), "0.00");
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B:$B"}, false)), "General");
  std::string scatter = ValueAxisPart({"Sheet1!$B:$B"}, true, "scatterChart");
  Replace(scatter, "<c:catAx><c:axId val=\"1\"/></c:catAx>", "<c:valAx><c:axId val=\"1\"/></c:valAx>");
  Replace(scatter, "<c:val>", "<c:yVal>");
  Replace(scatter, "</c:val>", "</c:yVal>");
  pugi::xml_document xy;
  ASSERT_TRUE(static_cast<bool>(xy.load_string(scatter.c_str())));
  refresh_chart_caches(wb, 0, xy);
  EXPECT_STREQ(xy.select_node("//*[local-name()='numFmt']").node().attribute("formatCode").value(), "General");
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B:$B"}, true, "barChart", "percentStacked")), "General");
}

TEST(ChartCache, LinkedValueAxisFormatIgnoresWhatTheCellHolds) {
  Workbook wb = Workbook::create();
  SetFormat(wb, 0, 1, 200, "0.0");                                       // B1 blank
  SetFormat(wb, 1, 1, 2, nullptr);                                       // B2 0.00
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B:$B"})), "0.0");  // no values at all
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$D:$D"})), "General");
  wb.sheet(0).set_cell_value(1, 1, Value::number(5));
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B$1:$B$3"})), "0.0");

  SetFormat(wb, 0, 2, 2, nullptr);  // C1 text, 0.00
  SetFormat(wb, 1, 2, 9, nullptr);  // C2 0%
  wb.sheet(0).set_cell_text(0, 2, "x");
  wb.sheet(0).set_cell_value(1, 2, Value::number(5));
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$C$1:$C$2"})), "0.00");
}

TEST(ChartCache, LinkedValueAxisFollowsTheFirstSeries) {
  Workbook wb = Workbook::create();
  SetFormat(wb, 0, 1, 2, nullptr);  // B1 0.00
  SetFormat(wb, 0, 2, 9, nullptr);  // C1 0%
  EXPECT_EQ(SavedAxisCode(wb, ValueAxisPart({"Sheet1!$B$1:$B$2", "Sheet1!$C$1:$C$2"})), "0.00");
}

}  // namespace
}  // namespace formulon
