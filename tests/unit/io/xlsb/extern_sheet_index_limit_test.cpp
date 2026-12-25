// A 3-D reference stores its BrtExternSheet index (ixti) as a u16. A
// formula whose sheet span sits past index 65535 cannot be written as a
// formula: the save keeps its cached value and counts it as downgraded,
// as for any formula the xlsb encoder cannot express.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::size_t kSheets = 363;  // 363 * 362 / 2 distinct spans T_<a>:T_<b>, a < b.
constexpr std::size_t kRangesPerFormula = 255;

std::string Span(std::size_t first, std::size_t last) {
  return "T_" + std::to_string(first) + ":T_" + std::to_string(last) + "!A1";
}

/// Sheet T_0 column A holds SUM formulas over distinct spans in first-encounter order (T_<a>:T_<b>): rows 0..256 take
/// spans 0..65534, row 257 takes span 65535 alone, row 258 span 65536 alone, and row 259 the single-sheet area
/// T_7!A1:B2 first met after them.
Workbook BookWithSpans() {
  Workbook wb = Workbook::create_empty();
  for (std::size_t i = 0; i < kSheets; ++i) {
    wb.add_sheet("T_" + std::to_string(i));
  }
  std::vector<std::pair<std::size_t, std::size_t>> spans;
  for (std::size_t a = 0; a < kSheets && spans.size() <= 0x10000U; ++a) {
    for (std::size_t b = a + 1U; b < kSheets && spans.size() <= 0x10000U; ++b) {
      spans.emplace_back(a, b);
    }
  }
  std::uint32_t row = 0;
  std::size_t next = 0;
  while (next < 0xFFFFU) {
    std::string formula = "=SUM(";
    for (std::size_t k = 0; k < kRangesPerFormula; ++k, ++next) {
      formula += (k == 0U ? "" : ",") + Span(spans[next].first, spans[next].second);
    }
    wb.sheet(0).set_cell_formula(row++, 0, formula + ")");
  }
  wb.sheet(0).set_cell_formula(row++, 0, "=SUM(" + Span(spans[0xFFFFU].first, spans[0xFFFFU].second) + ")");
  wb.sheet(0).set_cell_formula(row++, 0, "=SUM(" + Span(spans[0x10000U].first, spans[0x10000U].second) + ")");
  wb.sheet(0).set_cell_formula(row, 0, "=SUM(T_7!A1:B2)");
  return wb;
}

TEST(XlsbExternSheetIndexLimit, SpansPastTheLastIndexKeepTheirCachedValues) {
  const Workbook wb = BookWithSpans();
  auto saved = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 2U);
  const std::vector<std::uint8_t>& bytes = saved.value().bytes;
  auto loaded = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Sheet& sheet = loaded.value().workbook.sheet(0);
  // The span at the last index still reads back as written.
  ASSERT_NE(sheet.cell_at(257U, 0U), nullptr);
  EXPECT_EQ(sheet.cell_at(257U, 0U)->formula_text, wb.sheet(0).cell_at(257U, 0U)->formula_text);
  for (const std::uint32_t row : {258U, 259U}) {
    const Cell* past = sheet.cell_at(row, 0U);
    EXPECT_TRUE(past == nullptr || past->formula_text.empty()) << row;
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
