//
// The `[N]` of a chart formula in an .xlsb: Mac Excel 365 writes the book's place in the supporting-book list, where
// this workbook's own record counts, and in an .xlsx its place among the linked books.

#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <string>
#include <vector>

#include "external_link.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb {
namespace {

namespace tc = test;

constexpr const char* kChart = "xl/charts/chart1.xml";
constexpr const char* kOwnReference = "=SUM(Sheet1:Sheet2!E9)";

/// The first `[N]` of a chart part; 0 when there is none.
std::uint32_t NumberIn(const std::vector<std::uint8_t>& chart) {
  const std::string xml(chart.begin(), chart.end());
  const std::size_t at = xml.find("<c:f>[");
  return at == std::string::npos ? 0U : static_cast<std::uint32_t>(std::atoi(xml.c_str() + at + 6U));
}

/// The number the chart of a saved package spells.
std::uint32_t SavedNumber(const tc::Bytes& package) {
  const auto part = tc::ReadPart(package, kChart);
  return part ? NumberIn(*part) : 0U;
}

/// The target of the link the chart of `wb` names.
std::string ChartTarget(const Workbook& wb) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path == kChart) {
      for (const ExternalLinkRecord& link : wb.external_links()) {
        if (link.index == NumberIn(part.bytes)) {
          return link.absolute_target.empty() ? link.target : link.absolute_target;
        }
      }
    }
  }
  return std::string();
}

/// The supporting-book records of a saved .xlsb in order, `S` for this workbook's own and `B` for a linked book.
std::string SupportingBooks(const tc::Bytes& package) {
  std::string out;
  const auto part = tc::ReadPart(package, "xl/workbook.bin");
  if (part) {
    for (const tc::IndexedRecord& rec : tc::SplitPart(*part)) {
      if (rec.type == static_cast<std::uint16_t>(XlsbRecordType::BrtSupSelf)) {
        out.push_back('S');
      } else if (rec.type == static_cast<std::uint16_t>(XlsbRecordType::BrtSupBookSrc)) {
        out.push_back('B');
      }
    }
  }
  return out;
}

struct Case {
  const char* name;
  std::size_t sheet;
  std::uint32_t row;
  bool own_reference;
  const char* books;
  std::uint32_t number;
};

TEST(XlsbChartLinkNumber, TheOwnRecordCounts) {
  const tc::Bytes source =
      tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/link_holder_order/chart_sheet2_cf_sheet3_saved.xlsx");
  ASSERT_EQ(SavedNumber(source), 2U);
  const Case cases[] = {
      {"no own reference", 0U, 0U, false, "BBB", 2U},
      {"own reference in the first cell", 0U, 0U, true, "SBBB", 3U},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.name);
    auto loaded = read_ooxml(ByteSpan{source.data(), source.size()});
    ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    const std::string target = ChartTarget(wb);
    ASSERT_FALSE(target.empty());
    if (c.own_reference) {
      wb.sheet(c.sheet).set_cell_formula(c.row, 0U, kOwnReference);
    }
    auto saved = write_xlsb(wb);
    ASSERT_TRUE(saved.has_value()) << saved.error().message();
    EXPECT_EQ(SupportingBooks(saved.value()), c.books);
    EXPECT_EQ(SavedNumber(saved.value()), c.number);
    EXPECT_EQ(ChartTarget(wb), target);

    // A load of an .xlsb may order the links anew, so from here the book the chart names is compared.
    auto again = read_xlsb(ByteSpan{saved.value().data(), saved.value().size()});
    ASSERT_TRUE(again.has_value()) << again.error().message();
    EXPECT_EQ(ChartTarget(again.value().workbook), target);
    auto resaved = write_xlsb(again.value().workbook);
    ASSERT_TRUE(resaved.has_value()) << resaved.error().message();
    auto third = read_xlsb(ByteSpan{resaved.value().data(), resaved.value().size()});
    ASSERT_TRUE(third.has_value()) << third.error().message();
    EXPECT_EQ(ChartTarget(third.value().workbook), target);
    auto xlsx = write_ooxml(again.value().workbook);
    ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
    auto reopened = read_ooxml(ByteSpan{xlsx.value().data(), xlsx.value().size()});
    ASSERT_TRUE(reopened.has_value()) << reopened.error().message();
    EXPECT_EQ(ChartTarget(reopened.value().workbook), target);
  }
}

// The own record behind the books leaves their places as they are.
TEST(XlsbChartLinkNumber, TheOwnRecordBehindTheBooksChangesNothing) {
  const tc::Bytes source =
      tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/link_holder_order/chart_sheet2_cf_sheet3_saved.xlsx");
  auto loaded = read_ooxml(ByteSpan{source.data(), source.size()});
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  const std::string target = ChartTarget(wb);
  // Cells that read each book, in order, then the own reference.
  std::uint32_t row = 0U;
  for (const char* text : {"=[1]A!A1", "=[2]A!A1", "=[3]A!A1", kOwnReference}) {
    wb.sheet(0).set_cell_formula(row++, 1U, text);
  }
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  EXPECT_EQ(SupportingBooks(saved.value()), "BBBS");
  EXPECT_EQ(SavedNumber(saved.value()), 2U);
  auto again = read_xlsb(ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(again.has_value()) << again.error().message();
  EXPECT_EQ(ChartTarget(again.value().workbook), target);
}

}  // namespace
}  // namespace formulon::io::xlsb
