// A reference into a supporting workbook that spans more cells than a range may expand to evaluates,
// and saves its error detail, as the same reference into the workbook's own sheet does.

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "external_book.h"
#include "external_link.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// `Src.xlsx` sheet S, with XFD1010 = 1 and E5 = 2 cached.
ExternalLinkRecord SourceLink() {
  ExternalLinkRecord rec;
  rec.index = 1;
  rec.rel_id = "rId3";
  rec.part_path = "xl/externalLinks/externalLink1.xml";
  rec.body_rel_id = "rId1";
  rec.target = "Src.xlsx";
  rec.absolute_target = "/Users/x/Src.xlsx";
  rec.absolute_rel_id = "rId2";
  rec.kind = ExternalLinkRecord::Kind::kExternalBook;
  rec.book.sheet_names = {"S"};
  rec.book.sheet_data = {true};
  ExternalCell cell;
  cell.value = Value::number(1.0);
  rec.book.cells.emplace(ExternalBook::cell_key(0, 1009, 16383), std::move(cell));
  ExternalCell near;
  near.value = Value::number(2.0);
  rec.book.cells.emplace(ExternalBook::cell_key(0, 4, 4), std::move(near));
  return rec;
}

// Another book's range is not read by its filled cells alone: one whose filled part is past the limit fails every call.
TEST(ExternalRangeCap, AnExternalRangeWithALargeFilledPartFailsEveryCall) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("H");
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  wb.set_external_links(std::move(links));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1009U, 16383U, Value::number(1.0))));
  const char* const shapes[][2] = {
      {"=CHOOSE(1,", ")"},
      {"=SUM(", ")"},
      {"=COUNT(", ")"},
      {"=COUNTA(", ")"},
      {"=SUM(CHOOSE(1,", "))"},
      {"=SUM(IF(TRUE,", "))"},
      {"=COUNTA(INDEX(", ",0,0))"},
      {"=SUM(INDEX(", ",0,0))"},
      {"=SUM(LET(x,", ",x))"},
      {"=SUM(SUBTOTAL(9,", "))"},
  };
  constexpr std::uint32_t kCount = sizeof(shapes) / sizeof(shapes[0]);
  for (std::uint32_t r = 0; r < kCount; ++r) {
    const std::string external = shapes[r][0] + std::string("[Src.xlsx]S!B10:XFD1010") + shapes[r][1];
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r, 1, external))) << external;
  }
  // The same range on this workbook's own sheet fails where the blanks are kept.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=CHOOSE(1,B10:XFD1010)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value refused = wb.sheet(0).resolve_cell_value(0, 0);
  ASSERT_TRUE(refused.is_error());
  EXPECT_EQ(refused.as_error(), ErrorCode::Calc);
  for (std::uint32_t r = 0; r < kCount; ++r) {
    SCOPED_TRACE(shapes[r][0] + std::string("...") + shapes[r][1]);
    EXPECT_EQ(wb.sheet(0).resolve_cell_value(r, 1).debug_to_string(), refused.debug_to_string());
    EXPECT_EQ(wb.sheet(0).error_detail_at(r, 1).has_value(), wb.sheet(0).error_detail_at(0, 0).has_value());
  }
}

TEST(ExternalRangeCap, AnExternalRangeIsReadByItsFilledPartAsTheWorkbooksOwnIs) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("H");
  wb.add_sheet("S");
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  wb.set_external_links(std::move(links));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 4U, 4U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 1009U, 16383U, Value::number(1.0))));
  const char* const shapes[][2] = {
      {"=SUM(", ")"},          {"=COUNT(", ")"},  {"=COUNTA(", ")"},         {"=COUNTBLANK(", ")"},
      {"=ROWS(", ")"},         {"=MEDIAN(", ")"}, {"=SUM(INDEX(", ",0,0))"}, {"=SUMPRODUCT(--(", ">0))"},
      {"=SUM(LET(x,", ",x))"},
  };
  std::uint32_t row = 0U;
  for (const char* range : {"S!D2:N1048576", "S!A20:N1048576", "S!D1:N1000000"}) {
    for (const auto& shape : shapes) {
      const std::string local = std::string(shape[0]) + range + shape[1];
      const std::string external = std::string(shape[0]) + "[Src.xlsx]" + range + shape[1];
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 0, local))) << local;
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 1, external))) << external;
      ++row;
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (std::uint32_t r = 0; r < row; ++r) {
    const Value local = wb.sheet(0).resolve_cell_value(r, 0);
    SCOPED_TRACE(std::string("shape ") + shapes[r % 9U][0] + " of range " + std::to_string(r / 9U));
    // The second range holds no number, so its median alone is an error.
    EXPECT_TRUE(!local.is_error() || local.as_error() == ErrorCode::Num) << local.debug_to_string();
    EXPECT_EQ(wb.sheet(0).resolve_cell_value(r, 1).debug_to_string(), local.debug_to_string());
  }
}

}  // namespace
}  // namespace formulon
