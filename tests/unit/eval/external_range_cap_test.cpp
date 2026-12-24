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

// `Src.xlsx` sheet S, with XFD1010 = 1 cached.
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
  return rec;
}

TEST(ExternalRangeCap, AnExternalRangeOverTheCapReadsAsTheSameRangeOnTheWorkbooksOwnSheet) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("H");
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  wb.set_external_links(std::move(links));
  // Both ranges hold one value, at their far corner.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1009U, 16383U, Value::number(1.0))));
  const std::string shapes[][2] = {
      {"=SUM(", ")"},      {"=SUM(CHOOSE(1,", "))"},  {"=SUM(IF(TRUE,", "))"}, {"=COUNTA(INDEX(", ",0,0))"},
      {"=CHOOSE(1,", ")"}, {"=SUM(INDEX(", ",0,0))"}, {"=SUM(LET(x,", ",x))"}, {"=SUM(SUBTOTAL(9,", "))"},
  };
  constexpr std::uint32_t kCount = sizeof(shapes) / sizeof(shapes[0]);
  for (std::uint32_t r = 0; r < kCount; ++r) {
    const std::string local = shapes[r][0] + "B10:XFD1010" + shapes[r][1];
    const std::string external = shapes[r][0] + "[Src.xlsx]S!B10:XFD1010" + shapes[r][1];
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r, 0, local))) << local;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r, 1, external))) << external;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (std::uint32_t r = 0; r < kCount; ++r) {
    SCOPED_TRACE(shapes[r][0] + "..." + shapes[r][1]);
    const Value local = wb.sheet(0).resolve_cell_value(r, 0);
    const Value external = wb.sheet(0).resolve_cell_value(r, 1);
    EXPECT_EQ(external.debug_to_string(), local.debug_to_string());
    EXPECT_EQ(wb.sheet(0).error_detail_at(r, 1).has_value(), wb.sheet(0).error_detail_at(r, 0).has_value());
  }
}

}  // namespace
}  // namespace formulon
