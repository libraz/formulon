// A data table puts each input cell back as it held it once the table is computed.

#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "cell.h"
#include "data_table.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// A PNG whose header probes as 4 x 4.
std::vector<std::uint8_t> Png() {
  std::vector<std::uint8_t> out = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I', 'H', 'D', 'R'};
  for (int i = 0; i < 2; ++i) {
    out.insert(out.end(), {0, 0, 0, 4});
  }
  out.insert(out.end(), {8, 6, 0, 0, 0, 0x11, 0x11, 0x11, 0x11});
  return out;
}

TEST(WorkbookDataTableInputRestore, APictureInTheInputCellIsStillThereAfterTheTableIsComputed) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  const std::vector<std::uint8_t> image = Png();
  ASSERT_TRUE(wb.set_cell_picture(0, 0, 0, image.data(), image.size(), std::nullopt));
  ASSERT_TRUE(wb.sheet(0).cell_at(0, 0)->cached_value.is_picture());
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=ISNUMBER(A1)"));
  for (std::uint32_t k = 0; k < 3; ++k) {
    ASSERT_TRUE(wb.set_cell_value(0, 1 + k, 2, Value::number(10.0 * (k + 1))));
  }
  DataTableInput input;
  input.present = true;
  input.row = 0;
  input.col = 0;
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 3, 3, 3}, DataTableInput{}, input));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));

  const Cell* restored = wb.sheet(0).cell_at(0, 0);
  ASSERT_NE(restored, nullptr);
  EXPECT_TRUE(restored->cached_value.is_picture());
  EXPECT_TRUE(wb.cell_picture(0, 0, 0).has_value());
  for (std::uint32_t k = 0; k < 3; ++k) {
    const Cell* result = wb.sheet(0).cell_at(1 + k, 3);
    ASSERT_NE(result, nullptr);
    ASSERT_TRUE(result->cached_value.is_boolean()) << "row " << k;
    EXPECT_TRUE(result->cached_value.as_boolean()) << "row " << k;
  }
}

void AddColumnTable(Workbook& wb) {
  for (std::uint32_t k = 0; k < 3; ++k) {
    ASSERT_TRUE(wb.set_cell_value(0, 1 + k, 2, Value::number(10.0 * (k + 1))));
  }
  DataTableInput input;
  input.present = true;
  input.row = 0;
  input.col = 0;
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 3, 3, 3}, DataTableInput{}, input));
}

TEST(WorkbookDataTableInputRestore, TheFuriganaOfTheInputCellIsKept) {
  Workbook wb = Workbook::create_empty();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(wb.set_cell_text(0, 0, 0, "\xE6\x9D\xB1\xE4\xBA\xAC"));  // 東京
  const std::string reading = "\xE3\x83\x88\xE3\x82\xA6\xE3\x82\xAD\xE3\x83\xA7\xE3\x82\xA6";
  wb.sheet(0).set_cell_phonetic(0, 0, reading);
  PhoneticProperties props;
  props.font_id = 3;
  wb.sheet(0).set_cell_phonetic_props(0, 0, props);
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=PHONETIC(A1)"));
  AddColumnTable(wb);
  ASSERT_TRUE(wb.recalc(eval::default_registry()));

  const Cell* restored = wb.sheet(0).cell_at(0, 0);
  ASSERT_NE(restored, nullptr);
  ASSERT_EQ(restored->phonetic_runs().size(), 1U);
  EXPECT_EQ(restored->phonetic_runs()[0].text, reading);
  EXPECT_EQ(restored->phonetic_props.font_id, 3U);
  EXPECT_TRUE(restored->phonetic_present);
  const Cell* formula = wb.sheet(0).cell_at(0, 3);
  ASSERT_NE(formula, nullptr);
  ASSERT_TRUE(formula->cached_value.is_text());
  EXPECT_EQ(formula->cached_value.as_text(), reading);
}

TEST(WorkbookDataTableInputRestore, TheRichValueOfTheInputCellIsKept) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::error(ErrorCode::Value)));
  OpaqueRichValue rich;
  rich.structure_type = "_localImage";
  wb.sheet(0).set_rich_value(0, 0, rich);
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=ISNUMBER(A1)"));
  AddColumnTable(wb);
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  const std::optional<OpaqueRichValue> restored = wb.sheet(0).rich_value_at(0, 0);
  ASSERT_TRUE(restored.has_value());
  EXPECT_TRUE(*restored == rich);
}

}  // namespace
}  // namespace formulon
