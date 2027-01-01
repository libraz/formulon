// A 3-D reference stores its BrtExternSheet index (ixti) as a u16. A
// formula whose sheet span sits past index 65535 cannot be written as a
// formula: the save keeps its cached value and counts it as downgraded,
// as for any formula the xlsb encoder cannot express.

#include <cstdint>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// A retained sheet tail holding a future-record block keeps the source BrtExternSheet table at the front of the
/// saved one. Seeding 65535 sheetless entries puts the first span the formulas name at index 65535.
Workbook BookWithSpansFrom65535() {
  Workbook wb = Workbook::create_empty();
  for (const char* name : {"T_0", "T_1", "T_2"}) {
    wb.add_sheet(name);
  }
  XlsbSheetTail tail;
  emit_frt_begin(tail.before_merges, 0x00000E02U);
  emit_record(tail.before_merges, 0x3FFEU, std::vector<std::uint8_t>{0x42U, 0x31U, 0xA5U, 0x5AU});
  emit_record(tail.before_merges, kFrtEnd, ByteSpan{});
  tail.extern_sheets.assign(0xFFFFU, XlsbExternSheetEntry{});
  wb.sheet(0).set_xlsb_tail(std::move(tail));
  // Spans in first-encounter order: T_1:T_2 at 65535, T_0:T_2 at 65536, the single-sheet area T_1 at 65537.
  wb.sheet(0).set_cell_formula(0, 0, "=SUM(T_1:T_2!A1)");
  wb.sheet(0).set_cell_formula(1, 0, "=SUM(T_0:T_2!A1)");
  wb.sheet(0).set_cell_formula(2, 0, "=SUM(T_1!A1:B2)");
  return wb;
}

TEST(XlsbExternSheetIndexLimit, SpansPastTheLastIndexKeepTheirCachedValues) {
  const Workbook wb = BookWithSpansFrom65535();
  auto saved = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 2U);
  const std::vector<std::uint8_t>& bytes = saved.value().bytes;
  auto loaded = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Sheet& sheet = loaded.value().workbook.sheet(0);
  // The span at the last index still reads back as written.
  ASSERT_NE(sheet.cell_at(0U, 0U), nullptr);
  EXPECT_EQ(sheet.cell_at(0U, 0U)->formula_text, wb.sheet(0).cell_at(0U, 0U)->formula_text);
  for (const std::uint32_t row : {1U, 2U}) {
    const Cell* past = sheet.cell_at(row, 0U);
    EXPECT_TRUE(past == nullptr || past->formula_text.empty()) << row;
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
