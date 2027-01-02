//
// A save for which the heap has no room is refused with `kOutOfMemory` at
// every place it asks, and the next save writes the same bytes as before.

#include <cstdint>
#include <string>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

using Saved = Expected<std::vector<std::uint8_t>, Error>;

struct UnlimitedAfter {
  ~UnlimitedAfter() { reset_heap_for_testing(); }
};

// Texts, a run of formulas long enough to be a shared group, a spill, and a merged range.
Workbook SmallBook() {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < 12U; ++row) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 0, Value::number(row))));
    wb.sheet(0).set_cell_text(row, 1, "text " + std::to_string(row));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 2, "=A" + std::to_string(row + 1U) + "*2")));
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=SEQUENCE(3,2)")));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0, 4), nullptr);
  return wb;
}

void ExpectEveryRefusalReported(Saved (*save)(const Workbook&)) {
  const UnlimitedAfter restore;
  const Workbook wb = SmallBook();
  set_heap_for_testing(UINT64_MAX);
  const Saved whole = save(wb);
  const std::int64_t questions = reset_heap_for_testing();
  ASSERT_TRUE(static_cast<bool>(whole));
  ASSERT_GT(questions, 10);
  for (std::int64_t at = 0; at < questions; ++at) {
    set_heap_for_testing(0U, at);
    const Saved refused = save(wb);
    ASSERT_FALSE(static_cast<bool>(refused)) << "question " << at;
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kOutOfMemory) << "question " << at;
    EXPECT_EQ(refused.error().context().rfind("part=heap requested=", 0), 0U) << refused.error().context();
  }
  reset_heap_for_testing();
  const Saved again = save(wb);
  ASSERT_TRUE(static_cast<bool>(again));
  EXPECT_EQ(again.value(), whole.value());
}

TEST(SaveOutOfMemory, EveryRefusalOfAnXlsxSaveIsReported) {
  ExpectEveryRefusalReported([](const Workbook& wb) { return write_ooxml(wb); });
}

TEST(SaveOutOfMemory, EveryRefusalOfAnXlsbSaveIsReported) {
  ExpectEveryRefusalReported([](const Workbook& wb) { return xlsb::write_xlsb(wb); });
}

// The question comes before the buffer is full, for the size it doubles to.
TEST(SaveOutOfMemory, ABufferAsksBeforeItIsFull) {
  const UnlimitedAfter restore;
  constexpr std::size_t kMiB = 1024U * 1024U;
  std::string buffer;
  buffer.reserve(8U * kMiB);
  set_heap_for_testing(0U);
  EXPECT_TRUE(static_cast<bool>(check_room_to_append(buffer)));
  EXPECT_FALSE(static_cast<bool>(check_room_to_append(buffer, 5U * kMiB)));
  buffer.resize(5U * kMiB);
  EXPECT_FALSE(static_cast<bool>(check_room_to_append(buffer)));
  set_heap_for_testing(kHeapReserveBytes + 2U * buffer.capacity() + 4U * kMiB);
  EXPECT_TRUE(static_cast<bool>(check_room_to_append(buffer)));
}

}  // namespace
}  // namespace io
}  // namespace formulon
