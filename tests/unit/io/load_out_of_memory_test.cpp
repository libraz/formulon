//
// A load for which the heap has no room is refused with `kOutOfMemory` at
// every place it asks, and never hands over a book with content missing.

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "utils/heap_budget.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace {

struct UnlimitedAfter {
  ~UnlimitedAfter() { reset_heap_for_testing(); }
};

// Texts, numbers, a run of formulas long enough to be a shared group, and a cycle.
Workbook SmallBook() {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < 12U; ++row) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 0, Value::number(row))));
    wb.sheet(0).set_cell_text(row, 1, "text " + std::to_string(row));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 2, "=A" + std::to_string(row + 1U) + "*2")));
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=F1+1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 5, "=E1-1")));
  return wb;
}

// The code a load ends with; kOk when it hands a book over.
FormulonErrorCode LoadCode(const std::vector<std::uint8_t>& bytes, bool xlsb, std::string* context) {
  const auto code_of = [context](const auto& loaded) {
    if (loaded) {
      return FormulonErrorCode::kOk;
    }
    *context = loaded.error().context();
    return loaded.error().code;
  };
  return xlsb ? code_of(xlsb::read_xlsb(test::span_of(bytes))) : code_of(read_ooxml(test::span_of(bytes)));
}

// Refuses each question of the load of `bytes` in turn.
void ExpectEveryRefusalReported(const std::vector<std::uint8_t>& bytes, bool xlsb, const std::string& name) {
  const UnlimitedAfter restore;
  std::string context;
  set_heap_for_testing(UINT64_MAX);
  ASSERT_EQ(LoadCode(bytes, xlsb, &context), FormulonErrorCode::kOk) << name << " " << context;
  const std::int64_t questions = reset_heap_for_testing();
  ASSERT_GT(questions, 5) << name;
  for (std::int64_t at = 0; at < questions; ++at) {
    set_heap_for_testing(0U, at);
    EXPECT_EQ(LoadCode(bytes, xlsb, &context), FormulonErrorCode::kOutOfMemory) << name << " question " << at;
    EXPECT_EQ(context.rfind("part=heap requested=", 0), 0U) << name << " question " << at << " " << context;
  }
}

TEST(LoadOutOfMemory, EveryRefusalOfAnXlsxLoadIsReported) {
  auto saved = write_ooxml(SmallBook());
  ASSERT_TRUE(static_cast<bool>(saved));
  ExpectEveryRefusalReported(saved.value(), false, "xlsx");
}

TEST(LoadOutOfMemory, EveryRefusalOfAnXlsbLoadIsReported) {
  auto saved = xlsb::write_xlsb(SmallBook());
  ASSERT_TRUE(static_cast<bool>(saved));
  ExpectEveryRefusalReported(saved.value(), true, "xlsb");
}

// Parts a reader goes on without when they cannot be read are not dropped for lack of memory.
TEST(LoadOutOfMemory, AnOptionalPartIsNotDropped) {
  const std::string dir = std::string(FORMULON_FIXTURES_DIR) + "/excel/";
  for (const char* file : {"rich_errors/b3_mixed.xlsx", "rich_errors/b4_spill.xlsx", "rich_errors/b4_value.xlsx"}) {
    const std::vector<std::uint8_t> bytes = test::read_file_bytes(dir + file);
    ASSERT_FALSE(bytes.empty()) << file;
    ExpectEveryRefusalReported(bytes, false, file);
  }
}

// A book already open keeps its cells when another load is refused.
TEST(LoadOutOfMemory, AnOpenBookIsUntouched) {
  const UnlimitedAfter restore;
  auto saved = write_ooxml(SmallBook());
  ASSERT_TRUE(static_cast<bool>(saved));
  auto open = read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(open));
  Workbook wb = std::move(open.value().workbook);
  std::string context;
  set_heap_for_testing(0U);
  EXPECT_EQ(LoadCode(saved.value(), false, &context), FormulonErrorCode::kOutOfMemory);
  reset_heap_for_testing();
  ASSERT_NE(wb.sheet(0).cell_at(11, 2), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(11, 2)->formula_text, "=A12*2");
  EXPECT_EQ(LoadCode(saved.value(), false, &context), FormulonErrorCode::kOk);
}

}  // namespace
}  // namespace io
}  // namespace formulon
