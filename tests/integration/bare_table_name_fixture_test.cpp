// A bare table name written into a part's formula text (`<f>ROWS(Table1)</f>`) is not a table reference: Excel
// opens it as a defined-name lookup that finds nothing, evaluates `#NAME?` and saves the text unchanged. Only
// entry binds a bare table name to `Table1[]`. `tests/fixtures/excel/bare_table_name/authored.xlsx` is written
// by a script without cached values; `excel_saved.xlsx` is Excel's save of it after a full recalculation.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/bare_table_name/" + name;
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

Workbook Load(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ReadFixture(name);
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

const Cell* At(const Workbook& wb, const char* a1) {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  EXPECT_TRUE(a1::parse_a1_ref(a1, &row, &col)) << a1;
  return wb.sheet(1U).cell_at(row, col);
}

TEST(BareTableNameFixture, PartTextEvaluatesAsAnUnknownNameAsExcelDoes) {
  Workbook ours = Load("authored.xlsx");
  const Workbook excel = Load("excel_saved.xlsx");
  ASSERT_EQ(ours.sheet_count(), 2U);
  ASSERT_EQ(excel.sheet_count(), 2U);
  ASSERT_TRUE(static_cast<bool>(ours.recalc(eval::default_registry())));
  for (const char* a1 : {"A1", "A2", "A3", "A4", "A5", "C1"}) {
    SCOPED_TRACE(a1);
    const Cell* mine = At(ours, a1);
    const Cell* theirs = At(excel, a1);
    ASSERT_NE(mine, nullptr);
    ASSERT_NE(theirs, nullptr);
    EXPECT_EQ(mine->formula_text, theirs->formula_text) << "the text is kept, not bound to Table1[]";
    EXPECT_EQ(mine->cached_value.kind(), theirs->cached_value.kind());
    if (theirs->cached_value.is_error()) {
      ASSERT_TRUE(mine->cached_value.is_error());
      EXPECT_EQ(mine->cached_value.as_error(), theirs->cached_value.as_error());
    } else if (theirs->cached_value.is_number()) {
      ASSERT_TRUE(mine->cached_value.is_number());
      EXPECT_EQ(mine->cached_value.as_number(), theirs->cached_value.as_number());
    }
  }
  // Excel's own verdict, so a fixture that lost its cached values cannot pass vacuously.
  ASSERT_NE(At(excel, "A2"), nullptr);
  ASSERT_TRUE(At(excel, "A2")->cached_value.is_error());
  EXPECT_EQ(At(excel, "A2")->cached_value.as_error(), ErrorCode::Name);
  ASSERT_NE(At(excel, "A4"), nullptr);
  EXPECT_EQ(At(excel, "A4")->cached_value.as_number(), 100.0);
}

}  // namespace
}  // namespace formulon
