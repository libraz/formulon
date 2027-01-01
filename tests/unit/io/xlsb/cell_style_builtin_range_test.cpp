//
// BrtStyle holds the built-in id and the outline level in one byte each: a style whose id or level the byte cannot
// hold is written as a custom style rather than as whichever built-in the low byte names. Byte-valued ids and levels
// are written as stored.

#include <cstdint>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/styles_reader.h"
#include "io/xlsb/styles_writer.h"
#include "styles.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

CellStyleRecord Style(const char* name, std::uint32_t builtin_id, std::uint32_t i_level) {
  CellStyleRecord rec;
  rec.name = name;
  rec.builtin_id = builtin_id;
  rec.i_level = i_level;
  return rec;
}

std::vector<CellStyleRecord> RoundTrip(const std::vector<CellStyleRecord>& styles) {
  StylesTable table;
  table.cell_styles = styles;
  const std::vector<std::uint8_t> bytes = write_styles_bin(table).value();
  auto back = read_styles_bin(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(back)) << (back ? "" : back.error().message());
  return back ? back.value().cell_styles : std::vector<CellStyleRecord>{};
}

TEST(XlsbCellStyleBuiltinRange, IdPastTheByteIsWrittenAsCustom) {
  CellStyleRecord odd = Style("Odd", 256U, 0U);
  odd.custom_builtin = true;
  const std::vector<CellStyleRecord> back = RoundTrip({Style("Normal", 0U, 0U), odd, Style("Odd2", 258U, 0U)});
  ASSERT_EQ(back.size(), 3U);
  EXPECT_EQ(back[0].builtin_id, 0U);
  EXPECT_EQ(back[1].name, "Odd");
  EXPECT_EQ(back[1].builtin_id, CellStyleRecord::kBuiltinIdNone);
  EXPECT_TRUE(back[1].custom_builtin);
  EXPECT_EQ(back[2].builtin_id, CellStyleRecord::kBuiltinIdNone);
}

TEST(XlsbCellStyleBuiltinRange, LevelPastTheByteIsWrittenAsCustom) {
  const std::vector<CellStyleRecord> back =
      RoundTrip({Style("Normal", 0U, 0U), Style("RowLevel_2", 1U, 1U), Style("Deep", 1U, 257U)});
  ASSERT_EQ(back.size(), 3U);
  EXPECT_EQ(back[1].builtin_id, 1U);
  EXPECT_EQ(back[1].i_level, 1U);
  EXPECT_EQ(back[2].name, "Deep");
  EXPECT_EQ(back[2].builtin_id, CellStyleRecord::kBuiltinIdNone);
  EXPECT_EQ(back[2].i_level, 0U);
}

TEST(XlsbCellStyleBuiltinRange, ByteValuedIdAndLevelRoundTripAsStored) {
  const std::vector<CellStyleRecord> back = RoundTrip(
      {Style("Normal", 0U, 0U), Style("A", 54U, 0U), Style("B", 255U, 0U), Style("C", 1U, 8U), Style("D", 2U, 255U)});
  ASSERT_EQ(back.size(), 5U);
  EXPECT_EQ(back[1].builtin_id, 54U);
  EXPECT_EQ(back[2].builtin_id, 255U);
  EXPECT_EQ(back[3].builtin_id, 1U);
  EXPECT_EQ(back[3].i_level, 8U);
  EXPECT_EQ(back[4].builtin_id, 2U);
  EXPECT_EQ(back[4].i_level, 255U);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
