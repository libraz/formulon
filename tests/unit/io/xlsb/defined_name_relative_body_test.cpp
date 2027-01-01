//
// A defined name whose body holds relative references: the body is spelled as seen from A1, an xlsb save stores
// those A1-relative coordinates in a 3-D token with the relative flags set, and the load reads the same text back.
// A relative row or column that wraps past the grid edge ("one above A1") is spelled at that edge.

#include <cstddef>
#include <cstdint>
#include <map>
#include <string>
#include <vector>

#include "defined_name.h"
#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

std::uint32_t U32(ByteSpan span, std::size_t at) {
  return static_cast<std::uint32_t>(span.data[at]) | (static_cast<std::uint32_t>(span.data[at + 1]) << 8) |
         (static_cast<std::uint32_t>(span.data[at + 2]) << 16) | (static_cast<std::uint32_t>(span.data[at + 3]) << 24);
}

DefinedName Named(const char* name, const char* body, std::int32_t scope = -1) {
  DefinedName dn;
  dn.name = name;
  dn.formula = body;
  dn.local_sheet_id = scope;
  return dn;
}

Workbook TwoSheets() {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  return wb;
}

std::vector<std::uint8_t> Save(const Workbook& wb) {
  auto saved = write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? saved.value().bytes : std::vector<std::uint8_t>{};
}

std::map<std::string, std::string> LoadedBodies(const std::vector<std::uint8_t>& bytes) {
  std::map<std::string, std::string> out;
  auto loaded = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  if (loaded) {
    for (const DefinedName& dn : loaded.value().workbook.defined_names()) {
      out[dn.name] = dn.formula;
    }
  }
  return out;
}

/// The `rgce` of each user name in the saved `workbook.bin`.
std::map<std::string, std::vector<std::uint8_t>> SavedTokens(const std::vector<std::uint8_t>& bytes) {
  std::map<std::string, std::vector<std::uint8_t>> out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(ByteSpan{bytes.data(), bytes.size()})));
  auto book = zip.read_entry("xl/workbook.bin");
  if (!book) {
    ADD_FAILURE() << "workbook.bin missing";
    return out;
  }
  ByteSpan cursor{book.value().data(), book.value().size()};
  while (cursor.size > 0U) {
    auto record = read_record(cursor);
    if (!record) {
      ADD_FAILURE() << "unreadable record";
      break;
    }
    if (record.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
      continue;
    }
    const ByteSpan p = record.value().payload;
    const std::uint32_t chars = U32(p, 9);
    std::string name;
    for (std::uint32_t i = 0; i < chars; ++i) {
      name.push_back(static_cast<char>(p.data[13 + 2 * i]));  // the test's names are ASCII
    }
    const std::size_t at = 13U + 2U * chars;
    const std::uint32_t cce = U32(p, at);
    out[name] = std::vector<std::uint8_t>(p.data + at + 4, p.data + at + 4 + cce);
  }
  return out;
}

TEST(XlsbDefinedNameRelativeBody, RelativeBodiesReadBackAsWritten) {
  Workbook wb = TwoSheets();
  const std::map<std::string, std::string> bodies = {
      {"Here", "Sheet1!A1"},           {"ColFixed", "Sheet1!$A1"},   {"RowFixed", "Sheet1!A$1"},
      {"Strip", "Sheet1!A1:C1"},       {"Above", "Sheet1!A1048576"}, {"Left", "Sheet1!XFD1"},
      {"Corner", "Sheet1!XFD1048576"}, {"Mixed", "Data!$B2:C$3"},    {"Sum", "SUM(Sheet1!A1:A3)+Data!B1"},
  };
  std::vector<DefinedName> names;
  for (const auto& [name, body] : bodies) {
    names.push_back(Named(name.c_str(), body.c_str()));
  }
  names.push_back(Named("Local", "Data!A2", 1));
  wb.set_defined_names(names);
  const std::map<std::string, std::string> back = LoadedBodies(Save(wb));
  for (const auto& [name, body] : bodies) {
    const auto it = back.find(name);
    ASSERT_NE(it, back.end()) << name;
    EXPECT_EQ(it->second, body) << name;
  }
  const auto local = back.find("Local");
  ASSERT_NE(local, back.end());
  EXPECT_EQ(local->second, "Data!A2");
}

TEST(XlsbDefinedNameRelativeBody, RelativeCornerIsStoredAsA1RelativeCoordinatesWithItsFlags) {
  Workbook wb = TwoSheets();
  wb.set_defined_names({Named("Here", "Sheet1!A1"), Named("ColFixed", "Sheet1!$A1"), Named("Strip", "Sheet1!A1:C1"),
                        Named("Above", "Sheet1!A1048576")});
  const std::map<std::string, std::vector<std::uint8_t>> tokens = SavedTokens(Save(wb));
  // PtgRef3d: token, ixti u16, row u32, column u16 with 0x4000 column-relative and 0x8000 row-relative.
  const std::vector<std::uint8_t> here = {0x3A, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  const std::vector<std::uint8_t> col_fixed = {0x3A, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x80};
  const std::vector<std::uint8_t> above = {0x3A, 0x00, 0x00, 0xFF, 0xFF, 0x0F, 0x00, 0x00, 0xC0};
  // PtgArea3d: token, ixti u16, first and last row u32, first and last column u16.
  const std::vector<std::uint8_t> strip = {0x3B, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
                                           0x00, 0x00, 0x00, 0x00, 0xC0, 0x02, 0xC0};
  ASSERT_EQ(tokens.count("Here"), 1U);
  ASSERT_EQ(tokens.count("ColFixed"), 1U);
  ASSERT_EQ(tokens.count("Strip"), 1U);
  ASSERT_EQ(tokens.count("Above"), 1U);
  EXPECT_EQ(tokens.at("Here"), here);
  EXPECT_EQ(tokens.at("ColFixed"), col_fixed);
  EXPECT_EQ(tokens.at("Strip"), strip);
  EXPECT_EQ(tokens.at("Above"), above);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
