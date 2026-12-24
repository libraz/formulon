// A `_xlfn.` / `_xlpm.` / `_xleta.` placeholder read from an `.xlsb` keeps
// the `fCalcExp` bit it was read with when the save declares it again.

#include <cstdint>
#include <cstdio>
#include <map>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "workbook.h"
#include "writer_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::uint16_t kBrtName = 39;
// grbit (4), chKey (1), itab (4), then cch and the UTF-16 name.
constexpr std::size_t kNameCchAt = 9;

std::vector<std::uint8_t> ReadFile(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* f = std::fopen(path.c_str(), "rb");
  if (f == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(f, 0, SEEK_END);
  const long size = std::ftell(f);
  std::fseek(f, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), f) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
  }
  std::fclose(f);
  return out;
}

std::uint32_t U32At(const std::uint8_t* p) {
  return static_cast<std::uint32_t>(p[0]) | static_cast<std::uint32_t>(p[1]) << 8U |
         static_cast<std::uint32_t>(p[2]) << 16U | static_cast<std::uint32_t>(p[3]) << 24U;
}

/// The flag word of every placeholder `BrtName` in `package`, keyed by its
/// ASCII-uppercased name.
std::map<std::string, std::uint32_t> PlaceholderFlags(const std::vector<std::uint8_t>& package) {
  std::map<std::string, std::uint32_t> out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/workbook.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  if (!part) {
    return out;
  }
  for (const FramedRecord& rec : split_records(part.value())) {
    if (rec.type != kBrtName || rec.payload.size < kNameCchAt + 4U) {
      continue;
    }
    const std::uint32_t cch = U32At(rec.payload.data + kNameCchAt);
    if (rec.payload.size < kNameCchAt + 4U + 2U * static_cast<std::size_t>(cch)) {
      continue;
    }
    std::string name;
    for (std::uint32_t i = 0; i < cch; ++i) {
      const std::uint8_t* unit = rec.payload.data + kNameCchAt + 4U + 2U * i;
      const char c = unit[1] == 0U && unit[0] < 0x80U ? static_cast<char>(unit[0]) : '?';
      name.push_back(c >= 'a' && c <= 'z' ? static_cast<char>(c - 'a' + 'A') : c);
    }
    if (name.rfind("_XLFN.", 0) == 0 || name.rfind("_XLPM.", 0) == 0 || name.rfind("_XLETA.", 0) == 0) {
      out[name] = U32At(rec.payload.data);
    }
  }
  return out;
}

TEST(XlsbPlaceholderCalcExp, ASavedPlaceholderKeepsTheBitItWasReadWith) {
  // e_calc2 marks _xlfn._xlws.FILTER, LAMBDA and SEQUENCE and leaves the other future functions unmarked;
  // provenance_reshape leaves its LAMBDA parameter unmarked.
  for (const char* stem : {"e_calc2", "provenance_reshape"}) {
    SCOPED_TRACE(stem);
    const std::vector<std::uint8_t> source =
        ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/rich_errors_xlsb/" + stem + ".xlsb");
    auto loaded = read_xlsb(SpanOf(source));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    auto written = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message;
    const std::map<std::string, std::uint32_t> before = PlaceholderFlags(source);
    const std::map<std::string, std::uint32_t> after = PlaceholderFlags(written.value().bytes);
    std::size_t compared = 0;
    for (const auto& [name, flags] : before) {
      const auto it = after.find(name);
      if (it == after.end()) {
        continue;
      }
      ++compared;
      EXPECT_EQ(it->second, flags) << name;
    }
    EXPECT_GT(compared, 0U);
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
