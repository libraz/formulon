// A defined name's body keeps the `PtgMemFunc` Excel stores around a
// reference operation at its root or in a reference-class slot.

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
// grbit (4), chKey (1), itab (4), then cch and the UTF-16 name, then cce and rgce.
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

/// The `rgce` of every `BrtName` in `package`, keyed by its ASCII name.
std::map<std::string, std::vector<std::uint8_t>> NameBodies(const std::vector<std::uint8_t>& package) {
  std::map<std::string, std::vector<std::uint8_t>> out;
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
    const std::size_t cce_at = kNameCchAt + 4U + 2U * static_cast<std::size_t>(cch);
    if (rec.payload.size < cce_at + 4U) {
      continue;
    }
    const std::uint32_t cce = U32At(rec.payload.data + cce_at);
    if (rec.payload.size < cce_at + 4U + cce) {
      continue;
    }
    std::string name;
    for (std::uint32_t i = 0; i < cch; ++i) {
      const std::uint8_t* unit = rec.payload.data + kNameCchAt + 4U + 2U * i;
      name.push_back(unit[1] == 0U && unit[0] < 0x80U ? static_cast<char>(unit[0]) : '?');
    }
    out[name] = std::vector<std::uint8_t>(rec.payload.data + cce_at + 4U, rec.payload.data + cce_at + 4U + cce);
  }
  return out;
}

struct WrappedName {
  const char* fixture;
  const char* name;
};

TEST(XlsbNameMemFunc, AWrappedNameBodySavesByteEqual) {
  // more_08 is a root range over INDEX, nest_11 the same range inside SUM's argument, N_isect and N_union a root
  // intersection and union.
  for (const WrappedName& c :
       {WrappedName{"xlsb_calc_exp_references", "more_08"}, WrappedName{"xlsb_calc_exp_nesting", "nest_11"},
        WrappedName{"xlsb_cm_marks_slots", "N_isect"}, WrappedName{"xlsb_cm_marks_slots", "N_union"},
        WrappedName{"xlsb_ptg_class", "N_isect"}}) {
    SCOPED_TRACE(std::string(c.fixture) + " " + c.name);
    const std::vector<std::uint8_t> source =
        ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + c.fixture + ".xlsb");
    auto loaded = read_xlsb(SpanOf(source));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    auto written = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message;
    const auto before = NameBodies(source);
    const auto after = NameBodies(written.value().bytes);
    const auto src = before.find(c.name);
    const auto out = after.find(c.name);
    ASSERT_NE(src, before.end());
    ASSERT_NE(out, after.end());
    ASSERT_FALSE(src->second.empty());
    EXPECT_EQ(src->second.front(), 0x29U);
    EXPECT_EQ(out->second, src->second);
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
