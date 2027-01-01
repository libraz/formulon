//
// A save refuses a package its own reader would refuse: the per-entry size, compression ratio, entry count and
// cumulative size caps of `ZipReader` bound what `FinalizeArchive` hands back.

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml/zip_part_writer.h"
#include "io/zip_reader.h"
#include "utils/error.h"

namespace formulon {
namespace {

// Random-looking bytes deflate to about their own size, so only the size caps apply to them.
std::string Incompressible(std::size_t size) {
  std::string out(size, '\0');
  std::uint32_t state = 0x12345678U;
  for (char& c : out) {
    state = state * 1664525U + 1013904223U;
    c = static_cast<char>(state >> 24U);
  }
  return out;
}

Expected<std::vector<std::uint8_t>, Error> Save(const std::vector<std::string>& bodies,
                                                const io::PackageReadLimits& limits) {
  io::ZipWriterGuard writer;
  EXPECT_TRUE(writer.init());
  for (std::size_t i = 0; i < bodies.size(); ++i) {
    EXPECT_TRUE(static_cast<bool>(io::AddPart(writer.get(), "part" + std::to_string(i) + ".bin", bodies[i])));
  }
  return io::FinalizeArchive(writer, "context=limits_test", limits);
}

io::PackageReadLimits Small() {
  io::PackageReadLimits limits;
  limits.entry_bytes = 1000U;
  limits.total_bytes = 2500U;
  limits.parts = 4U;
  limits.ratio = 8U;
  return limits;
}

TEST(ZipPartWriterLimits, AtTheLimitsTheSaveSucceeds) {
  io::PackageReadLimits limits = Small();
  limits.total_bytes = 3000U;
  EXPECT_TRUE(static_cast<bool>(Save({Incompressible(1000U), Incompressible(1000U), Incompressible(1000U)}, limits)));
  EXPECT_TRUE(static_cast<bool>(Save({"", "", "", ""}, Small())));
}

TEST(ZipPartWriterLimits, AnEntryPastThePerEntrySizeRefusesTheSave) {
  const auto saved = Save({Incompressible(1001U)}, Small());
  ASSERT_FALSE(static_cast<bool>(saved));
  EXPECT_EQ(saved.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(saved.error().context(),
            "part=zip_entry_bytes requested=1001 limit=1000 entry=part0.bin context=limits_test");
}

TEST(ZipPartWriterLimits, EntriesPastTheCumulativeSizeRefuseTheSave) {
  const auto saved = Save({Incompressible(1000U), Incompressible(1000U), Incompressible(501U)}, Small());
  ASSERT_FALSE(static_cast<bool>(saved));
  EXPECT_EQ(saved.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(saved.error().context(),
            "part=zip_total_bytes requested=2501 limit=2500 entry=part2.bin context=limits_test");
}

TEST(ZipPartWriterLimits, MoreEntriesThanTheReaderAllowsRefuseTheSave) {
  const auto saved = Save({"", "", "", "", ""}, Small());
  ASSERT_FALSE(static_cast<bool>(saved));
  EXPECT_EQ(saved.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(saved.error().context(), "part=zip_parts requested=5 limit=4 context=limits_test");
}

TEST(ZipPartWriterLimits, AnEntryPastTheCompressionRatioRefusesTheSave) {
  const auto saved = Save({std::string(1000U, 'a')}, Small());
  ASSERT_FALSE(static_cast<bool>(saved));
  EXPECT_EQ(saved.error().code, FormulonErrorCode::kIoZipBomb);
  EXPECT_NE(saved.error().context().find(" limit=8 entry=part0.bin context=limits_test"), std::string::npos)
      << saved.error().context();
}

// With the reader's own caps, a highly compressible part is either refused at save or read back whole.
TEST(ZipPartWriterLimits, TheSaveAndTheReaderAgreeOnTheRatioCap) {
  const std::string zeros(4U * 1024U * 1024U, '\0');
  const auto saved = Save({zeros}, io::PackageReadLimits{});
  if (!saved) {
    EXPECT_EQ(saved.error().code, FormulonErrorCode::kIoZipBomb);
    return;
  }
  io::ZipReader reader;
  ASSERT_TRUE(static_cast<bool>(reader.open(io::ByteSpan{saved.value().data(), saved.value().size()})));
  const auto entry = reader.read_entry("part0.bin");
  ASSERT_TRUE(static_cast<bool>(entry)) << entry.error().message();
  EXPECT_EQ(entry.value().size(), zeros.size());
}

}  // namespace
}  // namespace formulon
