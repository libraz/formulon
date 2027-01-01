//
// Unit tests for the XLSB shared-string-table builder, emitter, and decoder.
// Emitted records are checked through the production `DecodeSharedStringsBin`
// path as well as the low-level record framing helpers.

#include "io/xlsb/sst_writer.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <deque>
#include <filesystem>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/rich_str.h"
#include "io/xlsb/run_fonts.h"
#include "io/xlsb/sst_reader.h"
#include "io/zip_reader.h"
#include "phonetic.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/text_ops.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

const std::vector<PhoneticRun> kNoPhonetic;
constexpr PhoneticProperties kDefaultProps{};

ByteSpan SpanOf(const std::vector<std::uint8_t>& v) {
  return ByteSpan{v.data(), v.size()};
}

/// One `BrtSSTItem` decoded far enough to see the phonetic tail.
struct DecodedSstItem {
  std::string text;
  std::vector<PhoneticRun> phonetic;
  PhoneticProperties phonetic_props;
};

// Uses the same decoder as `read_xlsb`, retaining owned text for the
// non-owning views returned by `DecodeSharedStringsBin`.
std::vector<DecodedSstItem> DecodeSstItems(const std::vector<std::uint8_t>& body) {
  std::deque<std::string> text_storage;
  auto table = DecodeSharedStringsBin(body, {}, text_storage);
  if (!table) {
    ADD_FAILURE() << "DecodeSharedStringsBin failed: " << table.error().message();
    return {};
  }

  SharedStringTable& sst = table.value();
  std::vector<DecodedSstItem> out;
  out.reserve(sst.entries.size());
  for (std::size_t i = 0; i < sst.entries.size(); ++i) {
    out.push_back(DecodedSstItem{std::string(sst.entries[i]), std::move(sst.phonetic_for_entries[i]),
                                 sst.phonetic_props_for_entries[i]});
  }
  return out;
}

std::vector<std::string> DecodeSstStream(const std::vector<std::uint8_t>& body) {
  const std::vector<DecodedSstItem> items = DecodeSstItems(body);
  std::vector<std::string> out;
  out.reserve(items.size());
  for (const DecodedSstItem& item : items) {
    out.push_back(item.text);
  }
  return out;
}

void AppendPhoneticSliceCase(std::vector<std::uint8_t>& body, std::string_view kana, std::uint16_t start,
                             std::uint16_t next_start) {
  std::vector<std::uint8_t> payload;
  emit_u8(payload, 0x02U);
  emit_xlwidestring(payload, "surface");
  emit_xlwidestring(payload, kana);
  emit_u32(payload, 2U);
  emit_u16(payload, start);
  emit_u16(payload, 0U);
  emit_u16(payload, 1U);
  emit_u16(payload, next_start);
  emit_u16(payload, 1U);
  emit_u16(payload, 1U);
  emit_u16(payload, 0U);
  emit_u16(payload, 0x0030U);
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSSTItem), payload);
}

std::vector<std::uint8_t> BuildSstItemWithRichRuns(std::uint8_t flags, std::uint32_t run_count, std::size_t run_bytes,
                                                   bool include_phonetic_tail = false) {
  std::vector<std::uint8_t> payload;
  emit_u8(payload, flags);
  emit_xlwidestring(payload, "A");
  if ((flags & 0x01U) != 0U) {
    emit_u32(payload, run_count);
    payload.insert(payload.end(), run_bytes, 0U);
  }
  if (include_phonetic_tail && (flags & 0x02U) != 0U) {
    emit_xlwidestring(payload, "");
    emit_u32(payload, 0U);
  }

  std::vector<std::uint8_t> body;
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSSTItem), payload);
  return body;
}

Expected<std::vector<std::string>, Error> DecodeSharedStringRecords(const std::vector<std::uint8_t>& body) {
  std::deque<std::string> text_storage;
  auto table = DecodeSharedStringsBin(body, {}, text_storage);
  if (!table) {
    return std::move(table.error());
  }
  std::vector<std::string> decoded;
  decoded.reserve(table.value().entries.size());
  for (const std::string_view entry : table.value().entries) {
    decoded.emplace_back(entry);
  }
  return decoded;
}

TEST(XlsbSstWriter, EmptyTableEmitsBeginEndFraming) {
  SharedStrings sst;
  EXPECT_TRUE(sst.empty());
  EXPECT_EQ(sst.entries().size(), 0U);
  auto body_or = emit_sst(sst, RunFonts({}, {}));
  ASSERT_TRUE(static_cast<bool>(body_or));

  // Just begin + end records, no items.
  const std::vector<std::string> items = DecodeSstStream(body_or.value());
  EXPECT_TRUE(items.empty());
}

TEST(XlsbSstWriter, InternsIdenticalStringsToSameIndex) {
  SharedStrings sst;
  EXPECT_EQ(sst.intern("apple", kNoPhonetic, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.intern("banana", kNoPhonetic, kDefaultProps, false), 1U);
  EXPECT_EQ(sst.intern("apple", kNoPhonetic, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.intern("cherry", kNoPhonetic, kDefaultProps, false), 2U);
  EXPECT_EQ(sst.intern("banana", kNoPhonetic, kDefaultProps, false), 1U);
  EXPECT_EQ(sst.entries().size(), 3U);

  ASSERT_EQ(sst.entries().size(), 3U);
  EXPECT_EQ(sst.entries()[0].text, "apple");
  EXPECT_EQ(sst.entries()[1].text, "banana");
  EXPECT_EQ(sst.entries()[2].text, "cherry");
}

TEST(XlsbSstWriter, EmittedStreamRoundTripsThroughReader) {
  SharedStrings sst;
  sst.intern("alpha", kNoPhonetic, kDefaultProps, false);
  sst.intern("beta", kNoPhonetic, kDefaultProps, false);
  sst.intern("alpha", kNoPhonetic, kDefaultProps, false);
  sst.intern("gamma", kNoPhonetic, kDefaultProps, false);

  auto body_or = emit_sst(sst, RunFonts({}, {}));
  ASSERT_TRUE(static_cast<bool>(body_or));
  const std::vector<std::string> items = DecodeSstStream(body_or.value());
  ASSERT_EQ(items.size(), 3U);
  EXPECT_EQ(items[0], "alpha");
  EXPECT_EQ(items[1], "beta");
  EXPECT_EQ(items[2], "gamma");
}

TEST(XlsbSstWriter, InternHandlesBmpAndSurrogatePairStrings) {
  SharedStrings sst;
  // BMP only ("日本") and a string that triggers surrogate pairs ("🌟ok")
  // to exercise the writer's UTF-16 expansion.
  EXPECT_EQ(sst.intern("\xE6\x97\xA5\xE6\x9C\xAC", kNoPhonetic, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.intern("\xF0\x9F\x8C\x9F"
                       "ok",
                       kNoPhonetic, kDefaultProps, false),
            1U);

  auto body_or = emit_sst(sst, RunFonts({}, {}));
  ASSERT_TRUE(static_cast<bool>(body_or));
  const std::vector<std::string> items = DecodeSstStream(body_or.value());
  ASSERT_EQ(items.size(), 2U);
  EXPECT_EQ(items[0], "\xE6\x97\xA5\xE6\x9C\xAC");
  EXPECT_EQ(items[1],
            "\xF0\x9F\x8C\x9F"
            "ok");
}

TEST(XlsbSstWriter, PhoneticGuideKeepsItsSpansAndSplitsTheInternKey) {
  SharedStrings sst;
  const std::vector<PhoneticRun> tokyo{{0U, 2U, "トウキョウ"}, {2U, 3U, "ト"}};
  const std::vector<PhoneticRun> other{{0U, 3U, "ヒガシキョウト"}};
  // Same surface text, different readings: the guide is part of the entry,
  // so merging them would move one cell's furigana onto the other.
  EXPECT_EQ(sst.intern("東京都", tokyo, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.intern("東京都", other, kDefaultProps, false), 1U);
  EXPECT_EQ(sst.intern("東京都", tokyo, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.intern("東京都", kNoPhonetic, kDefaultProps, false), 2U);
  EXPECT_EQ(sst.entries().size(), 3U);

  auto body_or = emit_sst(sst, RunFonts({}, {}));
  ASSERT_TRUE(static_cast<bool>(body_or));
  const std::vector<DecodedSstItem> items = DecodeSstItems(body_or.value());
  ASSERT_EQ(items.size(), 3U);
  EXPECT_EQ(items[0].text, "東京都");
  ASSERT_EQ(items[0].phonetic.size(), 2U);
  EXPECT_EQ(items[0].phonetic[0].sb, 0U);
  EXPECT_EQ(items[0].phonetic[0].eb, 2U);
  EXPECT_EQ(items[0].phonetic[0].text, "トウキョウ");
  EXPECT_EQ(items[0].phonetic[1].sb, 2U);
  EXPECT_EQ(items[0].phonetic[1].eb, 3U);
  EXPECT_EQ(items[0].phonetic[1].text, "ト");
  EXPECT_EQ(items[0].phonetic_props.font_id, 0U);
  EXPECT_EQ(items[0].phonetic_props.type, 0U);
  EXPECT_EQ(items[0].phonetic_props.alignment, 0U);
  ASSERT_EQ(items[1].phonetic.size(), 1U);
  EXPECT_EQ(items[1].phonetic[0].text, "ヒガシキョウト");
  EXPECT_TRUE(items[2].phonetic.empty());
}

TEST(XlsbSstWriter, PhoneticSlicesMatchUtf16SubstringForEveryBoundaryPair) {
  const std::string kana = "A🌟BC";
  const std::vector<std::uint16_t> boundaries{0U, 1U, 2U, 3U, 4U, 5U, 6U, UINT16_MAX};
  std::vector<std::uint8_t> body;
  std::vector<std::pair<std::uint16_t, std::uint16_t>> cases;
  cases.reserve(boundaries.size() * boundaries.size());
  for (const std::uint16_t start : boundaries) {
    for (const std::uint16_t next_start : boundaries) {
      AppendPhoneticSliceCase(body, kana, start, next_start);
      cases.emplace_back(start, next_start);
    }
  }

  const std::vector<DecodedSstItem> decoded = DecodeSstItems(body);
  ASSERT_EQ(decoded.size(), cases.size());
  for (std::size_t i = 0; i < cases.size(); ++i) {
    const auto [start, next_start] = cases[i];
    const std::uint32_t length = next_start > start ? next_start - start : 0U;
    ASSERT_EQ(decoded[i].phonetic.size(), 2U);
    EXPECT_EQ(decoded[i].phonetic[0].text, utf16_substring(kana, start, length))
        << "case " << start << " -> " << next_start;
    if (next_start <= start) {
      // Equal and backwards ranges are empty, including at the surrogate midpoint.
      EXPECT_EQ(decoded[i].phonetic[0].text, "") << "case " << start << " -> " << next_start;
    }
    if (start == 1U && next_start == 2U) {
      // A positive range ending inside 🌟 rounds up and includes the codepoint.
      EXPECT_EQ(decoded[i].phonetic[0].text, "🌟");
    }
  }
}

TEST(XlsbSstWriter, RichRunValidationAcceptsAllFlagsWithExactRunBytes) {
  for (std::uint8_t flags = 0U; flags < 4U; ++flags) {
    const std::size_t run_bytes = (flags & 0x01U) != 0U ? 4U : 0U;
    const std::vector<std::uint8_t> body = BuildSstItemWithRichRuns(flags, 1U, run_bytes, true);
    const auto decoded = DecodeSharedStringRecords(body);
    ASSERT_TRUE(static_cast<bool>(decoded)) << "flags=" << static_cast<unsigned int>(flags);
    ASSERT_EQ(decoded.value().size(), 1U);
    EXPECT_EQ(decoded.value()[0], "A");
  }
}

TEST(XlsbSstWriter, RichRunTruncationIsRejectedWithOrWithoutPhoneticTail) {
  const std::array<std::uint8_t, 2> flag_cases{{0x01U, 0x03U}};
  for (const std::uint8_t flags : flag_cases) {
    for (std::size_t remaining = 0U; remaining < 4U; ++remaining) {
      const std::vector<std::uint8_t> body = BuildSstItemWithRichRuns(flags, 1U, remaining);
      const auto decoded = DecodeSharedStringRecords(body);
      ASSERT_FALSE(static_cast<bool>(decoded))
          << "flags=" << static_cast<unsigned int>(flags) << " remaining=" << remaining;
      EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
      EXPECT_NE(decoded.error().message().find("rich-text run array truncated"), std::string::npos);
    }
  }

  const std::vector<std::uint8_t> huge_count = BuildSstItemWithRichRuns(0x01U, UINT32_MAX, 0U);
  const auto decoded = DecodeSharedStringRecords(huge_count);
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
}

TEST(XlsbSstWriter, RichRunCannotReadBytesFromFollowingRecord) {
  std::vector<std::uint8_t> body = BuildSstItemWithRichRuns(0x01U, 1U, 0U);
  const std::vector<std::uint8_t> following = BuildSstItemWithRichRuns(0x00U, 0U, 0U);
  body.insert(body.end(), following.begin(), following.end());

  const auto decoded = DecodeSharedStringRecords(body);
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
}

TEST(XlsbSstWriter, BeginRecordCarriesCountFields) {
  SharedStrings sst;
  sst.intern("a", kNoPhonetic, kDefaultProps, false);
  sst.intern("b", kNoPhonetic, kDefaultProps, false);
  auto body_or = emit_sst(sst, RunFonts({}, {}));
  ASSERT_TRUE(static_cast<bool>(body_or));
  const std::vector<std::uint8_t>& body = body_or.value();

  ByteSpan cursor = SpanOf(body);
  auto rec = read_record(cursor);
  ASSERT_TRUE(static_cast<bool>(rec));
  EXPECT_EQ(rec.value().type, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginSst));
  ByteSpan p = rec.value().payload;
  auto total = read_u32(p);
  auto unique = read_u32(p);
  ASSERT_TRUE(static_cast<bool>(total));
  ASSERT_TRUE(static_cast<bool>(unique));
  EXPECT_EQ(total.value(), 2U);
  EXPECT_EQ(unique.value(), 2U);
}

TEST(XlsbSstWriter, BeginRecordSeparatesRepeatedReferencesFromUniqueEntries) {
  SharedStrings sst;
  EXPECT_EQ(sst.intern("same", kNoPhonetic, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.intern("other", kNoPhonetic, kDefaultProps, false), 1U);
  EXPECT_EQ(sst.intern("same", kNoPhonetic, kDefaultProps, false), 0U);
  EXPECT_EQ(sst.total_count(), 3U);
  EXPECT_EQ(sst.entries().size(), 2U);

  auto body_or = emit_sst(sst, RunFonts({}, {}));
  ASSERT_TRUE(static_cast<bool>(body_or));
  ByteSpan cursor = SpanOf(body_or.value());
  auto rec = read_record(cursor);
  ASSERT_TRUE(static_cast<bool>(rec));
  ASSERT_EQ(rec.value().type, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginSst));
  ByteSpan payload = rec.value().payload;
  auto total = read_u32(payload);
  auto unique = read_u32(payload);
  ASSERT_TRUE(static_cast<bool>(total));
  ASSERT_TRUE(static_cast<bool>(unique));
  EXPECT_EQ(total.value(), 3U);
  EXPECT_EQ(unique.value(), 2U);
  EXPECT_EQ(DecodeSstStream(body_or.value()), (std::vector<std::string>{"same", "other"}));
}

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

/// Whether a `RichStr` carries a phonetic tail with no `PhRun`s: Excel's form for a whole-string reading and for
/// properties without a reading.
bool PhoneticRunsElided(ByteSpan payload) {
  auto flags = read_u8(payload);
  if (!flags || (flags.value() & kRichStrPhonetic) == 0U || !read_xlwidestring(payload)) {
    return false;
  }
  if ((flags.value() & kRichStrRichRuns) != 0U) {
    auto runs = read_u32(payload);
    if (!runs || payload.size < runs.value() * 4ULL) {
      return false;
    }
    payload.data += runs.value() * 4ULL;
    payload.size -= runs.value() * 4ULL;
  }
  auto kana = read_xlwidestring(payload);
  auto count = read_u32(payload);
  return kana && count && count.value() == 0U;
}

// The closing phonetic flags word of a `RichStr` whose phonetic flag is set: the tail ends the item.
std::uint16_t PhoneticFlagsWord(ByteSpan payload) {
  return static_cast<std::uint16_t>(payload.data[payload.size - 2U] | (payload.data[payload.size - 1U] << 8U));
}

// Every `BrtSSTItem` in the fixtures decodes and re-encodes to its own bytes, a whole-string reading written with
// no runs among them. Bits 4-5 of the phonetic flags word are not modelled, so an item stored with them clear is
// counted apart.
TEST(XlsbRichStr, EverySharedStringInTheFixturesReEncodesByteIdentical) {
  std::size_t items = 0;
  std::size_t with_phonetic = 0;
  std::size_t elided = 0;
  std::size_t unmodelled_flags = 0;
  for (const auto& entry : std::filesystem::recursive_directory_iterator(FORMULON_FIXTURES_DIR)) {
    if (!entry.is_regular_file() || entry.path().extension() != ".xlsb") {
      continue;
    }
    std::vector<std::uint8_t> package;
    if (FILE* f = std::fopen(entry.path().string().c_str(), "rb"); f != nullptr) {
      std::uint8_t buf[65536];
      std::size_t n = 0;
      while ((n = std::fread(buf, 1, sizeof(buf), f)) > 0U) {
        package.insert(package.end(), buf, buf + n);
      }
      std::fclose(f);
    }
    ZipReader zip;
    if (!zip.open(SpanOf(package))) {
      continue;
    }
    auto sst = zip.read_entry("xl/sharedStrings.bin");
    if (!sst) {
      continue;
    }
    ByteSpan cursor = SpanOf(sst.value());
    while (cursor.size > 0U) {
      auto rec = read_record(cursor);
      ASSERT_TRUE(static_cast<bool>(rec)) << entry.path();
      if (rec.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtSSTItem)) {
        continue;
      }
      const ByteSpan payload = rec.value().payload;
      ByteSpan item_cursor = payload;
      auto item = read_rich_str(item_cursor);
      ASSERT_TRUE(static_cast<bool>(item)) << entry.path();
      if (item.value().phonetic_present && (PhoneticFlagsWord(payload) & 0x30U) != 0x30U) {
        ++unmodelled_flags;
        continue;
      }
      std::vector<std::uint8_t> out;
      emit_rich_str(out, item.value().text, item.value().runs, item.value().phonetic, item.value().phonetic_props,
                    item.value().phonetic_present);
      EXPECT_EQ(out, std::vector<std::uint8_t>(payload.data, payload.data + payload.size)) << entry.path();
      ++items;
      with_phonetic += item.value().phonetic.empty() ? 0U : 1U;
      elided += PhoneticRunsElided(payload) && !item.value().phonetic.empty() ? 1U : 0U;
    }
  }
  EXPECT_GT(items, 1000U);
  EXPECT_GT(with_phonetic, 0U);
  EXPECT_GT(elided, 0U);
  EXPECT_GT(unmodelled_flags, 0U);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
