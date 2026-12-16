// Package parts are read by namespace, not by the prefixes their producer
// chose: a prefixed `pkg:Relationships` root loads and a foreign-namespace
// sibling is ignored, and every part rewritten into a prefixed default
// namespace (the theme into an unprefixed one) loads as its control does.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <map>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "miniz.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

void ReplaceAll(std::string& text, std::string_view from, std::string_view to) {
  for (std::size_t at = text.find(from); at != std::string::npos; at = text.find(from, at + to.size())) {
    text.replace(at, from.size(), to);
  }
}

/// Rewrites every `.rels` entry with a `pkg:` prefix and a leading foreign
/// `Relationship` that would redirect the office document if it were read.
std::vector<std::uint8_t> PrefixRels(const std::vector<std::uint8_t>& src) {
  mz_zip_archive reader{};
  EXPECT_NE(mz_zip_reader_init_mem(&reader, src.data(), src.size(), 0), MZ_FALSE);
  mz_zip_archive writer{};
  EXPECT_NE(mz_zip_writer_init_heap(&writer, 0, 4096), MZ_FALSE);
  const mz_uint count = mz_zip_reader_get_num_files(&reader);
  for (mz_uint i = 0; i < count; ++i) {
    char name[256] = {};
    mz_zip_reader_get_filename(&reader, i, name, sizeof(name));
    std::size_t size = 0;
    void* data = mz_zip_reader_extract_to_heap(&reader, i, &size, 0);
    EXPECT_NE(data, nullptr) << name;
    std::string bytes(static_cast<const char*>(data), size);
    mz_free(data);
    const std::string_view entry(name);
    if (entry.size() > 5U && entry.substr(entry.size() - 5U) == ".rels") {
      const std::string before = bytes;
      ReplaceAll(bytes, "<Relationships xmlns=", "<pkg:Relationships xmlns:pkg=");
      ReplaceAll(bytes, "</Relationships>", "</pkg:Relationships>");
      ReplaceAll(bytes, "<Relationship ", "<pkg:Relationship ");
      const std::size_t body = bytes.find("<pkg:Relationship ");
      EXPECT_NE(body, std::string::npos) << name;
      if (body != std::string::npos) {
        bytes.insert(body,
                     "<f:Relationship xmlns:f=\"urn:foreign\" Id=\"rIdForeign\" "
                     "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" "
                     "Target=\"missing/part.xml\"/>");
      }
      EXPECT_NE(bytes, before) << name;
    }
    EXPECT_NE(
        mz_zip_writer_add_mem(&writer, name, bytes.data(), bytes.size(), static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION)),
        MZ_FALSE);
  }
  mz_zip_reader_end(&reader);
  void* archive = nullptr;
  std::size_t archive_size = 0;
  EXPECT_NE(mz_zip_writer_finalize_heap_archive(&writer, &archive, &archive_size), MZ_FALSE);
  mz_zip_writer_end(&writer);
  std::vector<std::uint8_t> out(static_cast<const std::uint8_t*>(archive),
                                static_cast<const std::uint8_t*>(archive) + archive_size);
  mz_free(archive);
  return out;
}

Workbook Source() {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0U, 0U, Value::number(42.0));
  return wb;
}

void ExpectA1(const Workbook& wb) {
  ASSERT_EQ(wb.sheet_count(), 1U);
  const Cell* a1 = wb.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(a1, nullptr);
  ASSERT_TRUE(a1->cached_value.is_number());
  EXPECT_EQ(a1->cached_value.as_number(), 42.0);
}

TEST(PrefixedPackageRels, XlsxLoads) {
  auto saved = Source().save();
  ASSERT_TRUE(static_cast<bool>(saved));
  const std::vector<std::uint8_t> pkg = PrefixRels(saved.value());
  auto loaded = io::read_ooxml(test::span_of(pkg));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  ExpectA1(loaded.value().workbook);
}

TEST(PrefixedPackageRels, XlsbLoads) {
  auto saved = io::xlsb::write_xlsb(Source());
  ASSERT_TRUE(static_cast<bool>(saved));
  const std::vector<std::uint8_t> pkg = PrefixRels(saved.value());
  auto loaded = io::xlsb::read_xlsb(test::span_of(pkg));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  ExpectA1(loaded.value().workbook);
}

using Parts = std::map<std::string, std::string>;

Parts ReadParts(const std::vector<std::uint8_t>& pkg) {
  Parts parts;
  mz_zip_archive reader{};
  EXPECT_NE(mz_zip_reader_init_mem(&reader, pkg.data(), pkg.size(), 0), MZ_FALSE);
  const mz_uint count = mz_zip_reader_get_num_files(&reader);
  for (mz_uint i = 0; i < count; ++i) {
    char name[512] = {};
    mz_zip_reader_get_filename(&reader, i, name, sizeof(name));
    std::size_t size = 0;
    void* data = mz_zip_reader_extract_to_heap(&reader, i, &size, 0);
    parts[name] = std::string(static_cast<const char*>(data), size);
    mz_free(data);
  }
  mz_zip_reader_end(&reader);
  return parts;
}

std::vector<std::uint8_t> WriteParts(const Parts& parts) {
  mz_zip_archive writer{};
  EXPECT_NE(mz_zip_writer_init_heap(&writer, 0, 4096), MZ_FALSE);
  for (const auto& [name, bytes] : parts) {
    EXPECT_NE(mz_zip_writer_add_mem(&writer, name.c_str(), bytes.data(), bytes.size(),
                                    static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION)),
              MZ_FALSE);
  }
  void* archive = nullptr;
  std::size_t archive_size = 0;
  EXPECT_NE(mz_zip_writer_finalize_heap_archive(&writer, &archive, &archive_size), MZ_FALSE);
  mz_zip_writer_end(&writer);
  std::vector<std::uint8_t> out(static_cast<const std::uint8_t*>(archive),
                                static_cast<const std::uint8_t*>(archive) + archive_size);
  mz_free(archive);
  return out;
}

bool IsNameStart(char c) {
  return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c == '_';
}

bool IsNameChar(char c) {
  return IsNameStart(c) || (c >= '0' && c <= '9') || c == '.' || c == '-';
}

/// Every unprefixed element moves into a prefixed default namespace: `x:`, or
/// `p:` when `x` is taken. Empty when the part has no single default
/// declaration to move.
std::string PrefixDefault(const std::string& xml) {
  constexpr std::string_view kDefault = " xmlns=\"";
  const std::size_t decl = xml.find(kDefault);
  if (decl == std::string::npos || xml.find(kDefault, decl + 1U) != std::string::npos) {
    return {};
  }
  const std::string prefix = xml.find("xmlns:x=") == std::string::npos ? "x" : "p";
  std::string out;
  for (std::size_t i = 0; i < xml.size(); ++i) {
    out.push_back(xml[i]);
    if (xml[i] != '<') {
      continue;
    }
    std::size_t name = i + 1U;
    if (name < xml.size() && xml[name] == '/') {
      out.push_back('/');
      ++name;
    }
    std::size_t end = name;
    if (end < xml.size() && IsNameStart(xml[end])) {
      while (end < xml.size() && IsNameChar(xml[end])) {
        ++end;
      }
    }
    if (end > name && end < xml.size() &&
        (xml[end] == ' ' || xml[end] == '/' || xml[end] == '>' || xml[end] == '\n' || xml[end] == '\r' ||
         xml[end] == '\t')) {
      out.append(prefix).push_back(':');
    }
    i = name - 1U;
  }
  ReplaceAll(out, " xmlns=\"", " xmlns:" + prefix + "=\"");
  return out;
}

/// The theme's `a:` elements move into the default namespace.
std::string UnprefixDrawing(const std::string& xml) {
  if (xml.find(" xmlns=\"") != std::string::npos) {
    return {};
  }
  std::string out = xml;
  ReplaceAll(out, "<a:", "<");
  ReplaceAll(out, "</a:", "</");
  ReplaceAll(out, " xmlns:a=\"", " xmlns=\"");
  return out;
}

struct PrefixedCase {
  const char* id;
  const char* fixture;
  std::vector<std::string> parts;  ///< Empty: every `.xml` and `.rels` part.
};

std::vector<PrefixedCase> PrefixedCases() {
  const char* a = "pivot_rich_records/one_picture.xlsx";
  const char* b = "xlsb_parity/threads/base_src.xlsx";
  const char* c = "xlsb_parity/pivot/hide_values_row_src.xlsx";
  return {
      {"P1_content_types", a, {"[Content_Types].xml"}},
      {"P2_package_rels", a, {"_rels/.rels"}},
      {"P3_workbook_rels", a, {"xl/_rels/workbook.xml.rels"}},
      {"P4_workbook", a, {"xl/workbook.xml"}},
      {"P5_sheet", a, {"xl/worksheets/sheet1.xml"}},
      {"P6_styles", a, {"xl/styles.xml"}},
      {"P7_shared_strings", a, {"xl/sharedStrings.xml"}},
      {"P8_metadata", "rich_errors/e_spill.xlsx", {"xl/metadata.xml"}},
      {"P9_rich_value",
       "rich_errors/e_spill.xlsx",
       {"xl/richData/rdrichvalue.xml", "xl/richData/rdrichvaluestructure.xml"}},
      {"P10_rich_value_rel", a, {"xl/richData/richValueRel.xml"}},
      {"P11_table", "formula_ca_self_read/self_read_sum.xlsx", {"xl/tables/table1.xml"}},
      {"P12_comments", b, {"xl/comments1.xml"}},
      {"P13_threaded_comments", b, {"xl/threadedComments/threadedComment1.xml"}},
      {"P14_persons", b, {"xl/persons/person.xml"}},
      {"P15_pivot_cache_definition", c, {"xl/pivotCache/pivotCacheDefinition1.xml"}},
      {"P16_pivot_cache_records", c, {"xl/pivotCache/pivotCacheRecords1.xml"}},
      {"P17_pivot_table", c, {"xl/pivotTables/pivotTable1.xml"}},
      {"P18_external_link", "cf_dv_external_link/x14_cf_real_path_link.xlsx", {"xl/externalLinks/externalLink1.xml"}},
      {"P19_theme", a, {"xl/theme/theme1.xml"}},
      {"Call", a, {}},
  };
}

class PrefixedPart : public ::testing::TestWithParam<PrefixedCase> {};

/// Reads `pkg`, streaming every sheet at least `sax_threshold` bytes, and saves it to `*out`.
::testing::AssertionResult Cycle(const std::vector<std::uint8_t>& pkg, std::size_t sax_threshold,
                                 std::vector<std::uint8_t>* out) {
  auto loaded = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(pkg), sax_threshold);
  if (!loaded) {
    return ::testing::AssertionFailure() << "read failed: " << loaded.error().message;
  }
  auto saved = loaded.value().workbook.save();
  if (!saved) {
    return ::testing::AssertionFailure() << "save failed: " << saved.error().message;
  }
  *out = std::move(saved.value());
  return ::testing::AssertionSuccess();
}

/// The variant saves as the control does, part for part, whether its sheets
/// are read as a DOM or streamed. A rewritten part may differ only where both
/// loads carried it through verbatim.
TEST_P(PrefixedPart, LoadsAsItsControlDoes) {
  const PrefixedCase& c = GetParam();
  const std::vector<std::uint8_t> control =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + c.fixture);
  ASSERT_FALSE(control.empty());
  Parts parts = ReadParts(control);
  const Parts control_parts = parts;
  std::vector<std::string> rewritten;
  for (auto& [name, bytes] : parts) {
    const bool listed = c.parts.empty() ? (name.size() > 4U && (name.substr(name.size() - 4U) == ".xml" ||
                                                                name.substr(name.size() - 5U) == ".rels"))
                                        : std::find(c.parts.begin(), c.parts.end(), name) != c.parts.end();
    if (!listed) {
      continue;
    }
    const std::string variant = name == "xl/theme/theme1.xml" ? UnprefixDrawing(bytes) : PrefixDefault(bytes);
    if (c.parts.empty() && variant.empty()) {
      continue;
    }
    ASSERT_FALSE(variant.empty()) << name;
    bytes = variant;
    rewritten.push_back(name);
  }
  ASSERT_FALSE(rewritten.empty());
  const std::vector<std::uint8_t> variant_pkg = WriteParts(parts);
  for (const std::size_t threshold : {std::numeric_limits<std::size_t>::max(), std::size_t{0}}) {
    SCOPED_TRACE(threshold == 0U ? "streamed sheets" : "DOM sheets");
    std::vector<std::uint8_t> control_out;
    std::vector<std::uint8_t> variant_out;
    ASSERT_TRUE(Cycle(control, threshold, &control_out));
    ASSERT_TRUE(Cycle(variant_pkg, threshold, &variant_out));
    const Parts expected = ReadParts(control_out);
    const Parts actual = ReadParts(variant_out);
    for (const auto& [name, bytes] : expected) {
      const auto it = actual.find(name);
      ASSERT_NE(it, actual.end()) << name;
      if (it->second == bytes) {
        continue;
      }
      const bool verbatim = std::find(rewritten.begin(), rewritten.end(), name) != rewritten.end() &&
                            it->second == parts[name] && bytes == control_parts.at(name);
      EXPECT_TRUE(verbatim) << name;
    }
    EXPECT_EQ(actual.size(), expected.size());
  }
}

std::string PrefixedCaseName(const ::testing::TestParamInfo<PrefixedCase>& info) {
  return info.param.id;
}

INSTANTIATE_TEST_SUITE_P(Parts, PrefixedPart, ::testing::ValuesIn(PrefixedCases()), PrefixedCaseName);

}  // namespace
}  // namespace formulon
