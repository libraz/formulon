// Stable C ABI (`src/c_api/formulon_c.h`) end-to-end tests.
//
// The test driver is C++ for gtest convenience but everything it
// touches across the boundary is the pure-C surface declared in
// `formulon_c.h`.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <fstream>
#include <iterator>
#include <limits>
#include <string>
#include <string_view>
#include <thread>
#include <utility>
#include <vector>

#include "c_api/parts/common.h"
#include "formulon_c_out_index.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "io/format_detect.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace {

void MarkZipEntriesEncrypted(std::vector<std::uint8_t>& bytes) {
  for (std::size_t i = 0; i + 8U <= bytes.size(); ++i) {
    const bool local = bytes[i] == 'P' && bytes[i + 1U] == 'K' && bytes[i + 2U] == 3U && bytes[i + 3U] == 4U;
    const bool central = bytes[i] == 'P' && bytes[i + 1U] == 'K' && bytes[i + 2U] == 1U && bytes[i + 3U] == 2U;
    if (local || central) {
      const std::size_t flag_offset = i + (local ? 6U : 8U);
      bytes[flag_offset] = static_cast<std::uint8_t>(bytes[flag_offset] | 0x01U);
    }
  }
}

std::vector<std::uint8_t> AppendEmptyZipEntry(const std::vector<std::uint8_t>& bytes, std::string_view name) {
  const std::uint8_t signature[] = {0x50, 0x4b, 0x05, 0x06};
  const auto eocd_it = std::find_end(bytes.begin(), bytes.end(), std::begin(signature), std::end(signature));
  EXPECT_NE(eocd_it, bytes.end());
  if (eocd_it == bytes.end()) {
    return {};
  }
  const std::size_t eocd = static_cast<std::size_t>(eocd_it - bytes.begin());
  const auto read16 = [&](std::size_t offset) {
    return static_cast<std::uint16_t>(bytes[offset] | (static_cast<std::uint16_t>(bytes[offset + 1U]) << 8U));
  };
  const auto read32 = [&](std::size_t offset) {
    return static_cast<std::uint32_t>(bytes[offset] | (static_cast<std::uint32_t>(bytes[offset + 1U]) << 8U) |
                                      (static_cast<std::uint32_t>(bytes[offset + 2U]) << 16U) |
                                      (static_cast<std::uint32_t>(bytes[offset + 3U]) << 24U));
  };
  const std::uint16_t count = read16(eocd + 10U);
  const std::uint32_t central_size = read32(eocd + 12U);
  const std::uint32_t central_offset = read32(eocd + 16U);
  const auto put16 = [](std::vector<std::uint8_t>& out, std::uint16_t value) {
    out.push_back(static_cast<std::uint8_t>(value));
    out.push_back(static_cast<std::uint8_t>(value >> 8U));
  };
  const auto put32 = [](std::vector<std::uint8_t>& out, std::uint32_t value) {
    out.push_back(static_cast<std::uint8_t>(value));
    out.push_back(static_cast<std::uint8_t>(value >> 8U));
    out.push_back(static_cast<std::uint8_t>(value >> 16U));
    out.push_back(static_cast<std::uint8_t>(value >> 24U));
  };
  const std::string encoded_name(name);
  std::vector<std::uint8_t> local;
  put32(local, 0x04034b50U);
  put16(local, 20);
  put16(local, 0);
  put16(local, 0);
  put16(local, 0);
  put16(local, 0);
  put32(local, 0);
  put32(local, 0);
  put32(local, 0);
  put16(local, static_cast<std::uint16_t>(encoded_name.size()));
  put16(local, 0);
  local.insert(local.end(), encoded_name.begin(), encoded_name.end());
  std::vector<std::uint8_t> central;
  put32(central, 0x02014b50U);
  put16(central, 20);
  put16(central, 20);
  put16(central, 0);
  put16(central, 0);
  put16(central, 0);
  put16(central, 0);
  put32(central, 0);
  put32(central, 0);
  put32(central, 0);
  put16(central, static_cast<std::uint16_t>(encoded_name.size()));
  put16(central, 0);
  put16(central, 0);
  put16(central, 0);
  put16(central, 0);
  put32(central, 0);
  put32(central, central_offset);
  central.insert(central.end(), encoded_name.begin(), encoded_name.end());
  std::vector<std::uint8_t> out;
  out.insert(out.end(), bytes.begin(), bytes.begin() + central_offset);
  out.insert(out.end(), local.begin(), local.end());
  out.insert(out.end(), bytes.begin() + central_offset, bytes.begin() + central_offset + central_size);
  out.insert(out.end(), central.begin(), central.end());
  put32(out, 0x06054b50U);
  put16(out, 0);
  put16(out, 0);
  put16(out, count + 1U);
  put16(out, count + 1U);
  put32(out, central_size + static_cast<std::uint32_t>(central.size()));
  put32(out, central_offset + static_cast<std::uint32_t>(local.size()));
  put16(out, 0);
  return out;
}

}  // namespace

TEST(FormulonCApi, LoadMapsCorruptAndEncryptedContainersToIoErrors) {
  fm_workbook_t* loaded = reinterpret_cast<fm_workbook_t*>(0x1);
  const std::vector<std::uint8_t> garbage = {0x01U, 0x02U, 0x03U, 0x04U};
  EXPECT_EQ(fm_workbook_load(garbage.data(), garbage.size(), nullptr, &loaded),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIoZipCorrupt));
  EXPECT_EQ(loaded, nullptr);

  loaded = reinterpret_cast<fm_workbook_t*>(0x1);
  const std::vector<std::uint8_t> cdfv2 = {0xD0U, 0xCFU, 0x11U, 0xE0U, 0xA1U, 0xB1U, 0x1AU, 0xE1U};
  EXPECT_EQ(fm_workbook_load(cdfv2.data(), cdfv2.size(), nullptr, &loaded),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIoZipEncrypted));
  EXPECT_EQ(loaded, nullptr);

  formulon::Workbook source = formulon::Workbook::create();
  auto saved = source.save();
  ASSERT_TRUE(static_cast<bool>(saved));
  std::vector<std::uint8_t> encrypted = saved.value();
  MarkZipEntriesEncrypted(encrypted);
  loaded = reinterpret_cast<fm_workbook_t*>(0x1);
  EXPECT_EQ(fm_workbook_load(encrypted.data(), encrypted.size(), nullptr, &loaded),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIoZipEncrypted));
  EXPECT_EQ(loaded, nullptr);
}
TEST(FormulonCApi, SaveLoadRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Second", append_position(wb.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=A1+1"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard buf;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &buf.data, &buf.len), 0);
  ASSERT_NE(buf.data, nullptr);
  EXPECT_GT(buf.len, 0U);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(buf.data, buf.len, nullptr, &loaded.handle), 0);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, loaded.handle), 2U);

  const char* sheet0 = nullptr;
  ASSERT_EQ(fm_workbook_get_sheet_name(loaded.handle, 0, &sheet0), 0);
  EXPECT_STREQ(sheet0, "Sheet1");

  // The literal A1=7 must round-trip; the formula B1=A1+1 may need a
  // recalc on the loaded workbook to populate its cached value.
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t a1{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 0, &a1), 0);
  EXPECT_EQ(a1.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(a1.u.number, 7.0);
}
// A save commits what it changes in the workbook before writing, so a second
// save of the same workbook writes the first one's bytes.
TEST(FormulonCApi, SecondSaveWritesTheFirstSavesBytes) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=A1+1"), 0);
  for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format);
    BufferGuard first;
    BufferGuard second;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &first.data, &first.len), 0);
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &second.data, &second.len), 0);
    ASSERT_EQ(first.len, second.len);
    EXPECT_EQ(std::memcmp(first.data, second.data, first.len), 0);
  }
}

// The writer compacts and renumbers xfs only in the saved file; the in-memory
// table keeps its numbering, so an xf index held across a save names the same
// format after it.
TEST(FormulonCApi, SaveKeepsTheInMemoryXfNumbering) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t unused{};
  unused.num_fmt_id = 14U;
  unused.apply_number_format = FM_TRISTATE_TRUE;
  std::uint32_t unused_index = 0U;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &unused, &unused_index), 0);
  fm_cell_xf_t used{};
  used.num_fmt_id = 10U;
  used.apply_number_format = FM_TRISTATE_TRUE;
  std::uint32_t used_index = 0U;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &used, &used_index), 0);
  ASSERT_GT(used_index, unused_index);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 0.5), 0);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, used_index), 0);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 1, 0, used_index), 0);

  std::size_t count = 0U;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &count), 0);
  std::vector<fm_cell_xf_t> before(count);
  for (std::size_t i = 0U; i < count; ++i) {
    ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, static_cast<std::uint32_t>(i), &before[i]), 0);
  }
  for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format);
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0);
    std::size_t after_count = 0U;
    ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &after_count), 0);
    ASSERT_EQ(after_count, count);
    for (std::size_t i = 0U; i < count; ++i) {
      SCOPED_TRACE(i);
      fm_cell_xf_t after{};
      ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, static_cast<std::uint32_t>(i), &after), 0);
      EXPECT_EQ(std::memcmp(&after, &before[i], sizeof after), 0);
    }
    std::int32_t present = 0;
    std::uint32_t xf = 0U;
    ASSERT_EQ(fm_sheet_get_cell_xf_index(wb.handle, 0, 0, 0, &present, &xf), 0);
    EXPECT_EQ(present, 1);
    EXPECT_EQ(xf, used_index);
  }
}

TEST(FormulonCApi, SaveExXlsxMatchesSave) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 7.0), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard xlsx_buf;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &xlsx_buf.data, &xlsx_buf.len), 0);
  ASSERT_NE(xlsx_buf.data, nullptr);
  EXPECT_GT(xlsx_buf.len, 0U);

  // `FM_WORKBOOK_FORMAT_XLSX` must produce an OOXML container, so the
  // C ABI's own format sniff (used by `fm_workbook_load`) reports it as
  // such rather than xlsb.
  formulon::io::ByteSpan xlsx_span{xlsx_buf.data, xlsx_buf.len};
  EXPECT_EQ(formulon::io::detect_workbook_format(xlsx_span), formulon::WorkbookFormat::Ooxml);
}
TEST(FormulonCApi, SaveExXlsbProducesLoadableXlsbContainer) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 42.0), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard xlsb_buf;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &xlsb_buf.data, &xlsb_buf.len), 0);
  ASSERT_NE(xlsb_buf.data, nullptr);
  EXPECT_GT(xlsb_buf.len, 0U);

  // The bytes must be a real MS-XLSB package (declares `xl/workbook.bin`,
  // not `xl/workbook.xml`), and must load back through the byte-only
  // C ABI, which auto-detects the container from its contents.
  formulon::io::ByteSpan xlsb_span{xlsb_buf.data, xlsb_buf.len};
  EXPECT_EQ(formulon::io::detect_workbook_format(xlsb_span), formulon::WorkbookFormat::Xlsb);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(xlsb_buf.data, xlsb_buf.len, nullptr, &loaded.handle), 0);
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 42.0);
}
TEST(FormulonCApi, SaveWithDiagnosticsReportsTheXlsbCountersAndLeavesTheXlsxOnesZero) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=T[C]"), 0);

  auto& sheet = wb.handle->workbook().sheet(0);
  formulon::Hyperlink hyperlink;
  hyperlink.target = "https://example.com";
  sheet.mutable_hyperlinks().push_back(std::move(hyperlink));
  sheet.mutable_validations().push_back(formulon::DataValidation{});
  sheet.set_auto_filter(formulon::io::auto_filter_from_xml(
      "<autoFilter ref=\"A1:B2\"><filterColumn colId=\"0\"><top10 val=\"5\"/></filterColumn></autoFilter>"));

  // The OOXML writer represents all of the above, so a clean XLSX save
  // reports nothing lost -- including on the two fields both writers own.
  BufferGuard xlsx_buf;
  fm_save_diagnostics_info_t xlsx{sizeof(fm_save_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
  ASSERT_EQ(fm_workbook_save_with_diagnostics(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &xlsx_buf.data, &xlsx_buf.len, &xlsx),
            0);
  EXPECT_EQ(xlsx.downgraded_formula_count, 0U);
  EXPECT_EQ(xlsx.deferred_feature_count, 0U);
  EXPECT_EQ(xlsx.dropped_part_count, 0U);
  EXPECT_EQ(xlsx.dropped_relationship_count, 0U);
  EXPECT_EQ(xlsx.renumbered_part_count, 0U);

  BufferGuard xlsb_buf;
  fm_save_diagnostics_info_t xlsb = FM_STRUCT_INIT(fm_save_diagnostics_info_t);
  ASSERT_EQ(fm_workbook_save_with_diagnostics(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &xlsb_buf.data, &xlsb_buf.len, &xlsb),
            0);
  EXPECT_EQ(xlsb.downgraded_formula_count, 1U);
  // A top-ten criterion without its computed threshold stays unwritten.
  // Hyperlinks and validations are written from the model and are therefore
  // not counted here.
  EXPECT_EQ(xlsb.deferred_feature_count, 1U);
  // `renumbered_part_count` has no XLSB source: the binary writer never
  // reassigns a part id.
  EXPECT_EQ(xlsb.renumbered_part_count, 0U);
}
TEST(FormulonCApi, SaveWithDiagnosticsCarriesTheOoxmlWriterCountersAcrossTheAbi) {
  // The OOXML writer's own counters are unit-tested at the io layer; this
  // pins that they survive the projection onto `fm_save_diagnostics_info_t`
  // instead of arriving as zero.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);

  // A preserved copy of a part the writer always generates loses the
  // collision and is dropped; a relationship to it is dropped with it rather
  // than left dangling.
  formulon::PassthroughPart stale;
  stale.path = "xl/styles.xml";
  stale.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
  stale.bytes = {'<', '/', '>'};
  wb.handle->workbook().set_passthrough_parts({std::move(stale)});
  formulon::UnknownRelationship orphan;
  orphan.id = "rId9";
  orphan.type = "http://schemas.example.com/orphan";
  orphan.target = "xl/styles.xml";
  wb.handle->workbook().set_unknown_workbook_rels({std::move(orphan)});

  BufferGuard buf;
  fm_save_diagnostics_info_t d{sizeof(fm_save_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
  ASSERT_EQ(fm_workbook_save_with_diagnostics(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &buf.data, &buf.len, &d), 0);
  EXPECT_GT(buf.len, 0U);
  EXPECT_EQ(d.dropped_part_count, 1U);
  EXPECT_EQ(d.dropped_relationship_count, 1U);
  EXPECT_EQ(d.downgraded_formula_count, 0U);
  EXPECT_EQ(d.deferred_feature_count, 0U);
  EXPECT_EQ(d.renumbered_part_count, 0U);
}
TEST(FormulonCApi, ReadDiagnosticsAreZeroForCleanRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 42.0), 0);

  for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    BufferGuard bytes;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &bytes.data, &bytes.len), 0);
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(bytes.data, bytes.len, nullptr, &loaded.handle), 0);

    fm_read_diagnostics_info_t d{sizeof(fm_read_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
    ASSERT_EQ(fm_workbook_get_diagnostics(loaded.handle, &d), 0);
    EXPECT_EQ(d.undecoded_formula_count, 0U) << "format=" << format;
    EXPECT_EQ(d.undecoded_defined_name_count, 0U) << "format=" << format;
    EXPECT_EQ(d.undecoded_part_count, 0U) << "format=" << format;
    EXPECT_EQ(d.skipped_feature_count, 0U) << "format=" << format;
    EXPECT_EQ(d.unknown_content_type_count, 0U) << "format=" << format;
  }
}
TEST(FormulonCApi, DiagnosticsEntryPointsInitializeOutputsOnFailure) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // A workbook that was never loaded reports every counter as zero rather
  // than leaving the caller's struct untouched.
  fm_read_diagnostics_info_t read{sizeof(fm_read_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
  ASSERT_EQ(fm_workbook_get_diagnostics(wb.handle, &read), 0);
  EXPECT_EQ(read.undecoded_formula_count, 0U);
  EXPECT_EQ(read.skipped_feature_count, 0U);

  uint8_t* bytes = reinterpret_cast<uint8_t*>(static_cast<uintptr_t>(1));
  size_t len = 99U;
  fm_save_diagnostics_info_t save{sizeof(fm_save_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
  EXPECT_NE(fm_workbook_save_with_diagnostics(wb.handle, 2, &bytes, &len, &save), 0);
  EXPECT_EQ(bytes, nullptr);
  EXPECT_EQ(len, 0U);
  EXPECT_EQ(save.downgraded_formula_count, 0U);
  EXPECT_EQ(save.deferred_feature_count, 0U);
  EXPECT_EQ(save.dropped_part_count, 0U);
  EXPECT_EQ(save.dropped_relationship_count, 0U);
  EXPECT_EQ(save.renumbered_part_count, 0U);

  read = fm_read_diagnostics_info_t{sizeof(fm_read_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
  EXPECT_NE(fm_workbook_get_diagnostics(nullptr, &read), 0);
  EXPECT_EQ(read.undecoded_formula_count, 0U);
  EXPECT_EQ(read.undecoded_defined_name_count, 0U);
  EXPECT_EQ(read.undecoded_part_count, 0U);
  EXPECT_EQ(read.skipped_feature_count, 0U);
  EXPECT_EQ(read.unknown_content_type_count, 0U);
}
TEST(FormulonCApi, ReadDiagnosticsPreservesUnknownPartFromDeterministicFixture) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  BufferGuard bytes;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &bytes.data, &bytes.len), 0);
  const std::vector<std::uint8_t> fixture =
      AppendEmptyZipEntry(std::vector<std::uint8_t>(bytes.data, bytes.data + bytes.len), "xl/dropped.bin");
  ASSERT_FALSE(fixture.empty());
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(fixture.data(), fixture.size(), nullptr, &loaded.handle), 0);
  fm_read_diagnostics_info_t d = FM_STRUCT_INIT(fm_read_diagnostics_info_t);
  ASSERT_EQ(fm_workbook_get_diagnostics(loaded.handle, &d), 0);
  EXPECT_EQ(d.undecoded_formula_count, 0U);
  EXPECT_EQ(d.undecoded_defined_name_count, 0U);
  // Unknown package parts are retained as passthrough data, so loading the
  // fixture is lossless and the undecoded-part diagnostic remains zero.
  EXPECT_EQ(d.undecoded_part_count, 0U);
}
TEST(FormulonCApi, DiagnosticFailuresReportTheNullArgument) {
  fm_read_diagnostics_info_t read{sizeof(fm_read_diagnostics_info_t), 77U, 77U, 77U, 77U, 77U};
  EXPECT_NE(fm_workbook_get_diagnostics(nullptr, &read), 0);
  EXPECT_EQ(read.undecoded_formula_count, 0U);
  EXPECT_EQ(read.skipped_feature_count, 0U);
  EXPECT_NE(std::string(fm_get_last_error_message()).find("NULL"), std::string::npos);

  uint8_t* bytes = reinterpret_cast<uint8_t*>(static_cast<uintptr_t>(1));
  size_t len = 77U;
  EXPECT_NE(fm_workbook_save(nullptr, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len), 0);
  EXPECT_EQ(bytes, nullptr);
  EXPECT_EQ(len, 0U);
  EXPECT_NE(std::string(fm_get_last_error_message()).find("NULL"), std::string::npos);

  fm_save_diagnostics_info_t save{sizeof(fm_save_diagnostics_info_t), 77U, 77U, 77U, 77U, 77U};
  bytes = reinterpret_cast<uint8_t*>(static_cast<uintptr_t>(1));
  len = 77U;
  EXPECT_NE(fm_workbook_save_with_diagnostics(nullptr, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len, &save), 0);
  EXPECT_EQ(bytes, nullptr);
  EXPECT_EQ(len, 0U);
  EXPECT_EQ(save.downgraded_formula_count, 0U);
  EXPECT_EQ(save.renumbered_part_count, 0U);
  EXPECT_NE(std::string(fm_get_last_error_message()).find("NULL"), std::string::npos);
}
TEST(FormulonCApi, EverySaveEntryPointZeroesOutParamsOnFailure) {
  // The whole save family shares one failure-path contract, so a caller may
  // reuse the same out variables across calls and free unconditionally. A
  // member that left a previous call's pointer in place would hand that
  // stale pointer to `fm_buffer_destroy` a second time.
  uint8_t* const poison = reinterpret_cast<uint8_t*>(static_cast<uintptr_t>(1));

  uint8_t* bytes = poison;
  size_t len = 77U;
  EXPECT_NE(fm_workbook_save(nullptr, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0);
  EXPECT_EQ(bytes, nullptr);
  EXPECT_EQ(len, 0U);
  EXPECT_NE(std::string(fm_get_last_error_message()).find("NULL"), std::string::npos);

  bytes = poison;
  len = 77U;
  fm_save_diagnostics_info_t save{sizeof(fm_save_diagnostics_info_t), 77U, 77U, 77U, 77U, 77U};
  EXPECT_NE(fm_workbook_save_with_diagnostics(nullptr, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len, &save), 0);
  EXPECT_EQ(bytes, nullptr);
  EXPECT_EQ(len, 0U);
  EXPECT_EQ(save.downgraded_formula_count, 0U);
  EXPECT_EQ(save.deferred_feature_count, 0U);
  EXPECT_EQ(save.dropped_part_count, 0U);
  EXPECT_EQ(save.dropped_relationship_count, 0U);
  EXPECT_EQ(save.renumbered_part_count, 0U);

  // A NULL out-parameter is rejected without being dereferenced.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  len = 77U;
  EXPECT_NE(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, nullptr, &len), 0);
  EXPECT_EQ(len, 0U);
  bytes = poison;
  EXPECT_NE(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, nullptr), 0);
  EXPECT_EQ(bytes, nullptr);
}
TEST(FormulonCApiSaveFormat, ZeroOrdinalIsXlsx) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);

  BufferGuard zero;
  ASSERT_EQ(fm_workbook_save(wb.handle, 0, &zero.data, &zero.len), 0);
  EXPECT_EQ(formulon::io::detect_workbook_format(formulon::io::ByteSpan{zero.data, zero.len}),
            formulon::WorkbookFormat::Ooxml);
  BufferGuard one;
  ASSERT_EQ(fm_workbook_save(wb.handle, 1, &one.data, &one.len), 0);
  EXPECT_EQ(formulon::io::detect_workbook_format(formulon::io::ByteSpan{one.data, one.len}),
            formulon::WorkbookFormat::Xlsb);
  EXPECT_EQ(FM_WORKBOOK_FORMAT_XLSX, 0);
  EXPECT_EQ(FM_WORKBOOK_FORMAT_XLSB, 1);
}
TEST(FormulonCApiSaveFormat, UnknownOrdinalIsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  for (const std::int32_t raw : {-1, 2}) {
    BufferGuard buf;
    EXPECT_EQ(fm_workbook_save(wb.handle, raw, &buf.data, &buf.len), FM_STATUS_INVALID_ARGUMENT) << "format=" << raw;
    EXPECT_EQ(buf.data, nullptr);
    EXPECT_EQ(buf.len, 0U);
  }
}
TEST(FormulonCApi, RetiredStatusCodesStayUnassigned) {
  // Codes no shipping path returned were removed rather than kept reserved.
  // Their numbers are not reused, so a status from an older build never
  // reads as a different failure: each one is unrecognized now.
  const fm_status_t retired[] = {5008, 5009, 5015, 6000, 6001, 6002, 6003, 6004};
  for (const fm_status_t code : retired) {
    EXPECT_STREQ(fm_get_status_name(code), "UNRECOGNIZED_STATUS") << "code=" << code;
  }

  // An encrypted package reports `IO_ZIP_ENCRYPTED`; a binding offering a
  // password prompt branches on it.
  EXPECT_STREQ(fm_get_status_name(static_cast<fm_status_t>(formulon::FormulonErrorCode::kIoZipEncrypted)),
               "IO_ZIP_ENCRYPTED");
  EXPECT_STREQ(fm_get_status_name(123456), "UNRECOGNIZED_STATUS");
}
TEST(FormulonCApi, MemoryUsageTracksTheWorkbookAndRejectsNulls) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  size_t empty = 0U;
  ASSERT_EQ(fm_workbook_get_memory_usage(wb.handle, &empty), 0);
  EXPECT_GT(empty, 0U);

  for (uint32_t row = 0; row < 200U; ++row) {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, row, 0, "=1+2"), 0);
  }
  size_t filled = 0U;
  ASSERT_EQ(fm_workbook_get_memory_usage(wb.handle, &filled), 0);
  EXPECT_GT(filled, empty);

  // Both NULL arguments are rejected rather than silently reporting 0,
  // which is what lets a binding distinguish "empty" from "broken".
  size_t scratch = 0U;
  EXPECT_NE(fm_workbook_get_memory_usage(nullptr, &scratch), 0);
  EXPECT_NE(fm_workbook_get_memory_usage(wb.handle, nullptr), 0);
}
TEST(FormulonCApi, SaveExRejectsUnknownFormat) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  const std::int32_t invalid_formats[] = {99, std::numeric_limits<std::int32_t>::min(),
                                          std::numeric_limits<std::int32_t>::max()};
  for (const std::int32_t raw : invalid_formats) {
    BufferGuard buf;
    EXPECT_EQ(fm_workbook_save(wb.handle, raw, &buf.data, &buf.len),
              static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
    EXPECT_EQ(buf.data, nullptr);
    EXPECT_EQ(buf.len, 0U);
    fm_save_diagnostics_info_t save{sizeof(fm_save_diagnostics_info_t), 99U, 99U, 99U, 99U, 99U};
    EXPECT_EQ(fm_workbook_save_with_diagnostics(wb.handle, raw, &buf.data, &buf.len, &save),
              static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
    EXPECT_EQ(buf.data, nullptr);
    EXPECT_EQ(buf.len, 0U);
    EXPECT_EQ(save.downgraded_formula_count, 0U);
    EXPECT_EQ(save.deferred_feature_count, 0U);
    EXPECT_EQ(save.dropped_part_count, 0U);
    EXPECT_EQ(save.dropped_relationship_count, 0U);
    EXPECT_EQ(save.renumbered_part_count, 0U);
  }
}
TEST(FormulonCApi, LoadRoutesXlsbBytesToXlsbReader) {
  // Build a minimal `.xlsb` byte stream via the engine writer, then load
  // it through the byte-only C ABI. The load boundary must detect the
  // xlsb container and route to `read_xlsb` rather than failing in the
  // OOXML reader with a "missing xl/workbook.xml" diagnostic.
  formulon::Workbook src = formulon::Workbook::create_empty();
  formulon::Sheet& s = src.sheet(src.add_sheet("S"));
  s.set_cell_value(0U, 0U, formulon::Value::number(123.5));
  auto xlsb_or = formulon::io::xlsb::write_xlsb(src);
  ASSERT_TRUE(static_cast<bool>(xlsb_or)) << xlsb_or.error().message;
  const std::vector<std::uint8_t>& xlsb = xlsb_or.value();

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(xlsb.data(), xlsb.size(), nullptr, &loaded.handle), 0);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, loaded.handle), 1U);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 123.5);
}
TEST(FormulonCApi, SaveLoadFormulaTextResult) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=UPPER(\"world\")"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard buf;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &buf.data, &buf.len), 0);
  ASSERT_NE(buf.data, nullptr);
  EXPECT_GT(buf.len, 0U);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(buf.data, buf.len, nullptr, &loaded.handle), 0);
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 1, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_TEXT);
  ASSERT_NE(v.u.text, nullptr);
  EXPECT_STREQ(v.u.text, "WORLD");
}
TEST(FormulonCApi, SaveLoadFormulaBoolResult) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 0, "=TRUE()"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard buf;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &buf.data, &buf.len), 0);
  ASSERT_NE(buf.data, nullptr);
  EXPECT_GT(buf.len, 0U);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(buf.data, buf.len, nullptr, &loaded.handle), 0);
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 2, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(v.u.boolean, 1);
}
TEST(FormulonCApi, SaveLoadFormulaErrorResult) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 3, 0, "=1/0"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard buf;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &buf.data, &buf.len), 0);
  ASSERT_NE(buf.data, nullptr);
  EXPECT_GT(buf.len, 0U);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(buf.data, buf.len, nullptr, &loaded.handle), 0);
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(loaded.handle, 0, 3, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(v.u.error_code, 1);
}

TEST(FormulonCApi, ThreadLocalLastErrorIsolation) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // Establish a known last-error on the main thread.
  fm_value_t v{};
  ASSERT_NE(fm_sheet_get_value(nullptr, 0, 0, 0, &v), 0);
  const std::string main_msg = fm_get_last_error_message();
  EXPECT_GT(main_msg.size(), 0U);

  // A worker thread triggers a *different* error path; the main
  // thread's last error must remain untouched.
  std::atomic<fm_status_t> worker_rc{0};
  std::thread worker([&]() {
    // Out-of-range sheet on a freshly created workbook on this thread.
    fm_workbook_t* local = nullptr;
    if (fm_workbook_create_default(&local) != 0) {
      return;
    }
    worker_rc.store(fm_sheet_set_number(local, 99, 0, 0, 1.0));
    fm_workbook_destroy(local);
  });
  worker.join();
  EXPECT_NE(worker_rc.load(), 0);

  // Main thread's diagnostic survived the worker's run.
  EXPECT_EQ(std::string(fm_get_last_error_message()), main_msg);
}
TEST(FormulonCApi, StatusStringCoversKnownCodes) {
  // Spot-check a handful of band-spanning codes.
  EXPECT_STREQ(fm_get_status_name(0), "OK");
  EXPECT_STREQ(fm_get_status_name(2), "INVALID_ARGUMENT");
  EXPECT_STREQ(fm_get_status_name(7000), "BINDING_INVALID_HANDLE");
  EXPECT_STREQ(fm_get_status_name(7001), "BINDING_NULL_POINTER");
  // Unknown numeric values must still return a non-NULL fallback.
  const char* unknown = fm_get_status_name(123456);
  ASSERT_NE(unknown, nullptr);
  EXPECT_GT(std::strlen(unknown), 0U);
}
TEST(FormulonCApi, ErrorDisplayNameUsesExcelLiterals) {
  EXPECT_STREQ(fm_get_error_display_name(0), "#NULL!");
  EXPECT_STREQ(fm_get_error_display_name(1), "#DIV/0!");
  EXPECT_STREQ(fm_get_error_display_name(3), "#REF!");
  EXPECT_STREQ(fm_get_error_display_name(-1), "#UNKNOWN!");
  EXPECT_STREQ(fm_get_error_display_name(999), "#UNKNOWN!");
}
TEST(FormulonCApi, VersionStringNonEmpty) {
  const char* v = fm_get_version();
  ASSERT_NE(v, nullptr);
  EXPECT_GT(std::strlen(v), 0U);
}

namespace {

void CollectLogRecord(const char* record, size_t len, void* user_data) {
  static_cast<std::vector<std::string>*>(user_data)->emplace_back(record, len);
}

/// Collects warn records until destroyed, then restores the silent default.
struct LogCapture {
  std::vector<std::string> records;
  LogCapture() {
    EXPECT_EQ(fm_set_log_sink(&CollectLogRecord, &records), 0);
    EXPECT_EQ(fm_set_log_min_level(FM_LOG_LEVEL_WARN), 0);
  }
  ~LogCapture() {
    fm_set_log_min_level(FM_LOG_LEVEL_OFF);
    fm_set_log_sink(nullptr, nullptr);
  }
  LogCapture(const LogCapture&) = delete;
  LogCapture& operator=(const LogCapture&) = delete;

  /// Records holding `fragment`.
  std::size_t Count(const std::string& fragment) const {
    return static_cast<std::size_t>(std::count_if(
        records.begin(), records.end(), [&](const std::string& r) { return r.find(fragment) != std::string::npos; }));
  }
};

/// A one-sheet package; `lossy` adds content the .xlsb writer has no record for.
std::vector<std::uint8_t> DeferredKindsPackage(bool lossy) {
  std::string content_types = formulon::test::OoxmlContentTypes(formulon::test::kXlsxWorkbookContentType);
  content_types.insert(content_types.find("</Types>"),
                       "<Override PartName=\"/xl/styles.xml\" "
                       "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
  std::string rels(formulon::test::kOneSheetWorkbookRels);
  rels.insert(rels.find("</Relationships>"),
              "<Relationship Id=\"rId2\" "
              "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" "
              "Target=\"styles.xml\"/>");
  std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>";
  std::string styles =
      "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
      "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>"
      "<fill><patternFill patternType=\"gray125\"/></fill></fills>"
      "<borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs>"
      "<cellXfs count=\"1\"><xf/></cellXfs>";
  if (lossy) {
    sheet +=
        "<scenarios unknownAttr=\"1\"><scenario name=\"a\"><inputCells r=\"A1\" val=\"1\"/></scenario>"
        "<scenario name=\"b\"><inputCells r=\"A1\" val=\"2\"/></scenario></scenarios>"
        "<dataConsolidate function=\"median\"/><oleObjects/>"
        "<webPublishItems><webPublishItem id=\"1\" divId=\"a\" sourceType=\"query\" destinationFile=\"b\"/>"
        "</webPublishItems>"
        "<cellWatches><cellWatch r=\"A1:B2\"/></cellWatches>"
        "<ignoredErrors><ignoredError sqref=\"C3\"/></ignoredErrors>";
    styles += "<colors><mruColors><color rgb=\"FF112233\"/></mruColors></colors>";
  }
  sheet += "</worksheet>";
  styles += "</styleSheet>";
  return formulon::test::BuildOoxmlPackage(content_types, sheet, formulon::test::kOneSheetWorkbookXml, rels,
                                           {{"xl/styles.xml", styles}});
}

/// The deferred count of saving the workbook read from `bytes` as `format`.
std::uint32_t DeferredOnSave(const std::vector<std::uint8_t>& bytes, fm_workbook_format_t format) {
  WorkbookGuard wb;
  EXPECT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
  BufferGuard saved;
  fm_save_diagnostics_info_t diagnostics = FM_STRUCT_INIT(fm_save_diagnostics_info_t);
  EXPECT_EQ(fm_workbook_save_with_diagnostics(wb.handle, format, &saved.data, &saved.len, &diagnostics), 0)
      << fm_get_last_error_message();
  return diagnostics.deferred_feature_count;
}

std::vector<std::uint8_t> RetainedChildrenFixture(const std::string& file) {
  std::ifstream in(std::string(FORMULON_FIXTURES_DIR) + "/excel/retained_children_edit/" + file, std::ios::binary);
  EXPECT_TRUE(in.good()) << file;
  return {std::istreambuf_iterator<char>(in), std::istreambuf_iterator<char>()};
}

}  // namespace

TEST(FormulonCApi, XlsbSaveNamesEachDeferredKindInItsLogRecord) {
  const std::uint32_t base = DeferredOnSave(DeferredKindsPackage(false), FM_WORKBOOK_FORMAT_XLSB);
  LogCapture log;
  EXPECT_EQ(DeferredOnSave(DeferredKindsPackage(true), FM_WORKBOOK_FORMAT_XLSB), base + 8U);
  for (const char* record : {"\"kind\":\"cell_watches\",\"count\":1", "\"kind\":\"ignored_errors\",\"count\":1",
                             "\"kind\":\"scenarios\",\"count\":2", "\"kind\":\"data_consolidation\",\"count\":1",
                             "\"kind\":\"web_publish_items\",\"count\":1",
                             "\"kind\":\"worksheet_children\",\"count\":1", "\"kind\":\"styles\",\"count\":1"}) {
    EXPECT_EQ(log.Count(record), 1U) << record;
  }
}

TEST(FormulonCApi, XlsbSaveDefersRetainedWorksheetChildren) {
  const std::vector<std::uint8_t> bytes = RetainedChildrenFixture("ole_move_0_base.xlsx");
  LogCapture log;
  EXPECT_GE(DeferredOnSave(bytes, FM_WORKBOOK_FORMAT_XLSB), 1U);
  EXPECT_EQ(log.Count("\"kind\":\"worksheet_children\",\"count\":1"), 1U);
}

TEST(FormulonCApi, XlsxSaveDefersRetainedRecordBlocks) {
  const std::vector<std::uint8_t> bytes = RetainedChildrenFixture("ole_move_0_base.xlsb");
  LogCapture log;
  EXPECT_EQ(DeferredOnSave(bytes, FM_WORKBOOK_FORMAT_XLSX), 1U);
  EXPECT_EQ(log.Count("\"event\":\"ooxml_writer.tail_records_left_out\""), 1U);
  EXPECT_EQ(log.Count("\"blocks\":1"), 1U);
}
