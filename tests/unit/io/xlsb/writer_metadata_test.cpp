// XLSB writer round-trip tests: metadata parts and dynamic-array spills.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/metadata_xml.h"
#include "io/rich_values.h"
#include "io/xlsb/metadata_bin.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"
#include "writer_test_helpers.h"
namespace formulon {
namespace io {
namespace xlsb {
namespace {

TEST(XlsbWriter, PassthroughPartsRoundTripVerbatim) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("S1"));
  s.set_cell_value(0U, 0U, Value::number(10.0));

  // Synthesize a passthrough part: pretend the original archive had
  // an `xl/theme/theme1.xml`. The bytes are arbitrary; the writer
  // copies them verbatim and the reader surfaces them again on
  // unknown_parts.
  std::vector<PassthroughPart> parts;
  PassthroughPart theme;
  theme.path = "xl/theme/theme1.xml";
  theme.content_type = "application/vnd.openxmlformats-officedocument.theme+xml";
  const std::string body = "<?xml version=\"1.0\"?><theme xmlns=\"x\"/>";
  theme.bytes.assign(body.begin(), body.end());
  parts.push_back(std::move(theme));
  PassthroughPart custom;
  custom.path = "docProps/custom.xml";
  custom.content_type = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
  custom.bytes = {'<', 'c', 'u', 's', 't', 'o', 'm', '/', '>'};
  parts.push_back(std::move(custom));
  PassthroughPart thumbnail;
  thumbnail.path = "docProps/thumbnail.jpeg";
  thumbnail.content_type = "image/jpeg";
  thumbnail.bytes = {0xffU, 0xd8U, 0xffU, 0xd9U};
  parts.push_back(std::move(thumbnail));
  wb.set_passthrough_parts(std::move(parts));
  wb.set_unknown_package_rels(
      {UnknownRelationship{"rId9", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail",
                           "docProps/thumbnail.jpeg", false}});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or));

  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto package_rels_or = zip.read_entry("_rels/.rels");
  ASSERT_TRUE(static_cast<bool>(package_rels_or));
  const std::string package_rels(package_rels_or.value().begin(), package_rels_or.value().end());
  EXPECT_NE(package_rels.find("custom-properties"), std::string::npos);
  EXPECT_NE(package_rels.find("Target=\"docProps/custom.xml\""), std::string::npos);
  EXPECT_NE(package_rels.find("relationships/metadata/thumbnail"), std::string::npos);
  EXPECT_NE(package_rels.find("Target=\"docProps/thumbnail.jpeg\""), std::string::npos);

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();

  bool found_theme = false;
  for (const PassthroughPart& part : read_or.value().workbook.passthrough_parts()) {
    if (part.path == "xl/theme/theme1.xml") {
      found_theme = true;
      EXPECT_EQ(part.content_type, "application/vnd.openxmlformats-officedocument.theme+xml");
      const std::string round_tripped(part.bytes.begin(), part.bytes.end());
      EXPECT_EQ(round_tripped, body);
    }
  }
  EXPECT_TRUE(found_theme);
  ASSERT_EQ(read_or.value().workbook.unknown_package_rels().size(), 1U);
  EXPECT_EQ(read_or.value().workbook.unknown_package_rels()[0].target, "docProps/thumbnail.jpeg");
}

TEST(XlsbWriter, RootCustomXmlUsesWorkbookRelativeTargetAndSurvivesReload) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  sheet.set_cell_value(0U, 0U, Value::number(10.0));

  PassthroughPart custom_xml;
  custom_xml.path = "customXml/item1.xml";
  custom_xml.content_type = "application/xml";
  const std::string custom_body = "<item><value>opaque</value></item>";
  custom_xml.bytes.assign(custom_body.begin(), custom_body.end());
  PassthroughPart sheet_custom_xml;
  sheet_custom_xml.path = "customXml/item2.xml";
  sheet_custom_xml.content_type = "application/xml";
  const std::string sheet_custom_body = "<item><sheet-value>opaque</sheet-value></item>";
  sheet_custom_xml.bytes.assign(sheet_custom_body.begin(), sheet_custom_body.end());
  wb.set_passthrough_parts({custom_xml, sheet_custom_xml});

  const std::string custom_type = "http://example.test/relationships/customXml";
  const std::string external_type = "http://example.test/relationships/external";
  wb.set_unknown_workbook_rels({UnknownRelationship{"rId8", custom_type, custom_xml.path, false},
                                UnknownRelationship{"rId9", external_type, "https://example.test/book.xlsx", true}});
  sheet.set_unknown_relationships({UnknownRelationship{"rId7", custom_type, sheet_custom_xml.path, false}});

  auto first = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  ZipReader first_zip;
  ASSERT_TRUE(static_cast<bool>(first_zip.open(SpanOf(first.value()))));
  auto first_rels_or = first_zip.read_entry("xl/_rels/workbook.bin.rels");
  ASSERT_TRUE(static_cast<bool>(first_rels_or));
  const std::string first_rels(first_rels_or.value().begin(), first_rels_or.value().end());
  EXPECT_NE(first_rels.find("Target=\"../customXml/item1.xml\""), std::string::npos) << first_rels;
  EXPECT_NE(first_rels.find("Target=\"https://example.test/book.xlsx\" TargetMode=\"External\""), std::string::npos)
      << first_rels;
  auto first_sheet_rels_or = first_zip.read_entry("xl/worksheets/_rels/sheet1.bin.rels");
  ASSERT_TRUE(static_cast<bool>(first_sheet_rels_or));
  const std::string first_sheet_rels(first_sheet_rels_or.value().begin(), first_sheet_rels_or.value().end());
  EXPECT_NE(first_sheet_rels.find("Target=\"../../customXml/item2.xml\""), std::string::npos) << first_sheet_rels;

  auto loaded = read_xlsb(SpanOf(first.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.unknown_workbook_rels().size(), 2U);
  EXPECT_EQ(loaded.value().workbook.unknown_workbook_rels()[0].target, custom_xml.path);
  EXPECT_EQ(loaded.value().workbook.unknown_workbook_rels()[1].target, "https://example.test/book.xlsx");
  EXPECT_TRUE(loaded.value().workbook.unknown_workbook_rels()[1].target_external);
  ASSERT_EQ(loaded.value().workbook.sheet(0).unknown_relationships().size(), 1U);
  EXPECT_EQ(loaded.value().workbook.sheet(0).unknown_relationships()[0].target, sheet_custom_xml.path);

  auto second = write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(second)) << second.error().message();
  ZipReader second_zip;
  ASSERT_TRUE(static_cast<bool>(second_zip.open(SpanOf(second.value()))));
  auto second_rels_or = second_zip.read_entry("xl/_rels/workbook.bin.rels");
  ASSERT_TRUE(static_cast<bool>(second_rels_or));
  const std::string second_rels(second_rels_or.value().begin(), second_rels_or.value().end());
  EXPECT_NE(second_rels.find("Target=\"../customXml/item1.xml\""), std::string::npos) << second_rels;
  EXPECT_NE(second_rels.find("Target=\"https://example.test/book.xlsx\" TargetMode=\"External\""), std::string::npos)
      << second_rels;
  auto second_sheet_rels_or = second_zip.read_entry("xl/worksheets/_rels/sheet1.bin.rels");
  ASSERT_TRUE(static_cast<bool>(second_sheet_rels_or));
  const std::string second_sheet_rels(second_sheet_rels_or.value().begin(), second_sheet_rels_or.value().end());
  EXPECT_NE(second_sheet_rels.find("Target=\"../../customXml/item2.xml\""), std::string::npos) << second_sheet_rels;
  auto second_body_or = second_zip.read_entry("customXml/item1.xml");
  ASSERT_TRUE(static_cast<bool>(second_body_or));
  EXPECT_EQ(std::string(second_body_or.value().begin(), second_body_or.value().end()), custom_body);
  auto second_sheet_body_or = second_zip.read_entry("customXml/item2.xml");
  ASSERT_TRUE(static_cast<bool>(second_sheet_body_or));
  EXPECT_EQ(std::string(second_sheet_body_or.value().begin(), second_sheet_body_or.value().end()), sheet_custom_body);
}

TEST(XlsbWriter, DropsXlsxMetadataAndItsWorkbookRelationship) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  PassthroughPart metadata;
  metadata.path = "xl/metadata.xml";
  metadata.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
  metadata.bytes = {'<', 'm', '/', '>'};
  wb.set_passthrough_parts({metadata});
  wb.set_unknown_workbook_rels(
      {UnknownRelationship{"rId7", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata",
                           "xl/metadata.xml", false}});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or));
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  EXPECT_FALSE(zip.has_entry("xl/metadata.xml"));
  auto rels_or = zip.read_entry("xl/_rels/workbook.bin.rels");
  ASSERT_TRUE(static_cast<bool>(rels_or));
  const std::string rels(rels_or.value().begin(), rels_or.value().end());
  EXPECT_EQ(rels.find("sheetMetadata"), std::string::npos);
}

TEST(XlsbWriter, EmitsDynamicArrayMetadataForSpillAnchors) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Spill"));
  sheet.set_cell_formula(0U, 0U, "=SEQUENCE(2)");
  sheet.set_cell_dynamic_array(0U, 0U, true);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 2U, 1U, {Value::number(1.0), Value::number(2.0)}));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  ASSERT_TRUE(zip.has_entry("xl/metadata.bin"));

  auto metadata_or = zip.read_entry("xl/metadata.bin");
  ASSERT_TRUE(static_cast<bool>(metadata_or));
  ByteSpan metadata_cursor = SpanOf(metadata_or.value());
  auto metadata_record_or = read_record(metadata_cursor);
  ASSERT_TRUE(static_cast<bool>(metadata_record_or));
  EXPECT_EQ(metadata_record_or.value().type, 332U);  // BrtBeginMetadata

  auto content_types_or = zip.read_entry("[Content_Types].xml");
  ASSERT_TRUE(static_cast<bool>(content_types_or));
  const std::string content_types(content_types_or.value().begin(), content_types_or.value().end());
  EXPECT_NE(content_types.find("/xl/metadata.bin"), std::string::npos);
  EXPECT_NE(content_types.find("application/vnd.ms-excel.sheetMetadata"), std::string::npos);

  auto rels_or = zip.read_entry("xl/_rels/workbook.bin.rels");
  ASSERT_TRUE(static_cast<bool>(rels_or));
  const std::string rels(rels_or.value().begin(), rels_or.value().end());
  EXPECT_NE(rels.find("relationships/sheetMetadata"), std::string::npos);
  EXPECT_NE(rels.find("Target=\"metadata.bin\""), std::string::npos);

  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  ByteSpan sheet_cursor = SpanOf(sheet_or.value());
  bool found_cell_metadata = false;
  while (sheet_cursor.size > 0U) {
    auto record_or = read_record(sheet_cursor);
    ASSERT_TRUE(static_cast<bool>(record_or));
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtCellMeta)) {
      continue;
    }
    ByteSpan payload = record_or.value().payload;
    auto index_or = read_u32(payload);
    ASSERT_TRUE(static_cast<bool>(index_or));
    EXPECT_EQ(index_or.value(), 1U);
    EXPECT_EQ(payload.size, 0U);
    found_cell_metadata = true;
  }
  EXPECT_TRUE(found_cell_metadata);
}

// ---------------------------------------------------------------------------
// A `BrtCellMeta` index names an entry of the metadata part that actually
// ships. The generated part declares one entry, so index 1 is right by
// construction; a retained passthrough part carries its own numbering, and
// its first entry may be rich-value or cube-function metadata rather than the
// dynamic-array one. An index that misses makes Excel repair the file, so an
// unidentifiable entry means no `BrtCellMeta` record at all.
// ---------------------------------------------------------------------------

namespace {

// Builds a metadata part declaring `type_names` in order, followed by one
// cell-metadata entry per name (entry N names type N). Mirrors the record
// framing Excel writes, so the model reads a realistic part.
std::vector<std::uint8_t> BuildMetadataPart(const std::vector<std::string>& type_names) {
  constexpr std::uint16_t kBrtBeginMetadata = 332;
  constexpr std::uint16_t kBrtEndMetadata = 333;
  constexpr std::uint16_t kBrtBeginEsmdtinfo = 334;
  constexpr std::uint16_t kBrtMdtinfo = 335;
  constexpr std::uint16_t kBrtEndEsmdtinfo = 336;
  constexpr std::uint16_t kBrtBeginEsfmd = 337;
  constexpr std::uint16_t kBrtEndEsfmd = 338;
  constexpr std::uint16_t kBrtMdb = 51;

  std::vector<std::uint8_t> out;
  std::vector<std::uint8_t> payload;
  emit_record(out, kBrtBeginMetadata, ByteSpan{});

  emit_u32(payload, static_cast<std::uint32_t>(type_names.size()));
  emit_record(out, kBrtBeginEsmdtinfo, payload);
  for (const std::string& name : type_names) {
    payload.clear();
    emit_u32(payload, 0xD86AC0B0U);
    emit_u32(payload, 0x0001D4C0U);
    emit_xlwidestring(payload, name);
    emit_record(out, kBrtMdtinfo, payload);
  }
  emit_record(out, kBrtEndEsmdtinfo, ByteSpan{});

  payload.clear();
  emit_u32(payload, static_cast<std::uint32_t>(type_names.size()));
  emit_u32(payload, 1U);
  emit_record(out, kBrtBeginEsfmd, payload);
  for (std::size_t i = 0; i < type_names.size(); ++i) {
    payload.clear();
    emit_u32(payload, 1U);                                 // One (type, id) pair.
    emit_u32(payload, static_cast<std::uint32_t>(i + 1));  // 1-based type ordinal.
    emit_u32(payload, 0U);
    emit_record(out, kBrtMdb, payload);
  }
  emit_record(out, kBrtEndEsfmd, ByteSpan{});
  emit_record(out, kBrtEndMetadata, ByteSpan{});
  return out;
}

Workbook SpillWorkbookWithRetainedMetadata(std::vector<std::uint8_t> metadata_bytes) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Spill"));
  sheet.set_cell_formula(0U, 0U, "=SEQUENCE(2)");
  sheet.set_cell_dynamic_array(0U, 0U, true);
  EXPECT_TRUE(sheet.commit_spill(0U, 0U, 2U, 1U, {Value::number(1.0), Value::number(2.0)}));
  PassthroughPart metadata;
  metadata.path = "xl/metadata.bin";
  metadata.content_type = "application/vnd.ms-excel.sheetMetadata";
  metadata.bytes = std::move(metadata_bytes);
  wb.set_passthrough_parts({metadata});
  return wb;
}

// Collects every `BrtCellMeta` index in a worksheet body, and reports whether
// the body carries an array-formula record at all.
struct SheetMetaScan {
  std::vector<std::uint32_t> cell_meta_indices;
  bool has_array_formula = false;
};

SheetMetaScan ScanSheetForCellMeta(const std::vector<std::uint8_t>& sheet_bytes) {
  SheetMetaScan scan;
  ByteSpan cursor = SpanOf(sheet_bytes);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    EXPECT_TRUE(static_cast<bool>(record_or));
    if (!record_or) {
      break;
    }
    if (record_or.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla)) {
      scan.has_array_formula = true;
      continue;
    }
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtCellMeta)) {
      continue;
    }
    ByteSpan payload = record_or.value().payload;
    auto index_or = read_u32(payload);
    EXPECT_TRUE(static_cast<bool>(index_or));
    if (index_or) {
      scan.cell_meta_indices.push_back(index_or.value());
    }
  }
  return scan;
}

// Writes `wb`, then returns the scan of its first worksheet body.
SheetMetaScan WriteAndScanFirstSheet(const Workbook& wb) {
  auto bytes_or = write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(bytes_or));
  if (!bytes_or) {
    return SheetMetaScan{};
  }
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(sheet_or));
  if (!sheet_or) {
    return SheetMetaScan{};
  }
  return ScanSheetForCellMeta(sheet_or.value());
}

}  // namespace

TEST(XlsbMetadataBin, FindsDynamicArrayEntryBehindOtherTypes) {
  const std::vector<std::uint8_t> part = BuildMetadataPart({"XLRICHVALUE", "XLDAPR", "XLMDX"});
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(part)), 2U);
}

TEST(XlsbMetadataBin, ReportsZeroWhenNoDynamicArrayTypeIsDeclared) {
  const std::vector<std::uint8_t> part = BuildMetadataPart({"XLRICHVALUE", "XLMDX"});
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(part)), 0U);
}

TEST(XlsbMetadataBin, GeneratedPartResolvesToIndexOne) {
  const std::vector<std::uint8_t> part = build_metadata_bin(true, 0U);
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(part)), 1U);
}

TEST(XlsbMetadataBin, ParsesTheValueMetadataItBuilds) {
  for (const auto& [dynamic_arrays, rich_values] :
       {std::pair{true, std::size_t{0}}, std::pair{false, std::size_t{2}}, std::pair{true, std::size_t{3}}}) {
    const std::vector<std::uint8_t> part = build_metadata_bin(dynamic_arrays, rich_values);
    const RichValueMetadata parsed = parse_metadata_bin(SpanOf(part));
    EXPECT_TRUE(parsed.consumable) << dynamic_arrays << "/" << rich_values;
    ASSERT_EQ(parsed.vm_rv.size(), rich_values);
    for (std::size_t i = 0; i < rich_values; ++i) {
      EXPECT_EQ(parsed.vm_rv[i], i);
    }
    EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(part)), dynamic_arrays ? 1U : 0U);
  }
}

TEST(XlsbMetadataBin, ParsingDoesNotConsumeWhatExcelDoesNotWrite) {
  // A type Excel pairs with other metadata, and a cell list naming two entries.
  EXPECT_FALSE(parse_metadata_bin(SpanOf(BuildMetadataPart({"XLMDX"}))).consumable);
  EXPECT_FALSE(parse_metadata_bin(SpanOf(BuildMetadataPart({"XLRICHVALUE", "XLDAPR"}))).consumable);
  EXPECT_FALSE(parse_metadata_bin(ByteSpan{}).consumable);
  // A rich-value block of another set: its first payload word is non-zero.
  std::vector<std::uint8_t> foreign = build_metadata_bin(false, 1U);
  const std::vector<std::uint8_t> block(8U, 0U);
  const auto at = std::search(foreign.begin(), foreign.end(), block.begin(), block.end());
  ASSERT_NE(at, foreign.end());
  *at = 1U;
  EXPECT_FALSE(parse_metadata_bin(SpanOf(foreign)).consumable);
}

TEST(XlsbMetadataBin, ParsingReportsNothingForEveryTruncation) {
  const std::vector<std::uint8_t> part = build_metadata_bin(true, 2U);
  ASSERT_TRUE(parse_metadata_bin(SpanOf(part)).consumable);
  for (std::size_t length = 0; length < part.size(); ++length) {
    EXPECT_FALSE(parse_metadata_bin(ByteSpan{part.data(), length}).consumable) << "prefix length " << length;
  }
}

TEST(XlsbMetadataBin, ReportsZeroForEveryTruncationOfAValidPart) {
  const std::vector<std::uint8_t> part = BuildMetadataPart({"XLRICHVALUE", "XLDAPR"});
  ASSERT_EQ(xldapr_cell_metadata_index(SpanOf(part)), 2U);
  // Every strict prefix is either unreadable or missing the entry it would
  // have to name. None may produce an index.
  for (std::size_t length = 0; length < part.size(); ++length) {
    const ByteSpan prefix{part.data(), length};
    EXPECT_EQ(xldapr_cell_metadata_index(prefix), 0U) << "prefix length " << length;
  }
}

TEST(XlsbMetadataBin, ReportsZeroForMalformedBytes) {
  EXPECT_EQ(xldapr_cell_metadata_index(ByteSpan{}), 0U);
  // A record header promising more payload than the buffer holds.
  const std::vector<std::uint8_t> overrun = {0x4C, 0x02, 0x7F, 0x01, 0x02};
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(overrun)), 0U);
  // A type table whose entry payload ends before its name.
  std::vector<std::uint8_t> short_name;
  std::vector<std::uint8_t> payload;
  emit_u32(payload, 1U);
  emit_record(short_name, 334U, payload);
  payload.clear();
  emit_u32(payload, 0U);
  emit_record(short_name, 335U, payload);
  emit_record(short_name, 336U, ByteSpan{});
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(short_name)), 0U);
}

TEST(XlsbMetadataBin, AnOpaqueTypeKeepsItsWordsAndReproduces) {
  const std::vector<std::uint8_t> part = BuildMetadataPart({"XLMDX", "XLDAPR"});
  const std::optional<MetadataModel> model = parse_metadata_bin_model(SpanOf(part));
  ASSERT_TRUE(model.has_value());
  ASSERT_EQ(model->opaque_types.size(), 1U);
  EXPECT_EQ(model->opaque_types[0].ordinal, 1U);
  EXPECT_EQ(model->opaque_types[0].name, "XLMDX");
  EXPECT_EQ(model->opaque_types[0].flags, 0xD86AC0B0U);
  EXPECT_EQ(model->opaque_types[0].min_supported_version, 0x0001D4C0U);
  EXPECT_TRUE(model->unmodelled.empty());
  EXPECT_EQ(serialize_metadata_bin(*model), part);
  EXPECT_FALSE(parse_metadata_bin(SpanOf(part)).consumable);
}

TEST(XlsbMetadataBin, ASectionTheModelDoesNotCarryIsNotedNotRefused) {
  // Records of a section the model has no layout for (MDX metadata, metadata strings), after the type table.
  std::vector<std::uint8_t> part = BuildMetadataPart({"XLMDX", "XLDAPR"});
  std::vector<std::uint8_t> foreign;
  const std::vector<std::uint8_t> word = {1U, 2U, 3U, 4U};
  emit_record(foreign, 4000U, SpanOf(word));
  emit_record(foreign, 4001U, ByteSpan{});
  const std::vector<std::uint8_t> end_types = {0xD0, 0x02, 0x00};  // BrtEndEsmdtinfo
  const auto at = std::search(part.begin(), part.end(), end_types.begin(), end_types.end());
  ASSERT_NE(at, part.end());
  part.insert(at + 3, foreign.begin(), foreign.end());
  const std::optional<MetadataModel> model = parse_metadata_bin_model(SpanOf(part));
  ASSERT_TRUE(model.has_value());
  EXPECT_EQ(model->unmodelled, kRichFallbackMetadataBlock);
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(part)), 2U);
  EXPECT_EQ(parse_metadata_bin(SpanOf(part)).value_entries, std::optional<std::size_t>(0U));
  EXPECT_NE(serialize_metadata_bin(*model), part);
  // A record that belongs inside a section, found between them, is malformed.
  std::vector<std::uint8_t> stray = BuildMetadataPart({"XLDAPR"});
  std::vector<std::uint8_t> entry;
  const std::vector<std::uint8_t> pair = {1U, 0U, 0U, 0U, 1U, 0U, 0U, 0U, 0U, 0U, 0U, 0U};
  emit_record(entry, 51U, SpanOf(pair));  // BrtMdb
  const auto stray_at = std::search(stray.begin(), stray.end(), end_types.begin(), end_types.end());
  ASSERT_NE(stray_at, stray.end());
  stray.insert(stray_at + 3, entry.begin(), entry.end());
  EXPECT_FALSE(parse_metadata_bin_model(SpanOf(stray)).has_value());
}

TEST(XlsbMetadataBin, AnEntryNamingSeveralTypesKeepsItsDynamicArrayPair) {
  constexpr std::uint16_t kBrtMdb = 51;
  std::vector<std::uint8_t> part = BuildMetadataPart({"XLMDX", "XLDAPR"});
  // The second entry's single (XLDAPR, 0) pair becomes (XLMDX, 0), (XLDAPR, 0).
  std::vector<std::uint8_t> single;
  std::vector<std::uint8_t> payload;
  emit_u32(payload, 1U);
  emit_u32(payload, 2U);
  emit_u32(payload, 0U);
  emit_record(single, kBrtMdb, payload);
  std::vector<std::uint8_t> both;
  payload.clear();
  emit_u32(payload, 2U);
  emit_u32(payload, 1U);
  emit_u32(payload, 0U);
  emit_u32(payload, 2U);
  emit_u32(payload, 0U);
  emit_record(both, kBrtMdb, payload);
  const auto at = std::search(part.begin(), part.end(), single.begin(), single.end());
  ASSERT_NE(at, part.end());
  const std::size_t offset = static_cast<std::size_t>(at - part.begin());
  part.erase(at, at + static_cast<std::ptrdiff_t>(single.size()));
  part.insert(part.begin() + static_cast<std::ptrdiff_t>(offset), both.begin(), both.end());
  const std::optional<MetadataModel> model = parse_metadata_bin_model(SpanOf(part));
  ASSERT_TRUE(model.has_value());
  EXPECT_EQ(model->unmodelled, kRichFallbackMetadataBlock);
  EXPECT_EQ(xldapr_cell_metadata_index(SpanOf(part)), 2U);
  // A pair count longer than the entry is malformed: the payload follows a two-byte record header.
  std::vector<std::uint8_t> short_entry = part;
  short_entry[offset + 2U] = 3U;
  EXPECT_FALSE(parse_metadata_bin_model(SpanOf(short_entry)).has_value());
}

TEST(XlsbWriter, SpillAnchorNamesTheRetainedPartsDynamicArrayEntry) {
  const Workbook wb = SpillWorkbookWithRetainedMetadata(BuildMetadataPart({"XLRICHVALUE", "XLDAPR", "XLMDX"}));
  const SheetMetaScan scan = WriteAndScanFirstSheet(wb);
  ASSERT_EQ(scan.cell_meta_indices.size(), 1U);
  EXPECT_EQ(scan.cell_meta_indices[0], 2U) << "the anchor named the retained part's first entry instead of its "
                                              "dynamic-array entry";
  EXPECT_TRUE(scan.has_array_formula);
}

TEST(XlsbWriter, SpillAnchorEmitsNoCellMetaWhenRetainedPartHasNoDynamicArrayEntry) {
  const Workbook wb = SpillWorkbookWithRetainedMetadata(BuildMetadataPart({"XLRICHVALUE", "XLMDX"}));
  const SheetMetaScan scan = WriteAndScanFirstSheet(wb);
  EXPECT_TRUE(scan.cell_meta_indices.empty()) << "a BrtCellMeta index that names no dynamic-array entry";
  EXPECT_TRUE(scan.has_array_formula) << "the anchor must still be written as an array formula";
}

TEST(XlsbWriter, SpillAnchorEmitsNoCellMetaWhenRetainedPartIsMalformed) {
  const Workbook wb = SpillWorkbookWithRetainedMetadata({0x4C, 0x02, 0x7F, 0x01, 0x02});
  const SheetMetaScan scan = WriteAndScanFirstSheet(wb);
  EXPECT_TRUE(scan.cell_meta_indices.empty()) << "a dangling BrtCellMeta index from unreadable metadata bytes";
  EXPECT_TRUE(scan.has_array_formula);
}

TEST(XlsbWriter, RetainedMetadataPartShipsVerbatimAndIsNotRegenerated) {
  const std::vector<std::uint8_t> part = BuildMetadataPart({"XLRICHVALUE", "XLDAPR"});
  const Workbook wb = SpillWorkbookWithRetainedMetadata(part);
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto shipped_or = zip.read_entry("xl/metadata.bin");
  ASSERT_TRUE(static_cast<bool>(shipped_or));
  EXPECT_EQ(shipped_or.value(), part) << "the generated part displaced the retained one";
  // The index the sheet carries must resolve inside the part that shipped.
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  const SheetMetaScan scan = ScanSheetForCellMeta(sheet_or.value());
  ASSERT_EQ(scan.cell_meta_indices.size(), 1U);
  EXPECT_EQ(scan.cell_meta_indices[0], xldapr_cell_metadata_index(SpanOf(shipped_or.value())));
}

// A blocked spill anchor, the rich error Excel saves it as, and the cell
// records that name it.
TEST(XlsbWriter, EmitsRichValueMetadataForABlockedSpill) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(9.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto metadata_or = zip.read_entry("xl/metadata.bin");
  ASSERT_TRUE(static_cast<bool>(metadata_or));
  EXPECT_EQ(metadata_or.value(), build_metadata_bin(true, 1U));
  for (const char* part :
       {"xl/richData/rdrichvalue.xml", "xl/richData/rdrichvaluestructure.xml", "xl/richData/rdRichValueTypes.xml"}) {
    EXPECT_TRUE(zip.has_entry(part)) << part;
  }

  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  // The anchor's shell record is preceded by its cell metadata, then its value metadata.
  std::vector<std::uint16_t> before_anchor;
  ByteSpan cursor = SpanOf(sheet_or.value());
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(record_or));
    const std::uint16_t type = record_or.value().type;
    if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtValueMeta)) {
      ByteSpan payload = record_or.value().payload;
      auto index_or = read_u32(payload);
      ASSERT_TRUE(static_cast<bool>(index_or));
      EXPECT_EQ(index_or.value(), 1U);
    }
    before_anchor.push_back(type);
  }
  const auto value_meta =
      std::find(before_anchor.begin(), before_anchor.end(), static_cast<std::uint16_t>(XlsbRecordType::BrtValueMeta));
  ASSERT_NE(value_meta, before_anchor.end());
  ASSERT_NE(value_meta, before_anchor.begin());
  EXPECT_EQ(*(value_meta - 1), static_cast<std::uint16_t>(XlsbRecordType::BrtCellMeta));
  EXPECT_EQ(*(value_meta + 1), static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaError));
}

TEST(XlsbWriter, GeneratesNoRichErrorOverARetainedMetadataPart) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(9.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const std::vector<std::uint8_t> part = BuildMetadataPart({"XLRICHVALUE", "XLDAPR"});
  PassthroughPart metadata;
  metadata.path = "xl/metadata.bin";
  metadata.content_type = "application/vnd.ms-excel.sheetMetadata";
  metadata.bytes = part;
  wb.set_passthrough_parts({metadata});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto shipped_or = zip.read_entry("xl/metadata.bin");
  ASSERT_TRUE(static_cast<bool>(shipped_or));
  EXPECT_EQ(shipped_or.value(), part);
  EXPECT_FALSE(zip.has_entry("xl/richData/rdrichvalue.xml"));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  ByteSpan cursor = SpanOf(sheet_or.value());
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(record_or));
    EXPECT_NE(record_or.value().type, static_cast<std::uint16_t>(XlsbRecordType::BrtValueMeta));
  }
}

TEST(XlsbWriter, EmitsDynamicArrayMetadataForSingleCellArrayAnchors) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("SingleArray"));
  sheet.set_cell_formula(0U, 0U, "=IFS(TRUE,\"yes\")");
  sheet.set_cell_dynamic_array(0U, 0U, true);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 1U, 1U, {Value::text("yes")}));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  ASSERT_TRUE(zip.has_entry("xl/metadata.bin"));

  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  ByteSpan cursor = SpanOf(sheet_or.value());
  bool found_cell_metadata = false;
  bool found_array_formula = false;
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(record_or));
    found_cell_metadata =
        found_cell_metadata || record_or.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtCellMeta);
    found_array_formula =
        found_array_formula || record_or.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla);
  }
  EXPECT_TRUE(found_cell_metadata);
  EXPECT_TRUE(found_array_formula);
}

// A dynamic-array anchor whose formula cannot be encoded is saved as its value alone, with no `BrtCellMeta`
// ahead of it; one there would mark the next formula record, here the plain `=C1:C3` below it.
TEST(XlsbWriter, DowngradedDynamicAnchorLeavesTheNextFormulaPlain) {
  std::string args = "1";
  for (int i = 1; i < 256; ++i) {
    args += ",1";
  }
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Downgrade"));
  sheet.set_cell_formula(0U, 0U, "=SUM(" + args + ")");  // 256 arguments: no Ptg encoding
  sheet.set_cell_dynamic_array(0U, 0U, true);
  sheet.set_cell_formula(1U, 0U, "=C1:C3");

  const SheetMetaScan scan = WriteAndScanFirstSheet(wb);
  EXPECT_TRUE(scan.cell_meta_indices.empty());

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto loaded = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Cell* plain = loaded.value().workbook.sheet(0).cell_at(1U, 0U);
  ASSERT_NE(plain, nullptr);
  EXPECT_FALSE(plain->formula_text.empty());
  EXPECT_FALSE(plain->dynamic_array);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
