//
// Built-in number formats a save declares with their code, against Mac Excel 365 (ja-JP) xlsx/xlsb pairs: Excel's own
// save writes ids 5-8 as `<numFmt>` / BrtFmt with the stored currency code, so both writers keep them in both formats.
// A cell xf on such an id gets its record even when the workbook loaded none, as Excel's save does: only the ids cells
// use, before the custom codes, in Excel's order 5 6 7 8 42 41 44 43 (then 23-26 under ja-JP), with the locale's code.

#include <algorithm>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/text_format/display_text.h"
#include "gtest/gtest.h"
#include "io/num_fmt_save_plan.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/read_options.h"
#include "io/styles_writer.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/styles_writer.h"
#include "io/xlsb/writer.h"
#include "pugixml.hpp"
#include "styles.h"
#include "value.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb {
namespace {

namespace tc = test;

constexpr const char* kStem = "cell_style_save/cs1_C1_all_blank_resaved";
constexpr auto kBrtFmt = static_cast<std::uint16_t>(XlsbRecordType::BrtFmt);

using Formats = std::vector<std::pair<std::uint32_t, std::string>>;

/// The profile Excel saved the fixture under: its records carry ja-JP's codes.
ReadOptions JaOptions() {
  ReadOptions options;
  options.profile = mac_365_ja_jp_profile();
  return options;
}

std::string Fixture(const char* ext) {
  return std::string(FORMULON_FIXTURES_DIR) + "/" + kStem + "." + ext;
}

/// The `<numFmts>` entries of a package's styles part, in order.
Formats XmlFormatsOf(const tc::Bytes& package) {
  Formats out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/styles.xml");
  EXPECT_TRUE(part.has_value());
  if (!part) {
    return out;
  }
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_buffer(part->data(), part->size()));
  for (const pugi::xml_node fmt : doc.child("styleSheet").child("numFmts").children("numFmt")) {
    out.emplace_back(fmt.attribute("numFmtId").as_uint(), fmt.attribute("formatCode").value());
  }
  return out;
}

/// The BrtFmt records of a package's styles part, in order.
std::vector<tc::IndexedRecord> BinFormatsOf(const tc::Bytes& package) {
  std::vector<tc::IndexedRecord> out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/styles.bin");
  EXPECT_TRUE(part.has_value());
  if (!part) {
    return out;
  }
  for (const tc::IndexedRecord& rec : tc::SplitPart(*part)) {
    if (rec.type == kBrtFmt) {
      out.push_back(rec);
    }
  }
  return out;
}

void ExpectSameBinFormats(const std::vector<tc::IndexedRecord>& ours, const std::vector<tc::IndexedRecord>& excel) {
  ASSERT_EQ(excel.size(), 4U);
  ASSERT_EQ(ours.size(), excel.size());
  for (std::size_t i = 0; i < excel.size(); ++i) {
    EXPECT_EQ(ours[i].payload, excel[i].payload) << i;
  }
}

TEST(BuiltinNumFmtSave, XlsxKeepsExcelsDeclaredBuiltins) {
  const tc::Bytes xlsx = tc::ReadBytes(Fixture("xlsx"));
  auto read = read_ooxml(ByteSpan{xlsx.data(), xlsx.size()}, JaOptions());
  ASSERT_TRUE(read.has_value()) << read.error().message();
  auto written = write_ooxml(read.value().workbook);
  ASSERT_TRUE(written.has_value()) << written.error().message();
  const Formats excel = XmlFormatsOf(xlsx);
  ASSERT_EQ(excel.size(), 4U);
  EXPECT_EQ(XmlFormatsOf(written.value()), excel);
}

TEST(BuiltinNumFmtSave, XlsbSavesExcelsXlsxFormats) {
  const tc::Bytes xlsb = tc::ReadBytes(Fixture("xlsb"));
  auto read = read_xlsb(ByteSpan{xlsb.data(), xlsb.size()}, JaOptions());
  ASSERT_TRUE(read.has_value()) << read.error().message();
  auto written = write_ooxml(read.value().workbook);
  ASSERT_TRUE(written.has_value()) << written.error().message();
  const Formats excel = XmlFormatsOf(tc::ReadBytes(Fixture("xlsx")));
  ASSERT_EQ(excel.size(), 4U);
  EXPECT_EQ(XmlFormatsOf(written.value()), excel);
}

TEST(BuiltinNumFmtSave, XlsbKeepsExcelsDeclaredBuiltins) {
  const tc::Converted converted =
      tc::ConvertToXlsb(std::string(FORMULON_FIXTURES_DIR), std::string(kStem) + ".xlsb", JaOptions());
  ASSERT_TRUE(converted.error.empty()) << converted.error;
  ExpectSameBinFormats(BinFormatsOf(converted.bytes), BinFormatsOf(tc::ReadBytes(Fixture("xlsb"))));
}

TEST(BuiltinNumFmtSave, XlsxSavesExcelsXlsbRecords) {
  const tc::Converted converted =
      tc::ConvertToXlsb(std::string(FORMULON_FIXTURES_DIR), std::string(kStem) + ".xlsx", JaOptions());
  ASSERT_TRUE(converted.error.empty()) << converted.error;
  ExpectSameBinFormats(BinFormatsOf(converted.bytes), BinFormatsOf(tc::ReadBytes(Fixture("xlsb"))));
}

/// The BrtFmt records of a package's styles part as (id, code) pairs, in order.
Formats BinFormatPairsOf(const tc::Bytes& package) {
  Formats out;
  for (const tc::IndexedRecord& rec : BinFormatsOf(package)) {
    const std::uint32_t id = std::uint32_t{rec.payload[0]} | (std::uint32_t{rec.payload[1]} << 8U);
    const std::uint32_t cch = std::uint32_t{rec.payload[2]} | (std::uint32_t{rec.payload[3]} << 8U) |
                              (std::uint32_t{rec.payload[4]} << 16U) | (std::uint32_t{rec.payload[5]} << 24U);
    std::u16string code;
    for (std::uint32_t i = 0; i < cch; ++i) {
      code.push_back(static_cast<char16_t>(rec.payload[6 + 2 * i] | (rec.payload[7 + 2 * i] << 8U)));
    }
    std::string utf8;
    for (const char16_t c : code) {
      if (c < 0x80U) {
        utf8.push_back(static_cast<char>(c));
      } else if (c < 0x800U) {
        utf8.push_back(static_cast<char>(0xC0U | (c >> 6U)));
        utf8.push_back(static_cast<char>(0x80U | (c & 0x3FU)));
      } else {
        utf8.push_back(static_cast<char>(0xE0U | (c >> 12U)));
        utf8.push_back(static_cast<char>(0x80U | ((c >> 6U) & 0x3FU)));
        utf8.push_back(static_cast<char>(0x80U | (c & 0x3FU)));
      }
    }
    out.emplace_back(id, utf8);
  }
  return out;
}

/// A new workbook under `profile` whose column A cells carry `ids`, a custom `0.000` registered as 176.
Workbook BookWithIds(const ExcelProfile& profile, const std::vector<std::uint16_t>& ids) {
  Workbook wb = Workbook::create_for_profile(profile);
  StylesTable& styles = wb.mutable_styles();
  styles.num_fmt_strings.emplace_back("0.000");
  styles.num_fmts.push_back(NumFmtRecord{176U, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U)});
  std::uint32_t row = 0;
  for (const std::uint16_t id : ids) {
    CellXf xf;
    xf.num_fmt_id = id;
    xf.apply_number_format = true;
    const std::uint32_t index = intern_cell_xf(styles, xf);
    EXPECT_TRUE(wb.set_cell_value(0, row, 0, Value::number(1000.0)).has_value());
    EXPECT_TRUE(wb.set_cell_xf_index(0, row, 0, index).has_value());
    ++row;
  }
  return wb;
}

/// The numFmtId of every written `<cellXfs>` entry.
std::vector<std::uint32_t> CellXfIdsOf(const tc::Bytes& package) {
  std::vector<std::uint32_t> out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/styles.xml");
  pugi::xml_document doc;
  EXPECT_TRUE(part.has_value() && doc.load_buffer(part->data(), part->size()));
  for (const pugi::xml_node xf : doc.child("styleSheet").child("cellXfs").children("xf")) {
    out.push_back(xf.attribute("numFmtId").as_uint());
  }
  return out;
}

void ExpectBothFormats(const Workbook& wb, const Formats& excel) {
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  EXPECT_EQ(XmlFormatsOf(xlsx.value()), excel);
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  EXPECT_EQ(BinFormatPairsOf(xlsb.value()), excel);
}

// Excel's ja-JP save of a book whose cells use these ids with no records: every locale built-in declared, in Excel's
// order and ahead of the custom code, and the Thai-digit id 63 saved as 5.
TEST(BuiltinNumFmtSave, JaBookDeclaresUsedBuiltinsInExcelsOrder) {
  const Workbook wb =
      BookWithIds(mac_365_ja_jp_profile(), {176, 41, 23, 6, 14, 42, 63, 44, 5, 43, 26, 8, 7, 24, 25, 22});
  const Formats excel = {
      {5U, "\"¥\"#,##0;\"¥\"\\-#,##0"},
      {6U, "\"¥\"#,##0;[Red]\"¥\"\\-#,##0"},
      {7U, "\"¥\"#,##0.00;\"¥\"\\-#,##0.00"},
      {8U, "\"¥\"#,##0.00;[Red]\"¥\"\\-#,##0.00"},
      {42U, "_ \"¥\"* #,##0_ ;_ \"¥\"* \\-#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ "},
      {41U, "_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ "},
      {44U, "_ \"¥\"* #,##0.00_ ;_ \"¥\"* \\-#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ "},
      {43U, "_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ "},
      {23U, "\\$#,##0_);\\(\\$#,##0\\)"},
      {24U, "\\$#,##0_);[Red]\\(\\$#,##0\\)"},
      {25U, "\\$#,##0.00_);\\(\\$#,##0.00\\)"},
      {26U, "\\$#,##0.00_);[Red]\\(\\$#,##0.00\\)"},
      {176U, "0.000"},
  };
  ExpectBothFormats(wb, excel);
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  const std::vector<std::uint32_t> xfs = CellXfIdsOf(xlsx.value());
  // The cell xfs on 63 and 5 then write alike and merge, as in Excel's save of the same ids.
  EXPECT_EQ(std::count(xfs.begin(), xfs.end(), 63U), 0);
  EXPECT_EQ(std::count(xfs.begin(), xfs.end(), 5U), 1);
}

// Excel's save declares only the ids a cell uses.
TEST(BuiltinNumFmtSave, UnusedBuiltinsGetNoRecord) {
  ExpectBothFormats(BookWithIds(mac_365_ja_jp_profile(), {42, 14, 22, 18}),
                    {{42U, "_ \"¥\"* #,##0_ ;_ \"¥\"* \\-#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ "}, {176U, "0.000"}});
}

// Under en-US Excel's save declares 5 with the en-US code and never 23-26; the added custom takes the base, 164.
TEST(BuiltinNumFmtSave, EnUsBookDeclaresNoEastAsianIds) {
  ExpectBothFormats(BookWithIds(mac_365_en_us_profile(), {23, 5}),
                    {{5U, "\"$\"#,##0_);\\(\"$\"#,##0\\)"}, {164U, "0.000"}});
}

/// A workbook under `profile` with `loaded` codes as a file holds them on 164 up, then `added` as the API adds it on
/// the next id, each on one cell of column A.
Workbook BookWithCustoms(const ExcelProfile& profile, const std::vector<std::string>& loaded,
                         const std::string& added) {
  Workbook wb = Workbook::create_for_profile(profile);
  StylesTable& styles = wb.mutable_styles();
  std::uint16_t id = kFirstCustomNumFmtId;
  std::uint32_t row = 0;
  const auto add = [&](const std::string& code, bool from_file) {
    styles.num_fmt_strings.push_back(code);
    styles.num_fmts.push_back(
        NumFmtRecord{id, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), from_file});
    CellXf xf;
    xf.num_fmt_id = id++;
    xf.apply_number_format = true;
    const std::uint32_t index = intern_cell_xf(styles, xf);
    EXPECT_TRUE(wb.set_cell_value(0, row, 0, Value::number(1.0)).has_value());
    EXPECT_TRUE(wb.set_cell_xf_index(0, row++, 0, index).has_value());
  };
  for (const std::string& code : loaded) {
    add(code, true);
  }
  add(added, false);
  return wb;
}

// A custom added in a new book saves on the locale's base, and one added to a book holding loaded customs follows
// them, as Mac Excel's ja-JP and en-US saves do in both formats.
TEST(BuiltinNumFmtSave, AnAddedCustomIsNumberedAfterTheLoadedOnes) {
  ExpectBothFormats(BookWithCustoms(mac_365_ja_jp_profile(), {}, "0\\.0"), {{176U, "0\\.0"}});
  ExpectBothFormats(BookWithCustoms(mac_365_en_us_profile(), {}, "0\\.0"), {{164U, "0\\.0"}});
  ExpectBothFormats(BookWithCustoms(mac_365_ja_jp_profile(), {"0.000", "0.0000"}, "0\\.0"),
                    {{176U, "0.000"}, {177U, "0.0000"}, {178U, "0\\.0"}});
  ExpectBothFormats(BookWithCustoms(mac_365_en_us_profile(), {"0.000", "0.0000"}, "0\\.0"),
                    {{164U, "0.000"}, {165U, "0.0000"}, {166U, "0\\.0"}});
}

// A loaded record on a built-in id outside the declared set shows its own code, and the save keeps it at that id, so
// the reopened cell shows the same text.
TEST(BuiltinNumFmtSave, LoadedCodeOnShortDateIdSurvivesSave) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  StylesTable& styles = wb.mutable_styles();
  styles.num_fmt_strings.emplace_back("yyyy-mm-dd");
  styles.num_fmts.push_back(NumFmtRecord{14U, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), true});
  CellXf xf;
  xf.num_fmt_id = 14U;
  xf.apply_number_format = true;
  const std::uint32_t index = intern_cell_xf(styles, xf);
  ASSERT_TRUE(wb.set_cell_value(0, 1, 0, Value::number(45355.0)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0, 1, 0, index).has_value());
  ASSERT_EQ(text_format::format_cell_for_display(wb, wb.sheet(0), 1, 0).text, "2024-03-04");

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  auto from_xlsx = read_ooxml(ByteSpan{xlsx.value().data(), xlsx.value().size()});
  ASSERT_TRUE(from_xlsx.has_value()) << from_xlsx.error().message();
  const Workbook& reopened_xlsx = from_xlsx.value().workbook;
  EXPECT_EQ(text_format::format_cell_for_display(reopened_xlsx, reopened_xlsx.sheet(0), 1, 0).text, "2024-03-04");

  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  auto from_xlsb = read_xlsb(ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(from_xlsb.has_value()) << from_xlsb.error().message();
  const Workbook& reopened_xlsb = from_xlsb.value().workbook;
  EXPECT_EQ(text_format::format_cell_for_display(reopened_xlsb, reopened_xlsb.sheet(0), 1, 0).text, "2024-03-04");
}

TEST(BuiltinNumFmtSave, OtherBuiltinIdsStayBare) {
  StylesTable table;
  table.num_fmt_strings = {"0.00%", "\"$\"#,##0"};
  table.num_fmts = {NumFmtRecord{14U, 0U}, NumFmtRecord{5U, 1U}};
  const std::string xml = write_styles(table);
  EXPECT_EQ(xml.find("numFmtId=\"14\" formatCode"), std::string::npos);
  EXPECT_NE(xml.find("numFmtId=\"5\" formatCode"), std::string::npos);
  std::vector<std::uint16_t> ids;
  const std::vector<std::uint8_t> bin = write_styles_bin(table).value();
  for (const tc::IndexedRecord& rec : tc::SplitPart(tc::Bytes(bin.begin(), bin.end()))) {
    if (rec.type == kBrtFmt) {
      ids.push_back(static_cast<std::uint16_t>(rec.payload[0] | (rec.payload[1] << 8U)));
    }
  }
  EXPECT_EQ(ids, (std::vector<std::uint16_t>{5U}));
}

tc::Bytes SaveFixture(const std::string& name) {
  return tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/num_fmt_save/" + name);
}

Workbook ReadAs(const tc::Bytes& bytes, bool xlsb, ExcelProfile profile) {
  ReadOptions options;
  options.profile = profile;
  if (xlsb) {
    auto read = read_xlsb(ByteSpan{bytes.data(), bytes.size()}, options);
    if (!read.has_value()) {
      ADD_FAILURE() << read.error().message();
      return Workbook::create_for_profile(profile);
    }
    return std::move(read.value().workbook);
  }
  auto read = read_ooxml(ByteSpan{bytes.data(), bytes.size()}, options);
  if (!read.has_value()) {
    ADD_FAILURE() << read.error().message();
    return Workbook::create_for_profile(profile);
  }
  return std::move(read.value().workbook);
}

Workbook ReadJa(const tc::Bytes& bytes, bool xlsb) {
  return ReadAs(bytes, xlsb, mac_365_ja_jp_profile());
}

/// The number-format id of each column A cell's xf, rows 1..`rows`.
std::vector<std::uint32_t> ColumnAFormatIds(const Workbook& wb, std::uint32_t rows) {
  std::vector<std::uint32_t> out;
  for (std::uint32_t row = 0; row < rows; ++row) {
    const Cell* cell = wb.sheet(0).cell_at(row, 0);
    out.push_back(cell == nullptr ? 0U : wb.styles().cell_xfs[cell->xf_index].num_fmt_id);
  }
  return out;
}

/// The number-format id of the named style `name`'s xf, or 0xFFFFFFFF when the book has no such style.
std::uint32_t NamedStyleFormatId(const Workbook& wb, const std::string& name) {
  const StylesTable& styles = wb.styles();
  for (const CellStyleRecord& style : styles.cell_styles) {
    if (style.name == name && style.xf_id < styles.cell_style_xfs.size()) {
      return styles.cell_style_xfs[style.xf_id].num_fmt_id;
    }
  }
  return 0xFFFFFFFFU;
}

/// Our save of `<stem>.xlsx` loaded under `profile` equals Excel's save of it (`<excel_stem>.xlsx` / `.xlsb`) in both
/// formats: the records, and the id each cell is on.
void ExpectExcelsSave(const std::string& stem, const std::string& excel_stem, std::uint32_t rows,
                      ExcelProfile profile = mac_365_ja_jp_profile()) {
  const auto read = [profile](const tc::Bytes& bytes, bool xlsb) { return ReadAs(bytes, xlsb, profile); };
  const Workbook wb = read(SaveFixture(stem + ".xlsx"), false);
  const tc::Bytes excel_xlsx = SaveFixture(excel_stem + ".xlsx");
  const tc::Bytes excel_xlsb = SaveFixture(excel_stem + ".xlsb");
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  EXPECT_EQ(XmlFormatsOf(xlsx.value()), XmlFormatsOf(excel_xlsx));
  EXPECT_EQ(BinFormatPairsOf(xlsb.value()), BinFormatPairsOf(excel_xlsb));
  const std::vector<std::uint32_t> excel_ids = ColumnAFormatIds(read(excel_xlsx, false), rows);
  EXPECT_EQ(ColumnAFormatIds(read(xlsx.value(), false), rows), excel_ids);
  EXPECT_EQ(ColumnAFormatIds(read(xlsb.value(), true), rows), excel_ids);
  EXPECT_EQ(ColumnAFormatIds(read(excel_xlsb, true), rows), excel_ids);
}

// Customs renumbered from 176 in load order, literals escaped, and codes equal to the locale's rendering of a
// built-in moved to it, as Excel's ja-JP save does.
TEST(BuiltinNumFmtSave, CustomCodesSaveAsExcelSavesThem) {
  ExpectExcelsSave("custom_codes", "custom_codes_excel", 25U);
}

// Built-in ids carrying another code become customs or the built-in with that code; an unused one is dropped.
TEST(BuiltinNumFmtSave, BuiltinRecordsSaveAsExcelSavesThem) {
  ExpectExcelsSave("builtin_records", "builtin_records_excel", 5U);
}

// Customs above the base with gaps compact to the locale's base in load order; an unused one takes an id and is not
// saved; codes equal once escaped share the first one's id; a built-in's code takes no id.
TEST(BuiltinNumFmtSave, LoadOrderRenumberingPerLocale) {
  ExpectExcelsSave("load_order", "load_order_ja_JP_excel", 12U);
  ExpectExcelsSave("load_order", "load_order_en_US_excel", 12U, mac_365_en_us_profile());
  ExpectExcelsSave("load_order", "load_order_th_TH_excel", 12U, ExcelProfile{ExcelHost::kMac365, ExcelLocale::kThTH});
}

/// The number-format id of every cell xf of `wb`, in order.
std::vector<std::uint32_t> CellXfFormatIds(const Workbook& wb) {
  std::vector<std::uint32_t> out;
  for (const CellXf& xf : wb.styles().cell_xfs) {
    out.push_back(xf.num_fmt_id);
  }
  return out;
}

// A cell xf on a built-in id with no record is saved on the id Excel writes for it in the locale (ja-JP and zh-CN
// apart on 52 and 53), and xfs that then write alike fold into the first one's slot, in both formats.
TEST(BuiltinNumFmtSave, BuiltinAliasIdsSaveAsExcelSavesThem) {
  const std::pair<const char*, ExcelProfile> cases[] = {
      {"builtin_alias_ids_ja_JP_excel", mac_365_ja_jp_profile()},
      {"builtin_alias_ids_zh_CN_excel", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN}},
      {"builtin_alias_ids_en_US_excel", mac_365_en_us_profile()},
      {"builtin_alias_ids_th_TH_excel", ExcelProfile{ExcelHost::kMac365, ExcelLocale::kThTH}},
  };
  for (const auto& [excel_stem, profile] : cases) {
    SCOPED_TRACE(excel_stem);
    ExpectExcelsSave("builtin_alias_ids", excel_stem, 82U, profile);
    const Workbook wb = ReadAs(SaveFixture("builtin_alias_ids.xlsx"), false, profile);
    auto xlsx = write_ooxml(wb);
    ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
    auto xlsb = write_xlsb(wb);
    ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
    const std::string excel = std::string(excel_stem);
    EXPECT_EQ(CellXfFormatIds(ReadAs(xlsx.value(), false, profile)),
              CellXfFormatIds(ReadAs(SaveFixture(excel + ".xlsx"), false, profile)));
    EXPECT_EQ(CellXfFormatIds(ReadAs(xlsb.value(), true, profile)),
              CellXfFormatIds(ReadAs(SaveFixture(excel + ".xlsb"), true, profile)));
  }
}

TEST(BuiltinNumFmtSave, EscapesTheLiteralsExcelEscapes) {
  EXPECT_EQ(escape_num_fmt_literals("yyyy-mm-dd", ExcelLocale::kEnUS), "yyyy\\-mm\\-dd");
  EXPECT_EQ(escape_num_fmt_literals("ge.m.d", ExcelLocale::kEnUS), "ge\\.m\\.d");
  EXPECT_EQ(escape_num_fmt_literals("mm:ss.0", ExcelLocale::kEnUS), "mm:ss.0");
  EXPECT_EQ(escape_num_fmt_literals("#,##0 ;(#,##0)", ExcelLocale::kEnUS), "#,##0\\ ;\\(#,##0\\)");
  EXPECT_EQ(escape_num_fmt_literals("0_);(0)", ExcelLocale::kEnUS), "0_);\\(0\\)");
  EXPECT_EQ(escape_num_fmt_literals("#,##0.00 \"円\"", ExcelLocale::kEnUS), "#,##0.00\\ \"円\"");
  EXPECT_EQ(escape_num_fmt_literals("yyyy/m/d h:mm", ExcelLocale::kEnUS), "yyyy/m/d\\ h:mm");
  EXPECT_EQ(escape_num_fmt_literals("0.0\"kg\"", ExcelLocale::kEnUS), "0.0\"kg\"");
  EXPECT_EQ(escape_num_fmt_literals("0.000", ExcelLocale::kEnUS), "0.000");
  EXPECT_EQ(escape_num_fmt_literals("0.00E-00", ExcelLocale::kEnUS), "0.00E-00");
  EXPECT_EQ(escape_num_fmt_literals("[Red](0)", ExcelLocale::kEnUS), "[Red]\\(0\\)");
  EXPECT_EQ(escape_num_fmt_literals("$#,##0", ExcelLocale::kEnUS), "\\$#,##0");
  EXPECT_EQ(escape_num_fmt_literals("+0.0;-0.0", ExcelLocale::kEnUS), "\\+0.0;\\-0.0");
  EXPECT_EQ(escape_num_fmt_literals("€#,##0.00", ExcelLocale::kEnUS), "\\€#,##0.00");
  EXPECT_EQ(escape_num_fmt_literals("0.00E+00", ExcelLocale::kEnUS), "0.00E+00");
  EXPECT_EQ(escape_num_fmt_literals("£#,##0", ExcelLocale::kEnUS), "\\£#,##0");
  EXPECT_EQ(escape_num_fmt_literals("¥#,##0", ExcelLocale::kEnUS), "\\¥#,##0");
  EXPECT_EQ(escape_num_fmt_literals("~0.0", ExcelLocale::kEnUS), "\\~0.0");
  EXPECT_EQ(escape_num_fmt_literals("%0.0", ExcelLocale::kEnUS), "%0.0");
  EXPECT_EQ(escape_num_fmt_literals("0.0 %", ExcelLocale::kEnUS), "0.0\\ %");
  EXPECT_EQ(escape_num_fmt_literals("0.0x", ExcelLocale::kEnUS), "0.0\\x");
  // Punctuation with no meaning saves escaped in each kind of section; a condition's brackets keep it.
  for (const char c : std::string_view("&'<=>]^`{|}:")) {
    SCOPED_TRACE(c);
    EXPECT_EQ(escape_num_fmt_literals(std::string("0") + c, ExcelLocale::kJaJP), std::string("0\\") + c);
    EXPECT_EQ(escape_num_fmt_literals(std::string("0") + c, ExcelLocale::kEnUS), std::string("0\\") + c);
  }
  EXPECT_EQ(escape_num_fmt_literals("[>=100]0;0", ExcelLocale::kEnUS), "[>=100]0;0");
  for (const char c : std::string_view("&<=>^{|}")) {
    SCOPED_TRACE(c);
    EXPECT_EQ(escape_num_fmt_literals(std::string("yyyy") + c, ExcelLocale::kEnUS), std::string("yyyy\\") + c);
  }
  for (const char c : std::string_view("&<^{")) {
    SCOPED_TRACE(c);
    EXPECT_EQ(escape_num_fmt_literals(std::string("0;0;0;@") + c, ExcelLocale::kEnUS), std::string("0;0;0;@\\") + c);
  }
  EXPECT_EQ(escape_num_fmt_literals("0.000E+00", ExcelLocale::kEnUS), "0.000E+00");
  // A code ending in an escape character keeps its last section.
  EXPECT_EQ(escape_num_fmt_literals("0\\", ExcelLocale::kEnUS), "0\\");
  EXPECT_EQ(escape_num_fmt_literals("0;0_", ExcelLocale::kEnUS), "0;0_");
  for (const char* escaped : {"yyyy\\-mm\\-dd", "#,##0\\ ;\\(#,##0\\)", "_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ ",
                              "\"$\"#,##0_);\\(\"$\"#,##0\\)"}) {
    EXPECT_EQ(escape_num_fmt_literals(escaped, ExcelLocale::kEnUS), escaped);
  }
}

// A comma that opens a number section or follows a quoted or escaped literal is saved `\,`; one after a digit
// placeholder is saved bare, as Excel saves them.
TEST(BuiltinNumFmtSave, EscapesALiteralComma) {
  const std::vector<std::pair<std::string, std::string>> rows = {
      {",0", "\\,0"},
      {",##0", "\\,##0"},
      {"\"x\",##0", "\"x\"\\,##0"},
      {"\\#,##0", "\\#\\,##0"},
      {"\"#\",##0", "\"#\"\\,##0"},
      {"0;\"x\",##0", "0;\"x\"\\,##0"},
      {"\\#,\"a\"", "\\#\\,\"a\""},
      {"0\"x\",0", "0\"x\"\\,0"},
      {"\\#,##0;\\-#,##0", "\\#\\,##0;\\-#,##0"},
      {"#,##0", "#,##0"},
      {"0,", "0,"},
      {"0,,", "0,,"},
  };
  for (const ExcelLocale locale : {ExcelLocale::kJaJP, ExcelLocale::kEnUS}) {
    for (const auto& [typed, saved] : rows) {
      EXPECT_EQ(escape_num_fmt_literals(typed, locale), saved) << typed;
    }
  }
}

// Forms Excel's save adds to a code as typed, each on its measured rows: `,` in a date or text section, `:` leading a
// date section or in the text section, `%` after General, `x` after `!` in a date section, a digit after a `0`, and a
// text section of General alone dropped. `A/P` and `aaa` make a date section, so their letters stay bare.
TEST(BuiltinNumFmtSave, EscapesTheFormsExcelAddsToATypedCode) {
  const std::vector<std::pair<std::string, std::string>> rows = {{"d,", "d\\,"},
                                                                 {",d", "\\,d"},
                                                                 {"m,d", "m\\,d"},
                                                                 {"yyyy,", "yyyy\\,"},
                                                                 {"s,", "s\\,"},
                                                                 {":d", "\\:d"},
                                                                 {"d:", "d:"},
                                                                 {"0;0;0;,", "0;0;0;\\,"},
                                                                 {"0;0;0;:", "0;0;0;\\:"},
                                                                 {"General%", "General\\%"},
                                                                 {"0;0;0;General", "0;0;0"},
                                                                 {"d!x", "d\\!\\x"},
                                                                 {"0!x", "0\\!\\x"},
                                                                 {"0A/P", "0A/P"},
                                                                 {"aaa", "aaa"},
                                                                 {"0AM/PM", "0AM/PM"},
                                                                 {"d;d;d;@", "d;d;d;@"},
                                                                 {"General;d", "General;d"},
                                                                 {"h:mm:ss.00", "h:mm:ss.00"},
                                                                 {"0\\d", "0\\d"}};
  for (const ExcelLocale locale : {ExcelLocale::kEnUS, ExcelLocale::kJaJP}) {
    for (const auto& [typed, saved] : rows) {
      EXPECT_EQ(escape_num_fmt_literals(typed, locale), saved) << typed;
      EXPECT_EQ(escape_num_fmt_literals(saved, locale), saved) << saved;
    }
  }
  // A full-width digit after `0` narrows on entry under ja-JP and is then escaped; en-US keeps it, escaped.
  EXPECT_EQ(escape_num_fmt_literals("01", ExcelLocale::kJaJP), "0\\1");
  EXPECT_EQ(escape_num_fmt_literals("09", ExcelLocale::kZhCN), "0\\9");
  EXPECT_EQ(escape_num_fmt_literals("0\xEF\xBC\x91", ExcelLocale::kEnUS), "0\\\xEF\xBC\x91");
  // Digits elsewhere stay as they are.
  for (const char* code : {"?/10", "0.00E+01", "0.01", "00", "[Red]01", "[Black]01", "\"x\"01", "0\\e1"}) {
    EXPECT_EQ(escape_num_fmt_literals(code, ExcelLocale::kEnUS), code);
  }
}

// A retained styles part keeps every record but a custom BrtFmt whose code the save escapes; that one is rewritten on
// its own id.
TEST(BuiltinNumFmtSave, RetainedStylesPartEscapesItsCustomCodesInPlace) {
  const auto fmt = [](std::uint16_t id, std::string_view code) {
    std::vector<std::uint8_t> payload;
    emit_u16(payload, id);
    emit_xlwidestring(payload, code);
    std::vector<std::uint8_t> out;
    emit_record(out, kBrtFmt, payload);
    return out;
  };
  std::vector<std::uint8_t> unknown;
  emit_record(unknown, 0x0FA0U, std::vector<std::uint8_t>{1U, 2U, 3U});
  const auto join = [](std::initializer_list<std::vector<std::uint8_t>> parts) {
    std::vector<std::uint8_t> out;
    for (const std::vector<std::uint8_t>& part : parts) {
      out.insert(out.end(), part.begin(), part.end());
    }
    return out;
  };
  const std::vector<std::uint8_t> raw =
      join({fmt(164U, "0.00d"), fmt(5U, "#,##0 ;(#,##0)"), unknown, fmt(165U, "0.000")});
  EXPECT_EQ(escape_styles_bin_num_fmts(raw, ExcelLocale::kEnUS),
            join({fmt(164U, "0\\.00d"), fmt(5U, "#,##0 ;(#,##0)"), unknown, fmt(165U, "0.000")}));
  const std::vector<std::uint8_t> kept = join({fmt(164U, "0\\.00d"), unknown});
  EXPECT_EQ(escape_styles_bin_num_fmts(kept, ExcelLocale::kEnUS), kept);

  // A dxf's code on a custom id is escaped with its property re-sized; its other properties and a dxf on a built-in
  // id are kept.
  const auto dxf = [](std::uint16_t id, std::string_view code) {
    std::vector<std::uint8_t> payload;
    emit_u16(payload, 0U);
    emit_u16(payload, 0U);
    emit_u16(payload, 3U);
    emit_u16(payload, kDxfPropFontSize);
    emit_u16(payload, 8U);
    emit_u32(payload, 220U);
    emit_u16(payload, kDxfPropNumFmtId);
    emit_u16(payload, 6U);
    emit_u16(payload, id);
    emit_u16(payload, kDxfPropNumFmtCode);
    emit_u16(payload, static_cast<std::uint16_t>(6U + 2U * code.size()));
    emit_u16(payload, static_cast<std::uint16_t>(code.size()));
    for (const char c : code) {
      emit_u16(payload, static_cast<std::uint16_t>(c));
    }
    std::vector<std::uint8_t> out;
    emit_record(out, kBrtDxf, payload);
    return out;
  };
  const std::vector<std::uint8_t> with_dxfs = join({fmt(164U, "0.00d"), dxf(164U, "0.00d"), dxf(5U, "0.00d")});
  EXPECT_EQ(escape_styles_bin_num_fmts(with_dxfs, ExcelLocale::kEnUS),
            join({fmt(164U, "0\\.00d"), dxf(164U, "0\\.00d"), dxf(5U, "0.00d")}));
}

// Record, cell-xf and cell orders all differ; unused customs come first and last; a code ja-JP renders as built-in 22
// sits between customs; three codes equal once escaped are apart; one custom only named style S1 uses. Excel
// renumbers that one in load order like the others and its named-style xf follows it.
TEST(BuiltinNumFmtSave, DistinctOrdersSaveAsExcelSavesThem) {
  ExpectExcelsSave("distinct_orders", "distinct_orders_excel", 8U);
  const Workbook excel = ReadJa(SaveFixture("distinct_orders_excel.xlsx"), false);
  const Workbook wb = ReadJa(SaveFixture("distinct_orders.xlsx"), false);
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  const std::uint32_t excel_id = NamedStyleFormatId(excel, "S1");
  EXPECT_EQ(excel_id, 182U);
  EXPECT_EQ(NamedStyleFormatId(ReadJa(SaveFixture("distinct_orders_excel.xlsb"), true), "S1"), excel_id);
  EXPECT_EQ(NamedStyleFormatId(ReadJa(xlsx.value(), false), "S1"), excel_id);
  EXPECT_EQ(NamedStyleFormatId(ReadJa(xlsb.value(), true), "S1"), excel_id);
}

// A custom the API added is renumbered from the locale's base with its literals escaped, and not folded onto the
// built-in whose code it equals once escaped: only a record read from a file is folded.
TEST(BuiltinNumFmtSave, ApiAddedCustomIsRenumberedWithItsLiteralsEscaped) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  StylesTable& styles = wb.mutable_styles();
  styles.num_fmt_strings.emplace_back("yyyy/m/d h:mm");
  styles.num_fmts.push_back(NumFmtRecord{200U, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U)});
  CellXf xf;
  xf.num_fmt_id = 200U;
  xf.apply_number_format = true;
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0, 0, 0, intern_cell_xf(styles, xf)).has_value());
  ExpectBothFormats(wb, {{176U, "yyyy/m/d\\ h:mm"}});
}

// A book whose pivots may name a format id keeps every record's id, a loaded custom's code escaped on it, and a dxf's.
TEST(BuiltinNumFmtSave, BookKeepingEveryIdEscapesCodesOnTheirIds) {
  Workbook wb = Workbook::create_for_profile(mac_365_en_us_profile());
  wb.set_passthrough_parts({PassthroughPart("xl/pivotCache/pivotCacheDefinition1.xml", "application/xml", {})});
  StylesTable& styles = wb.mutable_styles();
  styles.num_fmt_strings.emplace_back("d,");
  styles.num_fmts.push_back(NumFmtRecord{200U, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), true});
  CellXf xf;
  xf.num_fmt_id = 200U;
  xf.apply_number_format = true;
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0, 0, 0, intern_cell_xf(styles, xf)).has_value());
  DifferentialFormat dxf;
  dxf.has_num_fmt = true;
  dxf.num_fmt_loaded = true;
  dxf.num_fmt_id = 240U;
  dxf.num_fmt_code = "General%";
  styles.dxfs.push_back(dxf);
  NumFmtSavePlan plan(wb);
  plan.declare_records(wb, nullptr);
  bool found = false;
  for (const NumFmtSavePlan::Record& record : plan.records()) {
    if (record.id == 200U) {
      EXPECT_EQ(record.code, "d\\,");
      found = true;
    }
  }
  EXPECT_TRUE(found);
  const NumFmtSavePlan::Record saved = plan.dxf_num_fmt(0U, styles.dxfs[0]);
  EXPECT_EQ(saved.id, 240U);
  EXPECT_EQ(saved.code, "General\\%");
}

// Customs whose codes differ only by escaping are saved as one.
TEST(BuiltinNumFmtSave, CustomsEqualOnceEscapedShareOneId) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  StylesTable& styles = wb.mutable_styles();
  for (const auto& [id, code] :
       std::vector<std::pair<std::uint16_t, std::string>>{{190U, "yyyy-mm-dd"}, {200U, "yyyy\\-mm\\-dd"}}) {
    styles.num_fmt_strings.push_back(code);
    styles.num_fmts.push_back(NumFmtRecord{id, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), true});
  }
  std::uint32_t row = 0;
  for (const std::uint16_t id : {std::uint16_t{200}, std::uint16_t{190}}) {
    CellXf xf;
    xf.num_fmt_id = id;
    xf.apply_number_format = true;
    ASSERT_TRUE(wb.set_cell_value(0, row, 0, Value::number(1.0)).has_value());
    ASSERT_TRUE(wb.set_cell_xf_index(0, row, 0, intern_cell_xf(styles, xf)).has_value());
    ++row;
  }
  ExpectBothFormats(wb, {{176U, "yyyy\\-mm\\-dd"}});
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  EXPECT_EQ(ColumnAFormatIds(ReadJa(xlsx.value(), false), 2U), (std::vector<std::uint32_t>{176U, 176U}));
}

/// The numFmtId of each `<cellXfs>` entry of a package's styles part, in order.
std::vector<std::uint32_t> XmlCellXfFormatIdsOf(const tc::Bytes& package) {
  std::vector<std::uint32_t> out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/styles.xml");
  EXPECT_TRUE(part.has_value());
  if (!part) {
    return out;
  }
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_buffer(part->data(), part->size()));
  for (const pugi::xml_node xf : doc.child("styleSheet").child("cellXfs").children("xf")) {
    out.push_back(xf.attribute("numFmtId").as_uint());
  }
  return out;
}

// Customs equal to ja-JP's codes for 5 and 41 fold onto those ids, whose records are written; the two cell xfs that
// fold onto 5 merge into the first; id 5 with another locale's code, held only by named style S2, becomes a custom;
// `$`, `+` and `€` are escaped, as Excel's ja-JP save does.
TEST(BuiltinNumFmtSave, FoldsMergesAndEscapesAsExcelSavesThem) {
  ExpectExcelsSave("customs_and_dxfs", "customs_and_dxfs_excel", 9U);
  const tc::Bytes excel_xlsx = SaveFixture("customs_and_dxfs_excel.xlsx");
  const Workbook wb = ReadJa(SaveFixture("customs_and_dxfs.xlsx"), false);
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  EXPECT_EQ(XmlCellXfFormatIdsOf(xlsx.value()), XmlCellXfFormatIdsOf(excel_xlsx));
  EXPECT_EQ(ReadJa(xlsb.value(), true).styles().cell_xfs.size(), ReadJa(excel_xlsx, false).styles().cell_xfs.size());
  const std::uint32_t excel_id = NamedStyleFormatId(ReadJa(excel_xlsx, false), "S2");
  EXPECT_EQ(excel_id, 182U);
  EXPECT_EQ(NamedStyleFormatId(ReadJa(xlsx.value(), false), "S2"), excel_id);
  EXPECT_EQ(NamedStyleFormatId(ReadJa(xlsb.value(), true), "S2"), excel_id);
}

/// The number format of each dxf, in saved order: (id, code), or (0, "") for a dxf with none.
std::vector<std::pair<std::uint32_t, std::string>> DxfFormatsOf(const Workbook& wb) {
  std::vector<std::pair<std::uint32_t, std::string>> out;
  for (const DifferentialFormat& dxf : wb.styles().dxfs) {
    out.emplace_back(dxf.has_num_fmt ? dxf.num_fmt_id : 0U, dxf.has_num_fmt ? dxf.num_fmt_code : std::string());
  }
  return out;
}

// Two conditional-format dxfs carry their own number formats on ids 240 and 177 while the cell customs renumber from
// 176 with unused ones taking ids. Each dxf format takes the next id after the customs in dxf order, its literals
// escaped, so no dxf shares an id with a cell custom, as Excel's ja-JP save does.
TEST(BuiltinNumFmtSave, DxfFormatsTakeIdsAfterTheCustoms) {
  const Workbook wb = ReadJa(SaveFixture("customs_and_dxfs.xlsx"), false);
  const auto excel = DxfFormatsOf(ReadJa(SaveFixture("customs_and_dxfs_excel.xlsx"), false));
  ASSERT_EQ(excel, (std::vector<std::pair<std::uint32_t, std::string>>{{185U, "yyyy\\-mm\\-dd"}, {184U, "0.0\"d\""}}));
  EXPECT_EQ(DxfFormatsOf(ReadJa(SaveFixture("customs_and_dxfs_excel.xlsb"), true)), excel);
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  EXPECT_EQ(DxfFormatsOf(ReadJa(xlsx.value(), false)), excel);
  EXPECT_EQ(DxfFormatsOf(ReadJa(xlsb.value(), true)), excel);
}

using SavedDxfs = std::vector<std::pair<std::uint32_t, std::string>>;

/// The id and code each dxf number format, read from a file with `codes`, is saved with under `profile`.
SavedDxfs SaveDxfCodes(ExcelProfile profile, const std::vector<std::string>& codes) {
  Workbook wb = Workbook::create_for_profile(profile);
  StylesTable& styles = wb.mutable_styles();
  std::uint16_t id = 240U;
  for (const std::string& code : codes) {
    DifferentialFormat dxf;
    dxf.has_num_fmt = true;
    dxf.num_fmt_loaded = true;
    dxf.num_fmt_id = id++;
    dxf.num_fmt_code = code;
    styles.dxfs.push_back(dxf);
  }
  NumFmtSavePlan plan(wb);
  plan.declare_records(wb, nullptr);
  SavedDxfs saved;
  for (std::size_t d = 0; d < styles.dxfs.size(); ++d) {
    const NumFmtSavePlan::Record record = plan.dxf_num_fmt(d, styles.dxfs[d]);
    saved.emplace_back(record.id, record.code);
  }
  return saved;
}

// A dxf code read from a file that equals an entry of the format list is saved on that entry's position with its code
// escaped, as Excel's ja-JP and en-US saves do; the list is shared and each entry reads the locale's code.
TEST(BuiltinNumFmtSave, DxfCodeOnTheFormatListTakesItsPosition) {
  EXPECT_EQ(SaveDxfCodes(mac_365_ja_jp_profile(), {"0.00", "0%", "#,##0", "yyyy/m/d", "General", "d-mmm-yy", "mm:ss.0",
                                                   "\\$#,##0_);\\(\\$#,##0\\)", "m/d/yy", "[$-411]ge.m.d", "0.0\\x"}),
            (SavedDxfs{{2U, "0.00"},
                       {13U, "0%"},
                       {3U, "#,##0"},
                       {19U, "yyyy/m/d"},
                       {0U, "General"},
                       {20U, "d\\-mmm\\-yy"},
                       {29U, "mm:ss.0"},
                       {36U, "\\$#,##0_);\\(\\$#,##0\\)"},
                       {40U, "m/d/yy"},
                       {44U, "[$-411]ge\\.m\\.d"},
                       {176U, "0.0\\x"}}));
  EXPECT_EQ(
      SaveDxfCodes(mac_365_en_us_profile(), {"#,##0_);(#,##0)", "h:mm AM/PM", "mm:ss.0", "\\$#,##0_);\\(\\$#,##0\\)"}),
      (SavedDxfs{
          {5U, "#,##0_);\\(#,##0\\)"}, {23U, "h:mm\\ AM/PM"}, {29U, "mm:ss.0"}, {164U, "\\$#,##0_);\\(\\$#,##0\\)"}}));
}

// A custom read from a file whose code ja-JP renders for several built-in ids is saved on the highest of them, as
// Excel's ja-JP save does.
TEST(BuiltinNumFmtSave, CustomEqualToSeveralBuiltInsFoldsToTheHighest) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  StylesTable& styles = wb.mutable_styles();
  const std::vector<std::pair<std::uint16_t, std::string>> codes{{200U, "[$-411]ggge\"年\"m\"月\"d\"日\""},
                                                                 {201U, "yyyy\"年\"m\"月\""},
                                                                 {202U, "m\"月\"d\"日\""},
                                                                 {203U, "h\"時\"mm\"分\""},
                                                                 {204U, "yyyy\\年m\\月"}};
  std::uint32_t row = 0;
  for (const auto& [custom, code] : codes) {
    styles.num_fmt_strings.push_back(code);
    styles.num_fmts.push_back(
        NumFmtRecord{custom, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), true});
    CellXf xf;
    xf.num_fmt_id = custom;
    xf.apply_number_format = true;
    ASSERT_TRUE(wb.set_cell_value(0, row, 0, Value::number(1.0)).has_value());
    ASSERT_TRUE(wb.set_cell_xf_index(0, row, 0, intern_cell_xf(styles, xf)).has_value());
    ++row;
  }
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  EXPECT_EQ(ColumnAFormatIds(ReadJa(xlsx.value(), false), 5U), (std::vector<std::uint32_t>{58U, 55U, 56U, 32U, 55U}));
}

// A custom read from a file whose code en-US renders for built-in 37 or 38 is saved on that id, as Excel's en-US save
// does.
TEST(BuiltinNumFmtSave, EnUsCustomEqualToABuiltInFolds) {
  Workbook wb = Workbook::create_for_profile(mac_365_en_us_profile());
  StylesTable& styles = wb.mutable_styles();
  std::uint32_t row = 0;
  for (const char* code : {"#,##0_);(#,##0)", "#,##0_);[Red](#,##0)"}) {
    styles.num_fmt_strings.emplace_back(code);
    const auto custom = static_cast<std::uint16_t>(200U + row);
    styles.num_fmts.push_back(
        NumFmtRecord{custom, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), true});
    CellXf xf;
    xf.num_fmt_id = custom;
    xf.apply_number_format = true;
    ASSERT_TRUE(wb.set_cell_value(0, row, 0, Value::number(1.0)).has_value());
    ASSERT_TRUE(wb.set_cell_xf_index(0, row, 0, intern_cell_xf(styles, xf)).has_value());
    ++row;
  }
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  EXPECT_EQ(ColumnAFormatIds(ReadAs(xlsx.value(), false, mac_365_en_us_profile()), 2U),
            (std::vector<std::uint32_t>{37U, 38U}));
}

// A bare non-ASCII literal is quoted one character at a time under ja-JP, a quoted run kept whole, and escaped one
// character at a time under en-US and the other non-ja-like locales.
TEST(BuiltinNumFmtSave, BareNonAsciiLiteralFollowsTheLocale) {
  EXPECT_EQ(escape_num_fmt_literals("d日", ExcelLocale::kJaJP), "d\"日\"");
  EXPECT_EQ(escape_num_fmt_literals("yyyy年m月d日 h時mm分", ExcelLocale::kJaJP),
            "yyyy\"年\"m\"月\"d\"日\"\\ h\"時\"mm\"分\"");
  EXPECT_EQ(escape_num_fmt_literals("yyyy年度", ExcelLocale::kJaJP), "yyyy\"年\"\"度\"");
  EXPECT_EQ(escape_num_fmt_literals("0円です", ExcelLocale::kJaJP), "0\"円\"\"で\"\"す\"");
  EXPECT_EQ(escape_num_fmt_literals("yyyy\"年度\"", ExcelLocale::kJaJP), "yyyy\"年度\"");
  EXPECT_EQ(escape_num_fmt_literals("0!0", ExcelLocale::kJaJP), "0\\!0");
  EXPECT_EQ(escape_num_fmt_literals("yyyy年m月d日", ExcelLocale::kEnUS), "yyyy\\年m\\月d\\日");
  EXPECT_EQ(escape_num_fmt_literals("h時mm分", ExcelLocale::kEnUS), "h\\時mm\\分");
  EXPECT_EQ(escape_num_fmt_literals("0円", ExcelLocale::kEnUS), "0\\円");
  EXPECT_EQ(escape_num_fmt_literals("yyyy年", ExcelLocale::kFrFR), "yyyy\\年");
}

// Each measured character takes its locale's saved form: quoted, escaped or bare.
TEST(BuiltinNumFmtSave, MeasuredLiteralTakesItsLocalesForm) {
  struct Row {
    ExcelLocale locale;
    const char* code;
    const char* saved;
  };
  const Row rows[] = {
      {ExcelLocale::kJaJP, "0α", "0\\α"},         {ExcelLocale::kJaJP, "0あ", "0\"あ\""},
      {ExcelLocale::kJaJP, "0ｱ", "0\\ｱ"},         {ExcelLocale::kJaJP, "0￠", "0\\￠"},
      {ExcelLocale::kJaJP, "0年α", "0\"年\"\\α"}, {ExcelLocale::kZhCN, "0、", "0\"、\""},
      {ExcelLocale::kZhCN, "0―", "0\\―"},         {ExcelLocale::kKoKR, "0ㅏ", "0\"ㅏ\""},
      {ExcelLocale::kKoKR, "0‘", "0\\‘"},         {ExcelLocale::kZhTW, "0α", "0\\α"},
      {ExcelLocale::kDeDE, "0α", "0\\α"},         {ExcelLocale::kDeDE, "0ㅏ", "0\\ㅏ"},
      {ExcelLocale::kRuRU, "0年", "0\\年"},       {ExcelLocale::kEnUS, "0％", "0％"},
      {ExcelLocale::kEsMX, "0％", "0％"},         {ExcelLocale::kThTH, "0t", "0t"},
      {ExcelLocale::kThTH, "0α", "0\\α"},         {ExcelLocale::kJaJP, "0฿", "0\\฿"},
      {ExcelLocale::kEnUS, "0t", "0\\t"},
  };
  for (const Row& row : rows) {
    EXPECT_EQ(escape_num_fmt_literals(row.code, row.locale), row.saved) << row.code;
  }
}

// A character a locale narrows on entry keeps the previous form: quoted under ja-JP, escaped under en-US, bare
// elsewhere.
TEST(BuiltinNumFmtSave, NarrowedLiteralKeepsThePreviousForm) {
  EXPECT_EQ(escape_num_fmt_literals("0、", ExcelLocale::kJaJP), "0\"、\"");
  EXPECT_EQ(escape_num_fmt_literals("0‘", ExcelLocale::kZhTW), "0‘");
  EXPECT_EQ(escape_num_fmt_literals("0’", ExcelLocale::kThTH), "0’");
}

// Any other character: the ja-like locales quote it inside the ideograph, kana, hangul and full-width blocks and
// escape it elsewhere (Ext-A included), ＄ among the full-width forms; every other locale escapes it, as Excel saves
// it.
TEST(BuiltinNumFmtSave, UnlistedLiteralTakesItsBlocksForm) {
  struct Row {
    ExcelLocale locale;
    const char* code;
    const char* saved;
  };
  const Row rows[] = {
      {ExcelLocale::kJaJP, "0丁", "0\"丁\""},
      {ExcelLocale::kZhCN, "0丁", "0\"丁\""},
      {ExcelLocale::kKoKR, "0鿿", "0\"鿿\""},
      {ExcelLocale::kZhTW, "0豈", "0\"豈\""},
      {ExcelLocale::kJaJP, "0カ", "0\"カ\""},
      {ExcelLocale::kKoKR, "0각", "0\"각\""},
      {ExcelLocale::kJaJP, "0㐀", "0\\㐀"},
      {ExcelLocale::kZhTW, "0䷀", "0\\䷀"},
      {ExcelLocale::kJaJP, "0ب", "0\\ب"},
      {ExcelLocale::kZhCN, "0ה", "0\\ה"},
      {ExcelLocale::kEnUS, "0丁", "0\\丁"},
      {ExcelLocale::kDeDE, "0ب", "0\\ب"},
      {ExcelLocale::kFrFR, "0각", "0\\각"},
      {ExcelLocale::kThTH, "0ख", "0\\ख"},
      {ExcelLocale::kZhCN, "0\xF0\x9F\x98\x80", "0\\\xF0\x9F\x98\x80"},
      {ExcelLocale::kJaJP, "0＄", "0\"＄\""},
      {ExcelLocale::kZhCN, "0＄", "0\"＄\""},
      {ExcelLocale::kEnUS, "0＄", "0\\＄"},
      {ExcelLocale::kDeDE, "0＄", "0\\＄"},
  };
  for (const Row& row : rows) {
    EXPECT_EQ(escape_num_fmt_literals(row.code, row.locale), row.saved) << row.code;
  }
}

// An escaped astral literal is one character in the model; both saves write a backslash before each UTF-16 unit, as
// Excel saves it (.xlsx `\_xd83d_\_xde00_`), and both reads join them back. ja-JP and en-US escape a bare one.
TEST(BuiltinNumFmtSave, AstralLiteralIsEscapedPerUnitOnSave) {
  const std::string grin = "\xF0\x9F\x98\x80";
  EXPECT_EQ(escape_num_fmt_literals("0" + grin, ExcelLocale::kJaJP), "0\\" + grin);
  EXPECT_EQ(escape_num_fmt_literals("0" + grin, ExcelLocale::kEnUS), "0\\" + grin);
  EXPECT_EQ(
      text_format::format_value_for_display(Value::number(1.0), "0\\" + grin, false, mac_365_ja_jp_profile()).text,
      "1" + grin);

  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  StylesTable& styles = wb.mutable_styles();
  styles.num_fmt_strings.push_back("0\\" + grin);
  styles.num_fmts.push_back(NumFmtRecord{200U, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U), true});
  CellXf xf;
  xf.num_fmt_id = 200U;
  xf.apply_number_format = true;
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0, 0, 0, intern_cell_xf(styles, xf)).has_value());

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  const Formats saved = XmlFormatsOf(xlsx.value());
  ASSERT_EQ(saved.size(), 1U);
  EXPECT_EQ(saved[0].second, "0\\_xd83d_\\_xde00_");

  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  const std::vector<tc::IndexedRecord> fmts = BinFormatsOf(xlsb.value());
  ASSERT_EQ(fmts.size(), 1U);
  // ifmt 176 (the first ja-JP custom id), cch 5, then 0 \ D83D \ DE00.
  EXPECT_EQ(fmts[0].payload, (tc::Bytes{0xB0, 0x00, 0x05, 0x00, 0x00, 0x00, 0x30, 0x00, 0x5C, 0x00, 0x3D, 0xD8, 0x5C,
                                        0x00, 0x00, 0xDE}));

  for (const bool from_xlsb : {false, true}) {
    const Workbook back = ReadAs(from_xlsb ? xlsb.value() : xlsx.value(), from_xlsb, mac_365_ja_jp_profile());
    ASSERT_EQ(back.styles().num_fmt_strings.size(), 1U) << from_xlsb;
    EXPECT_EQ(back.styles().num_fmt_strings[0], "0\\" + grin) << from_xlsb;
  }
}

}  // namespace
}  // namespace formulon::io::xlsb
