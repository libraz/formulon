// Writer bytes that earlier rested on an unchecked belief about what Excel writes, each now held against an xlsb
// Excel 16.115 saved from the same source (tests/fixtures/excel/xlsb_parity/claims and sibling directories).

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/workbook_bin_reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "ptg_codec_udf_call_test_helpers.h"
#include "sheet.h"
#include "utils/error.h"
#include "workbook.h"
#include "writer_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::uint16_t kBrtBeginList = 343;
// rfxList (16), lt, idList, crwHeader, crwTotals, flags, five dxf ids, dwConnID: the fields before stName.
constexpr std::size_t kListNamesAt = 64;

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

std::string Claim(const std::string& name) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/claims/" + name;
}

std::vector<std::uint8_t> Converted(const std::string& stem) {
  auto loaded = read_ooxml(SpanOf(ReadFile(Claim(stem + "_src.xlsx"))));
  EXPECT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  if (!loaded) {
    return {};
  }
  auto written = write_xlsb_with_result(loaded.value().workbook);
  EXPECT_TRUE(static_cast<bool>(written)) << written.error().message();
  return written ? std::move(written.value().bytes) : std::vector<std::uint8_t>{};
}

std::vector<std::uint8_t> Part(const std::vector<std::uint8_t>& package, const std::string& path) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto bytes = zip.read_entry(path);
  EXPECT_TRUE(static_cast<bool>(bytes)) << path;
  return bytes ? std::move(bytes.value()) : std::vector<std::uint8_t>{};
}

/// BrtBeginList from stName through stDisplayName, which follows it.
std::vector<std::uint8_t> ListNames(const std::vector<std::uint8_t>& part) {
  for (const FramedRecord& rec : split_records(part)) {
    if (rec.type == kBrtBeginList && rec.payload.size > kListNamesAt) {
      return std::vector<std::uint8_t>(rec.payload.data + kListNamesAt, rec.payload.data + rec.payload.size);
    }
  }
  ADD_FAILURE() << "no BrtBeginList";
  return {};
}

// Excel writes stName in BrtBeginList whether or not the table's name differs from its display name.
TEST(XlsbParityClaims, TableNameIsWrittenLikeExcel) {
  const std::vector<std::uint8_t> ours = Converted("stname_diff");
  const std::vector<std::uint8_t> excel = ReadFile(Claim("stname_diff.xlsb"));
  for (const char* part : {"xl/tables/table1.bin", "xl/tables/table2.bin"}) {
    SCOPED_TRACE(part);
    EXPECT_EQ(ListNames(Part(ours, part)), ListNames(Part(excel, part)));
  }
}

// The legacy conditional-format rule records (cbFmla included: cce plus 2 per reference token, absolute or relative)
// equal Excel's.
TEST(XlsbParityClaims, LegacyCfRuleRecordsMatchExcel) {
  constexpr std::uint16_t kBrtBeginCFRule = 463;
  const auto rules = [](const std::vector<std::uint8_t>& part) {
    std::vector<std::vector<std::uint8_t>> out;
    for (const FramedRecord& rec : split_records(part)) {
      if (rec.type == kBrtBeginCFRule) {
        out.emplace_back(rec.payload.data, rec.payload.data + rec.payload.size);
      }
    }
    return out;
  };
  const auto ours = rules(Part(Converted("cbfmla_absolute"), "xl/worksheets/sheet1.bin"));
  const auto excel = rules(Part(ReadFile(Claim("cbfmla_absolute.xlsb")), "xl/worksheets/sheet1.bin"));
  ASSERT_FALSE(excel.empty());
  EXPECT_EQ(ours, excel);
}

// `[0]!LocalOnly` with no workbook-level LocalOnly reads another sheet's single-cell definition, so the legacy formula
// takes no `@` and the workbook carries no hidden SINGLE name; Excel's names part has the defined name alone.
TEST(XlsbParityClaims, SelfBookNameOfACellTakesNoImpliedIntersection) {
  auto loaded = read_ooxml(SpanOf(ReadFile(Claim("name_scope_zero_src.xlsx"))));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Cell* cell = loaded.value().workbook.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=[0]!LocalOnly");
  constexpr std::uint16_t kBrtName = 39;
  const auto names = [](const std::vector<std::uint8_t>& part) {
    std::vector<std::vector<std::uint8_t>> out;
    for (const FramedRecord& rec : split_records(part)) {
      if (rec.type == kBrtName) {
        out.emplace_back(rec.payload.data, rec.payload.data + rec.payload.size);
      }
    }
    return out;
  };
  const auto ours = names(Part(Converted("name_scope_zero"), "xl/workbook.bin"));
  const auto excel = names(Part(ReadFile(Claim("name_scope_zero.xlsb")), "xl/workbook.bin"));
  ASSERT_EQ(excel.size(), 1U);
  EXPECT_EQ(ours, excel);
}

std::size_t RuleCount(const Workbook& wb) {
  std::size_t n = 0;
  for (const auto& format : wb.sheet(0).conditional_formats()) {
    n += format.rules.size();
  }
  return n;
}

// An xlsb may carry a legacy companion block beside an x14 rule, depending on how the book was produced (a fresh
// Excel save writes none). It loads as one rule, and stays one rule through an xlsb and an xlsx save.
TEST(XlsbParityClaims, LegacyCompanionLoadsAsOneRule) {
  const std::vector<std::uint8_t> bytes =
      ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/cf_custom_icon_set.xlsb");
  auto loaded = read_xlsb(SpanOf(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& wb = loaded.value().workbook;
  ASSERT_EQ(RuleCount(wb), 1U);
  EXPECT_EQ(wb.sheet(0).conditional_formats()[0].rules[0].priority, 1);

  auto as_xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(as_xlsb));
  auto back_xlsb = read_xlsb(SpanOf(as_xlsb.value().bytes));
  ASSERT_TRUE(static_cast<bool>(back_xlsb));
  EXPECT_EQ(RuleCount(back_xlsb.value().workbook), 1U);

  auto as_xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(as_xlsx));
  auto back_xlsx = read_ooxml(SpanOf(as_xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(back_xlsx));
  EXPECT_EQ(RuleCount(back_xlsx.value().workbook), 1U);
}

// Conditional-format records of a data bar, a two-colour scale, icon sets with showValue=0 and with reverse, a custom
// icon set, and an x14 icon set beside a colour scale, converted from xlsx, equal Excel's fresh xlsb save of the same
// source.
TEST(XlsbParityClaims, CfKindsMatchExcelsFreshSave) {
  const auto cf_records = [](const std::vector<std::uint8_t>& part) {
    std::vector<std::pair<std::uint16_t, std::vector<std::uint8_t>>> out;
    for (const FramedRecord& rec : split_records(part)) {
      const bool legacy = rec.type >= 460U && rec.type <= 471U;
      const bool x14 = (rec.type >= 1046U && rec.type <= 1052U) || rec.type == 1112U || rec.type == 1135U ||
                       rec.type == 1136U || rec.type == 1155U;
      if (legacy || x14) {
        out.emplace_back(rec.type, std::vector<std::uint8_t>(rec.payload.data, rec.payload.data + rec.payload.size));
      }
    }
    return out;
  };
  for (const char* stem_text : {"../cfcompanion/databar", "../cfcompanion/colorscale", "../cfcompanion/iconset_novalue",
                                "../cfcompanion/iconset_reverse", "../cfcompanion/custom_iconset", "icon_set_x14"}) {
    SCOPED_TRACE(stem_text);
    const std::string stem = stem_text;
    const auto ours = cf_records(Part(Converted(stem), "xl/worksheets/sheet1.bin"));
    const auto excel = cf_records(Part(ReadFile(Claim(stem + ".xlsb")), "xl/worksheets/sheet1.bin"));
    ASSERT_FALSE(excel.empty());
    EXPECT_EQ(ours, excel);
  }
}

/// The records of `part` from BrtBeginCFs14 through BrtEndCFs14.
std::vector<std::pair<std::uint16_t, std::vector<std::uint8_t>>> X14CfRun(const std::vector<std::uint8_t>& part) {
  constexpr std::uint16_t kBrtBeginCFs14 = 1135;
  constexpr std::uint16_t kBrtEndCFs14 = 1136;
  std::vector<std::pair<std::uint16_t, std::vector<std::uint8_t>>> out;
  bool inside = false;
  for (const FramedRecord& rec : split_records(part)) {
    inside = inside || rec.type == kBrtBeginCFs14;
    if (inside) {
      out.emplace_back(rec.type, std::vector<std::uint8_t>(rec.payload.data, rec.payload.data + rec.payload.size));
    }
    if (rec.type == kBrtEndCFs14) {
      break;
    }
  }
  return out;
}

// The ExternSheet table equals Excel's: defined names first, then each sheet in order with its cell formulas'
// sheet-qualified references, its conditional-format rules' and validations' references (an unqualified one names the
// sheet itself), and the sheet's own range where a rule or validation reads it. A visual rule whose threshold names
// another sheet is written as standalone x14 records, and that run equals Excel's too, from the authored source and
// from Excel's own xlsb.
TEST(XlsbParityClaims, ExternSheetMatchesExcel) {
  constexpr std::uint16_t kBrtExternSheet = 362;
  const auto table = [](const std::vector<std::uint8_t>& part) {
    for (const FramedRecord& rec : split_records(part)) {
      if (rec.type == kBrtExternSheet) {
        return std::vector<std::uint8_t>(rec.payload.data, rec.payload.data + rec.payload.size);
      }
    }
    return std::vector<std::uint8_t>{};
  };
  for (const char* stem : {"above_average",
                           "cell_and_x14",
                           "cell_only",
                           "cell_self_and_x14",
                           "cell_then_name",
                           "cellis_const",
                           "cellis_ref",
                           "cellis_sheet_with_cell",
                           "cf_cross_only",
                           "colorscale_cfvo_cross",
                           "colorscale_num",
                           "databar_cfvo_cross",
                           "databar_first_cell_last",
                           "databar_num",
                           "databar_then_later_cell",
                           "databar_two_sheets",
                           "duplicates",
                           "dv_and_cf",
                           "dv_const_between",
                           "dv_const_list",
                           "dv_cross_sheet",
                           "dv_same_sheet",
                           "dv_then_databar_next_sheet",
                           "dv_third_to_second",
                           "dv_whole_cross",
                           "expr_const",
                           "iconset_cfvo_cross",
                           "iconset_cfvo_self",
                           "iconset_formula_consts",
                           "iconset_num",
                           "iconset_percent_plain",
                           "name_only",
                           "top10",
                           "x14_on_second_sheet",
                           "x14_same_sheet",
                           "x14_third_to_second"}) {
    SCOPED_TRACE(stem);
    const std::string path = std::string("../externsheet/") + stem;
    EXPECT_EQ(table(Part(Converted(path), "xl/workbook.bin")),
              table(Part(ReadFile(Claim(path + ".xlsb")), "xl/workbook.bin")));
  }
  // Cell formulas naming the third, first and second sheets in row-major order.
  EXPECT_EQ(table(Part(Converted("externsheet_order"), "xl/workbook.bin")),
            table(Part(ReadFile(Claim("externsheet_order.xlsb")), "xl/workbook.bin")));
  for (const char* stem : {"colorscale_cfvo_cross", "databar_cfvo_cross", "iconset_cfvo_cross"}) {
    SCOPED_TRACE(stem);
    const std::string path = std::string("../externsheet/") + stem;
    const std::vector<std::uint8_t> excel_file = ReadFile(Claim(path + ".xlsb"));
    const auto excel = X14CfRun(Part(excel_file, "xl/worksheets/sheet1.bin"));
    ASSERT_FALSE(excel.empty());
    EXPECT_EQ(X14CfRun(Part(Converted(path), "xl/worksheets/sheet1.bin")), excel);
    auto reloaded = read_xlsb(SpanOf(excel_file));
    ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
    auto rewritten = write_xlsb_with_result(reloaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(rewritten)) << rewritten.error().message();
    EXPECT_EQ(X14CfRun(Part(rewritten.value().bytes, "xl/worksheets/sheet1.bin")), excel);
  }
}

/// The payloads of `type` records in `part`.
std::vector<std::vector<std::uint8_t>> RecordsOf(const std::vector<std::uint8_t>& part, std::uint16_t type) {
  std::vector<std::vector<std::uint8_t>> out;
  for (const FramedRecord& rec : split_records(part)) {
    if (rec.type == type) {
      out.emplace_back(rec.payload.data, rec.payload.data + rec.payload.size);
    }
  }
  return out;
}

std::uint32_t U32At(const std::vector<std::uint8_t>& b, std::size_t at) {
  return static_cast<std::uint32_t>(b[at]) | (static_cast<std::uint32_t>(b[at + 1U]) << 8U) |
         (static_cast<std::uint32_t>(b[at + 2U]) << 16U) | (static_cast<std::uint32_t>(b[at + 3U]) << 24U);
}

// Formulas Excel evaluates as arrays (tests/fixtures/excel/xlsb_parity/arraymode): array (CSE) formulas, a defined
// name's body carrying `@`, and conditional-format formulas. Inside an array formula an argument under a parameter
// other than a value one is evaluated as an array; the formula's root is not.
constexpr std::uint16_t kBrtArrFmla = 426;
// BrtArrFmla: rfx (16 bytes) and flags (1) precede the formula.
constexpr std::size_t kArrFmlaFormulaAt = 17;
constexpr std::uint8_t kPtgName = 0x23;

constexpr std::uint16_t kNameRecord = 39;
constexpr std::uint16_t kCfRuleRecord = 463;

TEST(XlsbParityClaims, ArrayFormulasMatchExcel) {
  for (const char* stem :
       {"cse_abs_area", "cse_abs_at",    "cse_area_op", "cse_at_cell",    "cse_at_op_ctrl", "cse_at_root",
        "cse_sum_at",   "g_abs_op_root", "g_abs_root",  "g_area_op_root", "g_area_root",    "g_cell_op_sum",
        "g_if_root",    "g_index_op",    "g_len_root",  "g_max_abs",      "g_rows_op",      "g_sum_abs_cell",
        "g_sum_area",   "g_sum_if",      "g_sumproduct"}) {
    SCOPED_TRACE(stem);
    const auto ours =
        RecordsOf(Part(Converted(std::string("../arraymode/") + stem), "xl/worksheets/sheet1.bin"), kBrtArrFmla);
    const auto excel = RecordsOf(
        Part(ReadFile(Claim(std::string("../arraymode/") + stem + ".xlsb")), "xl/worksheets/sheet1.bin"), kBrtArrFmla);
    ASSERT_EQ(excel.size(), 1U);
    ASSERT_EQ(ours.size(), 1U);
    EXPECT_EQ(std::vector<std::uint8_t>(ours[0].begin() + kArrFmlaFormulaAt, ours[0].end()),
              std::vector<std::uint8_t>(excel[0].begin() + kArrFmlaFormulaAt, excel[0].end()));
  }
}

// Bodies of names carrying `@` as an operand, a reference argument and a value argument, read from Excel's xlsb and
// written back. The leading PtgName's index into the name table is masked: the two tables order the hidden SINGLE
// name differently.
TEST(XlsbParityClaims, NameBodiesWithAtMatchExcel) {
  const auto bodies = [](const std::vector<std::uint8_t>& part) {
    std::vector<std::vector<std::uint8_t>> out;
    for (std::vector<std::uint8_t> payload : RecordsOf(part, kNameRecord)) {
      // grbit (4), chKey (1), itab (4), name (XLWideString), then cce and rgce.
      const std::size_t cce_at = 4U + 1U + 4U + 4U + 2U * U32At(payload, 9U);
      const std::size_t rgce_at = cce_at + 4U;
      std::vector<std::uint8_t> rgce(payload.begin() + static_cast<std::ptrdiff_t>(rgce_at),
                                     payload.begin() + static_cast<std::ptrdiff_t>(rgce_at + U32At(payload, cce_at)));
      if (rgce.size() > 5U && rgce[0] == kPtgName) {
        std::fill(rgce.begin() + 1, rgce.begin() + 5, 0U);
        out.push_back(std::move(rgce));
      }
    }
    return out;
  };
  const std::vector<std::uint8_t> excel = ReadFile(Claim("../arraymode/name_at.xlsb"));
  auto loaded = read_xlsb(SpanOf(excel));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto written = write_xlsb_with_result(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(written));
  const auto theirs = bodies(Part(excel, "xl/workbook.bin"));
  ASSERT_EQ(theirs.size(), 4U);
  EXPECT_EQ(bodies(Part(written.value().bytes, "xl/workbook.bin")), theirs);
}

TEST(XlsbParityClaims, ConditionalFormatFormulasMatchExcel) {
  for (const char* stem : {"cf_area_op", "cf_root_op"}) {
    SCOPED_TRACE(stem);
    const auto excel =
        RecordsOf(Part(ReadFile(Claim(std::string("../arraymode/") + stem + ".xlsb")), "xl/worksheets/sheet1.bin"),
                  kCfRuleRecord);
    ASSERT_EQ(excel.size(), 1U);
    EXPECT_EQ(
        RecordsOf(Part(Converted(std::string("../arraymode/") + stem), "xl/worksheets/sheet1.bin"), kCfRuleRecord),
        excel);
  }
}

// A validation formula is a legacy one: an area under an operator inside a function is intersected, so Excel stores it
// value class.
TEST(XlsbParityClaims, ValidationFormulasMatchExcel) {
  constexpr std::uint16_t kDValRecord = 64;
  for (const char* stem : {"dv_area_op", "dv_root_op"}) {
    SCOPED_TRACE(stem);
    const std::string path = std::string("../arraymode/") + stem;
    const auto excel = RecordsOf(Part(ReadFile(Claim(path + ".xlsb")), "xl/worksheets/sheet1.bin"), kDValRecord);
    ASSERT_EQ(excel.size(), 1U);
    EXPECT_EQ(RecordsOf(Part(Converted(path), "xl/worksheets/sheet1.bin"), kDValRecord), excel);
  }
}

// A worksheet tab colour's BrtColor: an RGB colour with the palette index Excel writes beside it, and a tinted theme
// colour with its rendered value.
TEST(XlsbParityClaims, TabColorsMatchExcel) {
  constexpr std::uint16_t kBrtWsProp = 147;
  // BrtWsProp: two flag fields (u16, u8) precede the 8-byte BrtColor.
  constexpr std::size_t kColorAt = 3;
  const std::vector<std::uint8_t> ours = Converted("tab_color_kinds");
  const std::vector<std::uint8_t> excel = ReadFile(Claim("tab_color_kinds.xlsb"));
  for (const char* part : {"xl/worksheets/sheet1.bin", "xl/worksheets/sheet2.bin"}) {
    SCOPED_TRACE(part);
    const auto ours_prop = RecordsOf(Part(ours, part), kBrtWsProp);
    const auto excel_prop = RecordsOf(Part(excel, part), kBrtWsProp);
    ASSERT_EQ(ours_prop.size(), 1U);
    ASSERT_EQ(excel_prop.size(), 1U);
    ASSERT_GE(ours_prop[0].size(), kColorAt + 8U);
    ASSERT_GE(excel_prop[0].size(), kColorAt + 8U);
    EXPECT_EQ(std::vector<std::uint8_t>(ours_prop[0].begin() + kColorAt, ours_prop[0].begin() + kColorAt + 8),
              std::vector<std::uint8_t>(excel_prop[0].begin() + kColorAt, excel_prop[0].begin() + kColorAt + 8));
  }
}

// An indexed tab colour carries its palette colour beside the index, and an automatic one is written as Excel writes
// no colour; both measured from Mac Excel 16.115 .xlsb saves.
TEST(XlsbParityClaims, IndexedAndAutomaticTabColorsMatchExcel) {
  constexpr std::uint16_t kBrtWsProp = 147;
  constexpr std::size_t kColorAt = 3;
  struct Twin {
    ColorSpec color;
    std::vector<std::uint8_t> excel;
  };
  ColorSpec indexed;
  indexed.kind = ColorSpec::Kind::kIndexed;
  indexed.indexed = 10U;
  ColorSpec automatic;
  automatic.kind = ColorSpec::Kind::kAuto;
  for (const Twin& twin : {Twin{indexed, {0x03, 0x0A, 0x00, 0x00, 0xFF, 0x00, 0x00, 0xFF}},
                           Twin{automatic, {0x00, 0x40, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00}}}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.sheet(0).mutable_print_settings().tab_color = twin.color;
    auto saved = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const auto prop = RecordsOf(Part(saved.value(), "xl/worksheets/sheet1.bin"), kBrtWsProp);
    ASSERT_EQ(prop.size(), 1U);
    ASSERT_GE(prop[0].size(), kColorAt + 8U);
    EXPECT_EQ(std::vector<std::uint8_t>(prop[0].begin() + kColorAt, prop[0].begin() + kColorAt + 8), twin.excel);
  }
}

/// The `BrtName` records of a package as (itab, name), in file order.
std::vector<std::pair<std::int32_t, std::string>> NameList(const std::vector<std::uint8_t>& package) {
  std::vector<std::pair<std::int32_t, std::string>> out;
  auto decoded = DecodeWorkbookNames(Part(package, "xl/workbook.bin"));
  EXPECT_TRUE(static_cast<bool>(decoded));
  if (decoded) {
    for (const XlsbName& name : decoded.value()) {
      out.emplace_back(name.itab, name.name);
    }
  }
  return out;
}

// BrtName records follow the UI locale's collation, equal text by itab with the workbook's last: a save of Excel's
// own book under the profile it was saved in lists them as Excel did (tests/fixtures/excel/xlsb_parity/name_order).
TEST(XlsbParityClaims, NameRecordsAreOrderedLikeExcel) {
  // auto_filter_kinds orders its per-sheet `_FilterDatabase` built-ins by sheet name, not sheet index.
  for (const auto& [file, profile] :
       {std::pair<const char*, ExcelProfile>{"xlsb_parity/name_order/nmb_ja_JP.xlsb", mac_365_ja_jp_profile()},
        {"xlsb_parity/name_order/nmb_en_US.xlsb", mac_365_en_us_profile()},
        {"auto_filter_kinds.xlsb", mac_365_ja_jp_profile()}}) {
    SCOPED_TRACE(file);
    const std::vector<std::uint8_t> excel = ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + file);
    auto loaded = read_xlsb(SpanOf(excel));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    wb.set_excel_profile(profile);
    auto written = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    const auto want = NameList(excel);
    ASSERT_FALSE(want.empty());
    EXPECT_EQ(NameList(written.value().bytes), want);
  }
}

/// Each formula cell's token stream, keyed by (row, column).
std::map<std::pair<std::uint32_t, std::uint32_t>, std::vector<std::uint8_t>> CellRgces(
    const std::vector<std::uint8_t>& sheet_bin) {
  std::map<std::pair<std::uint32_t, std::uint32_t>, std::vector<std::uint8_t>> out;
  for (auto& [cell, wire] : ptg_codec_udf_call_test_support::FormulaCells(sheet_bin, __LINE__)) {
    out.emplace(cell, std::move(wire.rgce));
  }
  return out;
}

// Excel 16.118 declares `_xlfn.SINGLE` for a legacy cell formula whose `@` is implied, though the cell's tokens carry
// no SINGLE call; it declares none where no `@` is shown, for an `@` only inside a defined name, a conditional-format
// or a validation formula, or for a dynamic or CSE formula (tests/fixtures/excel/xlsb_parity/claims/single_*).
TEST(XlsbParityClaims, ImpliedIntersectionNamesMatchExcel) {
  struct Row {
    const char* stem;
    bool single;
    bool array;
  };
  const Row rows[] = {
      {"single_r1", true, false},  {"single_c1", true, false},  {"single_s2", true, false},
      {"single_s5", true, false},  {"single_s6", true, false},  {"single_q1", true, false},
      {"single_q2", true, false},  {"single_sc", true, false},  {"single_o1", true, false},
      {"single_o2", true, false},  {"single_k1", true, true},   {"single_c2", false, false},
      {"single_c3", false, false}, {"single_c4", false, false}, {"single_s1", false, false},
      {"single_s3", false, false}, {"single_s4", false, false}, {"single_d1", false, true},
      {"single_d2", false, true},  {"single_d3", false, true},
  };
  const std::pair<std::uint32_t, std::uint32_t> g2{1U, 6U};
  for (const Row& row : rows) {
    SCOPED_TRACE(row.stem);
    auto loaded = read_ooxml(SpanOf(ReadFile(Claim(std::string(row.stem) + "_src.xlsx"))));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    wb.set_excel_profile(mac_365_ja_jp_profile());
    auto written = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    const std::vector<std::uint8_t>& ours = written.value().bytes;
    const std::vector<std::uint8_t> excel = ReadFile(Claim(std::string(row.stem) + ".xlsb"));
    const auto want = NameList(excel);
    EXPECT_EQ(NameList(ours), want);
    EXPECT_EQ(std::count(want.begin(), want.end(), std::make_pair(-1, std::string("_xlfn.SINGLE"))),
              row.single ? 1 : 0);
    for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
      const std::string part = "xl/worksheets/sheet" + std::to_string(i + 1U) + ".bin";
      SCOPED_TRACE(part);
      if (!row.array) {
        EXPECT_EQ(CellRgces(Part(ours, part)), CellRgces(Part(excel, part)));
        continue;
      }
      // An array formula's name index in Excel's save is not compared here; the engine's own round trip is held.
      auto back = read_xlsb(SpanOf(ours));
      ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
      const Cell* saved = back.value().workbook.sheet(i).cell_at(g2.first, g2.second);
      const Cell* source = wb.sheet(i).cell_at(g2.first, g2.second);
      ASSERT_NE(saved, nullptr);
      ASSERT_NE(source, nullptr);
      EXPECT_EQ(saved->formula_text, source->formula_text);
    }
  }
}

// Excel 16.118 declares a hidden `_xlfn.IFERROR` wherever the book calls IFERROR (a cell, a validation, a
// conditional-format or a defined-name formula) though each call is stored by function id, and sorts it with the other
// `_xlfn.` names; a book calling neither IFERROR nor a future function declares none
// (tests/fixtures/excel/xlsb_parity/claims/xlfn_name_*). The reader keeps the record out of the defined names.
TEST(XlsbParityClaims, IferrorNameRecordMatchesExcel) {
  const auto name_records = [](const std::vector<std::uint8_t>& package) {
    const std::vector<std::uint8_t> part = Part(package, "xl/workbook.bin");
    std::vector<std::vector<std::uint8_t>> out;
    for (const FramedRecord& rec : split_records(part)) {
      if (rec.type == static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
        out.emplace_back(rec.payload.data, rec.payload.data + rec.payload.size);
      }
    }
    return out;
  };
  for (const char* stem : {"xlfn_name_dv_iferror", "xlfn_name_dv_ifna", "xlfn_name_dv_ifna_iferror", "xlfn_name_dv_abs",
                           "xlfn_name_cell_iferror", "xlfn_name_cf_iferror", "xlfn_name_name_iferror"}) {
    SCOPED_TRACE(stem);
    const std::vector<std::uint8_t> excel = ReadFile(Claim(std::string(stem) + ".xlsb"));
    auto loaded = read_xlsb(SpanOf(excel));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    for (const DefinedName& name : wb.defined_names()) {
      EXPECT_NE(name.name.rfind("_xlfn.", 0), 0U) << name.name;
    }
    wb.set_excel_profile(mac_365_ja_jp_profile());
    auto written = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    EXPECT_EQ(name_records(written.value().bytes), name_records(excel));
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
