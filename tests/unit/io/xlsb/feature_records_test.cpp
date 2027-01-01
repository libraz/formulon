//
// Conditional formatting, data validation and protection on the MS-XLSB
// path, against real Mac Excel 365 pairs
// (`tests/fixtures/excel/xlsb_feature_*.{xlsb,xlsx}`).
//
// Each pair was authored as .xlsx with openpyxl (the protected-with-hash
// pair by Excel itself), opened in Excel and saved by Excel as both .xlsb
// and .xlsx. Excel's .xlsx is the oracle: the binary reader must decode
// to the model the OOXML reader builds from it. The writer is then held to
// Excel's own bytes for the records it regenerates.
//
//   base       CF (colour scale, data bar, icon set, cellIs, expression on a
//              two-range sqref) and DV (whole with messages, inline list,
//              range list, custom) on one sheet
//   cellis_ops every cellIs operator
//   text_rules text / blanks / errors / duplicate / unique / timePeriod /
//              top10 / aboveAverage rules
//   flags      top10 and aboveAverage flag variants, every timePeriod
//   cfvo       every legacy threshold type, icon-set options, data bar
//              lengths and showValue
//   iconbits   icon-set gte bits; one rule Excel keeps only as x14
//   rel        PtgRefN / PtgAreaN bases, a defined name, literals
//   dv_all     every DV type x operator, error style, message flags
//   prot       legacy sheet password, flag sets, workbook lockStructure
//   prot2      the remaining protection flags, one per sheet
//   excelprot  SHA-512 sheet and workbook passwords set by Excel
//   x14        data bars linked to x14 counterparts
//   x14bars    x14 data-bar fields varied one per rule: border, gradient,
//              axis position and colour, negative fill and border, lengths
//   x14dir     each x14 data-bar direction: leftToRight, context, rightToLeft
//   dxf        one CF dxf per property: font toggles, underline kinds, colour
//              kinds, fill patterns, border sides and diagonals
//   dxfnum     CF dxfs with number formats, alone and with a font
//   dxfhand    CF dxfs with a font name, a size, alignment and protection;
//              Excel keeps only the name
//
// `xlsb_feature_let_rule.xlsb` (Excel-saved) holds on sheet `dvl` the custom
// validation `LET(x,A2,x>0)` over E2:E7, with A2:A7 positive.
//
// `structural_ref_m7.{xlsb,xlsx}` (Excel-saved) holds validations on Sheet3:
// G1-G3 name only their own sheet, G4 (list `Sheet1!$A$1:$A$3`) and G5
// (custom `Sheet1!$A$1>0`) another, so Excel stores those two as BrtDVal14.

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <functional>
#include <iterator>
#include <limits>
#include <optional>
#include <sstream>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_evaluator.h"
#include "cf/cf_types.h"
#include "cf/validation_eval.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/protection_xml.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/frt_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/styles_reader.h"
#include "io/xlsb/styles_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "table.h"
#include "utils/arena.h"
#include "workbook.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
  }
  std::fclose(file);
  return out;
}

std::string FixturePath(const std::string& name, const char* ext) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_feature_" + name + "." + ext;
}

io::ByteSpan SpanOf(const std::vector<std::uint8_t>& bytes) {
  return io::ByteSpan{bytes.data(), bytes.size()};
}

Workbook ReadXlsbBytes(const std::vector<std::uint8_t>& bytes) {
  auto result = io::xlsb::read_xlsb(SpanOf(bytes));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

Workbook ReadXlsx(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(FixturePath(name, "xlsx"));
  auto result = io::read_ooxml(SpanOf(bytes));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

/// A formula in canonical form. The Ptg codec does not keep redundant
/// parentheses (PtgParen is transparent, as for cell formulas), so text
/// is compared after one parse / format pass.
std::string Canonical(const std::string& text) {
  if (text.empty()) {
    return text;
  }
  Arena arena;
  parser::Parser parser(text, arena);
  const parser::AstNode* root = parser.parse();
  return root != nullptr && parser.errors().empty() ? parser::format_formula(*root) : "unparsed:" + text;
}

std::string Canonical(const std::optional<std::string>& text) {
  return text ? Canonical(*text) : "-";
}

void DescribeCfvo(std::ostream& os, const cf::CfValueObject& v) {
  os << "{" << static_cast<int>(v.type) << ":" << v.value << (v.gte ? "" : " gt") << "}";
}

void DescribeColor(std::ostream& os, cf::Color c) {
  os << "#" << static_cast<int>(c.a) << "." << static_cast<int>(c.r) << "." << static_cast<int>(c.g) << "."
     << static_cast<int>(c.b);
}

/// Every modelled CF field except the verbatim `ext_lst_raw` XML, which
/// only an .xlsx source can carry.
std::string DescribeCf(const Sheet& sheet) {
  std::ostringstream os;
  for (const cf::ConditionalFormat& f : sheet.conditional_formats()) {
    os << "[";
    for (const cf::CFCellRange& r : f.sqref) {
      os << r.first.row << "," << r.first.col << ":" << r.last.row << "," << r.last.col << " ";
    }
    os << "pivot=" << f.pivot_scope << "\n";
    for (const cf::CFRule& r : f.rules) {
      os << "  type=" << static_cast<int>(r.type) << " pri=" << r.priority << " stop=" << r.stop_if_true
         << " dxf=" << (r.dxf_id ? static_cast<long>(*r.dxf_id) : -1L) << " id=" << r.id
         << " f1=" << Canonical(r.formula1) << " f2=" << Canonical(r.formula2)
         << " op=" << (r.op ? static_cast<int>(*r.op) : -1) << " rank=" << r.rank.value_or(-1) << " pct=" << r.percent
         << " bottom=" << r.bottom << " above=" << r.above_average << " eq=" << r.equal_average
         << " sd=" << r.std_dev.value_or(-1) << " text=" << r.text.value_or("-")
         << " tp=" << (r.time_period ? static_cast<int>(*r.time_period) : -1);
      if (r.color_scale) {
        os << " scale";
        for (const auto& v : r.color_scale->thresholds) {
          DescribeCfvo(os, v);
        }
        for (cf::Color c : r.color_scale->colors) {
          DescribeColor(os, c);
        }
      }
      if (r.data_bar) {
        os << " bar";
        DescribeCfvo(os, r.data_bar->min);
        DescribeCfvo(os, r.data_bar->max);
        DescribeColor(os, r.data_bar->fill);
        const cf::DataBarSpec& b = *r.data_bar;
        os << " len=" << static_cast<int>(b.min_length_pct) << "-" << static_cast<int>(b.max_length_pct)
           << " show=" << b.show_value << " grad=" << b.gradient << " axis=" << static_cast<int>(b.axis_position)
           << " dir=" << static_cast<int>(b.direction);
        if (b.negative_fill) {
          os << " neg";
          DescribeColor(os, *b.negative_fill);
        }
        os << " axiscol";
        DescribeColor(os, b.axis_color);
        if (b.border) {
          os << " border";
          DescribeColor(os, *b.border);
        }
        if (b.negative_border) {
          os << " negborder";
          DescribeColor(os, *b.negative_border);
        }
      }
      if (r.icon_set) {
        os << " icons=" << static_cast<int>(r.icon_set->name) << " rev=" << r.icon_set->reverse
           << " show=" << r.icon_set->show_value << " pct=" << r.icon_set->percent << " floor";
        DescribeCfvo(os, r.icon_set->floor);
        for (const auto& v : r.icon_set->thresholds) {
          DescribeCfvo(os, v);
        }
      }
      os << "\n";
    }
    os << "]\n";
  }
  return os.str();
}

std::string DescribeDv(const Sheet& sheet) {
  std::ostringstream os;
  for (const DataValidation& v : sheet.validations()) {
    for (const MergeRange& r : v.ranges) {
      os << r.first_row << "," << r.first_col << ":" << r.last_row << "," << r.last_col << " ";
    }
    os << "t=" << static_cast<int>(v.type) << " op=" << static_cast<int>(v.op)
       << " err=" << static_cast<int>(v.error_style) << " blank=" << v.allow_blank << " in=" << v.show_input_message
       << " er=" << v.show_error_message << " dd=" << v.show_dropdown << " f1=" << Canonical(v.formula1)
       << " f2=" << Canonical(v.formula2) << " et=" << v.error_title << " em=" << v.error_message
       << " pt=" << v.prompt_title << " pm=" << v.prompt_message << "\n";
  }
  return os.str();
}

std::string DescribeProtection(const Sheet& sheet) {
  const SheetProtection& p = sheet.protection();
  std::ostringstream os;
  os << "on=" << p.enabled;
  if (!p.enabled) {
    return os.str();
  }
  os << " alg=" << p.algorithm_name << " hash=" << p.hash_value << " salt=" << p.salt_value << " spin=" << p.spin_count
     << " pwd=" << p.legacy_password << " flags=" << p.sheet << p.objects << p.scenarios << p.format_cells
     << p.format_columns << p.format_rows << p.insert_columns << p.insert_rows << p.insert_hyperlinks
     << p.delete_columns << p.delete_rows << p.select_locked_cells << p.select_unlocked_cells << p.sort << p.auto_filter
     << p.pivot_tables;
  return os.str();
}

std::string DescribeFeatures(const Workbook& wb) {
  std::string out = "book=" + wb.workbook_protection_xml() + "\n";
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const Sheet& s = wb.sheet(i);
    out += "sheet " + std::to_string(i) + " " + DescribeProtection(s) + "\n" + DescribeCf(s) + DescribeDv(s);
  }
  return out;
}

/// Tail records of `part` of the kinds this change regenerates, one
/// `type: hex payload` line each. The alternate-content uid wrappers
/// around each BrtDVal are revision ids the model drops.
std::vector<std::string> FeatureRecords(const std::vector<std::uint8_t>& xlsb, const std::string& part) {
  std::vector<std::string> out;
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    ADD_FAILURE() << "zip open failed";
    return out;
  }
  auto body = zip.read_entry(part);
  if (!body) {
    ADD_FAILURE() << "missing part " << part;
    return out;
  }
  bool in_dvals = false;
  bool in_tail = false;
  io::ByteSpan cursor = SpanOf(body.value());
  while (cursor.size != 0U) {
    auto rec = io::xlsb::read_record(cursor);
    if (!rec) {
      ADD_FAILURE() << "record walk failed";
      break;
    }
    const std::uint16_t t = rec.value().type;
    in_dvals = t == 573 ? true : (t == 574 ? false : in_dvals);
    if (t == 146) {
      in_tail = true;
    }
    if (!in_tail) {
      continue;
    }
    const bool x14_cf = t == 1135 || t == 1136 || (t >= 1046 && t <= 1051) || t == 1055 || t == 1156;
    const bool feature = (t >= 461 && t <= 471) || t == 564 || t == 1146 || t == 573 || t == 574 || t == 64 ||
                         t == 535 || t == 678 || t == 534 || t == 677 || x14_cf || ((t == 35 || t == 36) && !in_dvals);
    if (feature) {
      std::string line = std::to_string(t) + ":";
      for (std::size_t i = 0; i < rec.value().payload.size; ++i) {
        char hex[4];
        std::snprintf(hex, sizeof(hex), " %02x", rec.value().payload.data[i]);
        line += hex;
      }
      out.push_back(std::move(line));
    }
  }
  return out;
}

/// True when `a` and `b` differ at most in the formula size fields
/// (BrtBeginCFRule bytes 30-41, BrtCFVO 20-23), which the writer fills with
/// `cce` (see `EncodedFeatureFormula`) where Excel counts differently, and in
/// a PtgAttrSemi operand: MS-XLSB marks it ignored, Excel writes `00 00`,
/// `fe ff` or `fc ff` there, and the writer `00 00`.
bool SameUpToFormulaSize(const std::string& a, const std::string& b) {
  const std::size_t colon = a.find(':');
  if (a.size() != b.size() || colon == std::string::npos || a.compare(0, colon, b, 0, colon) != 0) {
    return false;
  }
  const std::string type = a.substr(0, colon);
  const std::size_t skip_from = type == "463" ? 30U : type == "471" ? 20U : 0U;
  const std::size_t skip_to = type == "463" ? 42U : type == "471" ? 24U : 0U;
  auto semi_operand = [&](std::size_t i) {
    for (const std::size_t back : {6U, 9U}) {
      if (i >= colon + 2U + back && a.compare(i - back, 5, "19 01") == 0 && b.compare(i - back, 5, "19 01") == 0) {
        return true;
      }
    }
    return false;
  };
  for (std::size_t i = colon + 2U; i + 1U < a.size(); i += 3U) {
    const std::size_t byte = (i - colon - 2U) / 3U;
    if (a.compare(i, 2, b, i, 2) != 0 && (byte < skip_from || byte >= skip_to) && !semi_operand(i)) {
      return false;
    }
  }
  return true;
}

std::string Joined(const std::vector<std::string>& lines) {
  std::string out;
  for (const std::string& line : lines) {
    out += line + "\n";
  }
  return out;
}

class XlsbFeatureFixture : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbFeatureFixture, DecodesToTheModelExcelsXlsxYields) {
  const std::string name = GetParam();
  const Workbook from_xlsb = ReadXlsbBytes(ReadFileBytes(FixturePath(name, "xlsb")));
  const Workbook from_xlsx = ReadXlsx(name);
  EXPECT_EQ(DescribeFeatures(from_xlsb), DescribeFeatures(from_xlsx));
}

TEST_P(XlsbFeatureFixture, RoundTripsThroughTheModel) {
  const std::string name = GetParam();
  const Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath(name, "xlsb")));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(DescribeFeatures(ReadXlsbBytes(written.value())), DescribeFeatures(wb));
}

/// The regenerated tail records match Excel's own bytes, record for record.
/// Excel writes a BrtSheetProtection for every sheet, protected or not;
/// the writer emits one only for a protected sheet, so unprotected sheets'
/// all-default records are left out of the comparison.
class XlsbFeatureWriterBytes : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbFeatureWriterBytes, MatchExcel) {
  const std::string name = GetParam();
  const std::vector<std::uint8_t> source = ReadFileBytes(FixturePath(name, "xlsb"));
  const Workbook wb = ReadXlsbBytes(source);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const std::string part = "xl/worksheets/sheet" + std::to_string(i + 1) + ".bin";
    auto expected = FeatureRecords(source, part);
    if (!wb.sheet(i).protection().enabled) {
      expected.erase(std::remove_if(expected.begin(), expected.end(),
                                    [](const std::string& r) { return r.rfind("535:", 0) == 0; }),
                     expected.end());
    }
    const std::vector<std::string> actual = FeatureRecords(written.value(), part);
    bool same = actual.size() == expected.size();
    for (std::size_t r = 0; same && r < actual.size(); ++r) {
      same = SameUpToFormulaSize(actual[r], expected[r]);
    }
    if (!same) {
      EXPECT_EQ(Joined(actual), Joined(expected)) << part;
    }
  }
}

INSTANTIATE_TEST_SUITE_P(Excel, XlsbFeatureFixture,
                         ::testing::Values("base", "cellis_ops", "text_rules", "flags", "cfvo", "iconbits", "rel",
                                           "dv_all", "prot", "prot2", "excelprot", "x14", "x14bars", "x14dir"));

INSTANTIATE_TEST_SUITE_P(Excel, XlsbFeatureWriterBytes,
                         ::testing::Values("base", "cellis_ops", "text_rules", "flags", "cfvo", "iconbits", "rel",
                                           "dv_all", "prot", "prot2", "excelprot", "x14", "x14bars", "x14dir"));

/// Payload of the first `type` record in `part`, hex-encoded.
std::string RecordPayload(const std::vector<std::uint8_t>& xlsb, const std::string& part, std::uint16_t type) {
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    return "no zip";
  }
  auto body = zip.read_entry(part);
  if (!body) {
    return "no part";
  }
  io::ByteSpan cursor = SpanOf(body.value());
  while (cursor.size != 0U) {
    auto rec = io::xlsb::read_record(cursor);
    if (!rec) {
      break;
    }
    if (rec.value().type == type) {
      std::string out;
      for (std::size_t i = 0; i < rec.value().payload.size; ++i) {
        char hex[4];
        std::snprintf(hex, sizeof(hex), "%02x ", rec.value().payload.data[i]);
        out += hex;
      }
      return out;
    }
  }
  return "absent";
}

// `iconbits` and `rel` each keep an x14 block Excel writes only in its
// extension form, whose formula names sheet S2 through a BrtExternSheet
// index. The written table has to keep that index naming S2, or Excel
// refuses the file.
TEST(XlsbFeatureRecords, RetainedX14SheetReferencesKeepTheirIndices) {
  for (const char* name : {"iconbits", "rel"}) {
    const std::vector<std::uint8_t> source = ReadFileBytes(FixturePath(name, "xlsb"));
    auto written = io::xlsb::write_xlsb(ReadXlsbBytes(source));
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    EXPECT_EQ(RecordPayload(written.value(), "xl/workbook.bin", 362), RecordPayload(source, "xl/workbook.bin", 362))
        << name;
  }
}

std::size_t CountRecords(const std::vector<std::uint8_t>& xlsb, const std::string& part, std::uint16_t type) {
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    return 0;
  }
  auto body = zip.read_entry(part);
  std::size_t count = 0;
  io::ByteSpan cursor = body ? SpanOf(body.value()) : io::ByteSpan{};
  while (cursor.size != 0U) {
    auto rec = io::xlsb::read_record(cursor);
    if (!rec) {
      break;
    }
    count += rec.value().type == type ? 1U : 0U;
  }
  return count;
}

// The model wins over a retained x14 data bar: edited settings are
// written, a deleted rule's x14 half goes with it.
TEST(XlsbFeatureRecords, EditedX14DataBarsReachTheSavedFile) {
  Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath("x14bars", "xlsb")));
  std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).mutable_conditional_formats();
  ASSERT_EQ(formats.size(), 5U);
  cf::DataBarSpec& bar = *formats[0].rules[0].data_bar;
  bar.negative_fill = cf::Color{0x12, 0x34, 0x56, 255};
  bar.axis_position = cf::DataBarAxisPosition::Middle;
  bar.gradient = false;
  bar.max_length_pct = 80;
  formats.erase(formats.begin() + 1);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  EXPECT_EQ(DescribeFeatures(back), DescribeFeatures(wb));
  EXPECT_EQ(CountRecords(written.value(), "xl/worksheets/sheet1.bin", 1048), 4U);
}

// A CF formula naming its own sheet comes back from an XLSB round trip
// without the qualifier.
TEST(XlsbFeatureRecords, SelfSheetQualifierIsDroppedOnLoad) {
  Workbook wb = Workbook::create();
  const std::string own = wb.sheet(0).name();
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 2}, {0, 2}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = own + "!$A$1>0";
  format.rules.push_back(std::move(rule));
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  EXPECT_EQ(back.sheet(0).conditional_formats().at(0).rules.at(0).formula1.value(), "$A$1>0");
}

// A pivot-scoped block comes back from its own XLSB save as the rules it holds, still pivot-scoped, and saves once.
TEST(XlsbFeatureRecords, PivotScopedBlockLoadsAsItsRules) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{1, 0}, {2, 0}});
  format.pivot_scope = true;
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "$A$2>0";
  format.rules.push_back(std::move(rule));
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  ASSERT_EQ(back.sheet(0).conditional_formats().size(), 1U);
  const cf::ConditionalFormat& read = back.sheet(0).conditional_formats()[0];
  EXPECT_TRUE(read.pivot_scope);
  ASSERT_EQ(read.rules.size(), 1U);
  EXPECT_EQ(read.rules[0].formula1.value_or(""), "$A$2>0");
  auto resaved = io::xlsb::write_xlsb(back);
  ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
  EXPECT_EQ(CountRecords(resaved.value(), "xl/worksheets/sheet1.bin", io::xlsb::kBrtBeginConditionalFormatting), 1U);
}

// A rule holding only a second formula keeps it second through the records (cbFmla1 = 0), as Mac Excel 365 reads them.
TEST(XlsbFeatureRecords, SecondFormulaWithoutAFirstKeepsItsSlot) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {5, 0}});
  cf::CFRule rule;
  rule.type = cf::RuleType::CellIs;
  rule.op = cf::CellIsOperator::Between;
  rule.priority = 1;
  rule.formula2 = "4";
  format.rules.push_back(std::move(rule));
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  const cf::CFRule& read = back.sheet(0).conditional_formats().at(0).rules.at(0);
  EXPECT_FALSE(read.formula1.has_value());
  ASSERT_TRUE(read.formula2.has_value());
  EXPECT_EQ(read.formula2.value(), "4");
}

// `payload` of a BrtBeginCFRule (or, with `x14`, a BrtBeginCFRule14) holding both formulas, with formula `slot`
// (0 or 1) left in place but given an empty token list: cce and cb 0, its cbFmla and every other byte kept.
std::vector<std::uint8_t> WithEmptyRuleFormula(io::ByteSpan payload, bool x14, std::size_t slot) {
  std::vector<std::uint8_t> out(payload.data, payload.data + payload.size);
  const auto u32_at = [&out](std::size_t at) {
    return static_cast<std::size_t>(out[at]) | static_cast<std::size_t>(out[at + 1U]) << 8U |
           static_cast<std::size_t>(out[at + 2U]) << 16U | static_cast<std::size_t>(out[at + 3U]) << 24U;
  };
  // x14: the FRT header and the formula count, then (flags, cce, cb, rgce, rgcb) per formula.
  // Legacy: the fixed fields and strParam, then (cce, rgce, cb, rgcb) per formula.
  std::size_t at = 8U;
  if (!x14) {
    const std::size_t cch = u32_at(42U);
    at = 46U + (cch == 0xFFFFFFFFU ? 0U : 2U * cch);
  }
  const auto extent = [&](std::size_t from) {
    const std::size_t cce = u32_at(x14 ? from + 4U : from);
    return x14 ? 12U + cce + u32_at(from + 8U) : 8U + cce + u32_at(from + 4U + cce);
  };
  for (std::size_t i = 0; i < slot; ++i) {
    at += extent(at);
  }
  const std::size_t keep = x14 ? 4U : 0U;
  const auto first = out.begin() + static_cast<std::ptrdiff_t>(at + keep);
  const std::size_t end = at + extent(at);
  out.erase(first, out.begin() + static_cast<std::ptrdiff_t>(end));
  out.insert(out.begin() + static_cast<std::ptrdiff_t>(at + keep), 8U, std::uint8_t{0});
  return out;
}

/// Sheets S1 and Data, with `rule` over S1!A1:A6, saved as .xlsb; its only rule record (BrtBeginCFRule14 with
/// `x14`) then has formula `slot` emptied by `WithEmptyRuleFormula`. Empty when the rule record is not alone.
std::vector<std::uint8_t> RuleWithEmptyFormula(cf::CFRule rule, bool x14, std::size_t slot) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("S1");
  wb.add_sheet("Data");
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {5, 0}});
  rule.priority = 1;
  format.rules.push_back(std::move(rule));
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  io::ZipReader zip;
  if (!written || !zip.open(SpanOf(written.value()))) {
    return {};
  }
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  if (!part) {
    return {};
  }
  const std::uint16_t type = x14 ? io::xlsb::kBeginCfRule14 : io::xlsb::kBrtBeginCFRule;
  std::vector<std::uint8_t> stream;
  std::size_t patched = 0;
  for (const io::xlsb::FramedRecord& rec : io::xlsb::split_records(part.value())) {
    const bool rule_record = rec.type == io::xlsb::kBeginCfRule14 || rec.type == io::xlsb::kBrtBeginCFRule;
    patched += rule_record ? 1U : 0U;
    if (rec.type == type) {
      io::xlsb::emit_record(stream, rec.type, WithEmptyRuleFormula(rec.payload, x14, slot));
    } else {
      io::xlsb::emit_record(stream, rec.type, rec.payload);
    }
  }
  if (patched != 1U) {
    ADD_FAILURE() << "rule records: " << patched;
    return {};
  }
  return io::xlsb::RepackWithEntries(written.value(), {{"xl/worksheets/sheet1.bin", stream}});
}

/// Sheet S1 with a three-stop colour scale (min, percentile 50, max) and an expression rule over A1:A6, saved as
/// .xlsb with `add_stops` copies of the scale's first threshold and `add_colors` of its first colour after its own,
/// or that many of its last ones left out when negative.
std::vector<std::uint8_t> ScaleWithCounts(int add_stops, int add_colors) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("S1");
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {5, 0}});
  cf::CFRule scale;
  scale.type = cf::RuleType::ColorScale;
  scale.priority = 1;
  cf::ColorScaleSpec spec;
  spec.thresholds = {cf::CfValueObject{cf::CfvoType::Min, "", true},
                     cf::CfValueObject{cf::CfvoType::Percentile, "50", true},
                     cf::CfValueObject{cf::CfvoType::Max, "", true}};
  spec.colors = {cf::Color{1, 1, 1, 255}, cf::Color{2, 2, 2, 255}, cf::Color{3, 3, 3, 255}};
  scale.color_scale = std::move(spec);
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.priority = 2;
  expression.formula1 = "A1>0";
  format.rules = {std::move(scale), std::move(expression)};
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  io::ZipReader zip;
  if (!written || !zip.open(SpanOf(written.value()))) {
    return {};
  }
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  if (!part) {
    return {};
  }
  std::vector<std::uint8_t> stream;
  const std::vector<io::xlsb::FramedRecord> records = io::xlsb::split_records(part.value());
  for (std::size_t i = 0; i < records.size(); ++i) {
    const std::uint16_t type = records[i].type;
    const int add = type == io::xlsb::kBrtCFVO ? add_stops : type == io::xlsb::kBrtColor ? add_colors : 0;
    if (i < 2U || add == 0 || i + 1U == records.size() || records[i + 1U].type == type) {
      io::xlsb::emit_record(stream, type, records[i].payload);
      continue;
    }
    // The last of three records of one type.
    if (add > 0) {
      io::xlsb::emit_record(stream, type, records[i].payload);
    }
    for (int k = 0; k < add; ++k) {
      io::xlsb::emit_record(stream, type, records[i - 2U].payload);
    }
  }
  return io::xlsb::RepackWithEntries(written.value(), {{"xl/worksheets/sheet1.bin", stream}});
}

// A colour scale whose stop counts do not fit loads as Excel saves it, and the other rules of its block with it.
TEST(XlsbFeatureRecords, AColorScaleWithSurplusStopsLoadsWithTheStopsExcelKeeps) {
  struct Case {
    int add_stops;
    int add_colors;
    std::size_t stops;
  };
  for (const Case& c : {Case{1, 1, 3U}, Case{0, -1, 2U}, Case{0, 0, 3U}}) {
    SCOPED_TRACE(std::to_string(c.add_stops) + "/" + std::to_string(c.add_colors));
    const std::vector<std::uint8_t> package = ScaleWithCounts(c.add_stops, c.add_colors);
    ASSERT_FALSE(package.empty());
    const Workbook back = ReadXlsbBytes(package);
    const auto& formats = back.sheet(0).conditional_formats();
    ASSERT_EQ(formats.size(), 1U);
    ASSERT_EQ(formats[0].rules.size(), 2U);
    const cf::ColorScaleSpec& scale = *formats[0].rules[0].color_scale;
    ASSERT_EQ(scale.thresholds.size(), c.stops);
    ASSERT_EQ(scale.colors.size(), c.stops);
    EXPECT_EQ(scale.thresholds[0].type, cf::CfvoType::Min);
    EXPECT_EQ(scale.thresholds[1].value, "50");
    EXPECT_EQ(scale.colors[1].r, 2U);
    if (c.stops == 3U) {
      EXPECT_EQ(scale.thresholds[2].type, cf::CfvoType::Max);
      EXPECT_EQ(scale.colors[2].r, 3U);
    }
  }
  // Fewer thresholds than colours: the block stays outside the model.
  EXPECT_TRUE(ReadXlsbBytes(ScaleWithCounts(-1, 0)).sheet(0).conditional_formats().empty());
}

cf::CFRule BetweenRule(const std::string& low, const std::string& high) {
  cf::CFRule rule;
  rule.type = cf::RuleType::CellIs;
  rule.op = cf::CellIsOperator::Between;
  rule.formula1 = low;
  rule.formula2 = high;
  return rule;
}

// A rule formula stored with an empty token list reads as absent and leaves the other formula in its slot, as a
// slot with no formula (cbFmla = 0) does, in the legacy rule record and in the x14 one alike.
TEST(XlsbFeatureRecords, EmptyRuleFormulaReadsAsAbsent) {
  for (const bool x14 : {false, true}) {
    for (const std::size_t slot : {std::size_t{0}, std::size_t{1}}) {
      const std::string formulas[2] = {x14 ? "Data!$B$1" : "2", x14 ? "Data!$B$2" : "4"};
      const std::vector<std::uint8_t> package = RuleWithEmptyFormula(BetweenRule(formulas[0], formulas[1]), x14, slot);
      ASSERT_FALSE(package.empty()) << x14 << slot;
      const Workbook back = ReadXlsbBytes(package);
      const auto& formats = back.sheet(0).conditional_formats();
      ASSERT_EQ(formats.size(), 1U) << x14 << slot;
      const cf::CFRule& read = formats[0].rules.at(0);
      const std::optional<std::string>& emptied = slot == 0U ? read.formula1 : read.formula2;
      const std::optional<std::string>& kept = slot == 0U ? read.formula2 : read.formula1;
      EXPECT_FALSE(emptied.has_value()) << x14 << slot;
      EXPECT_EQ(kept.value_or(""), formulas[1U - slot]) << x14 << slot;
    }
  }
}

std::size_t U32At(const std::vector<std::uint8_t>& bytes, std::size_t at) {
  return static_cast<std::size_t>(bytes[at]) | static_cast<std::size_t>(bytes[at + 1U]) << 8U |
         static_cast<std::size_t>(bytes[at + 2U]) << 16U | static_cast<std::size_t>(bytes[at + 3U]) << 24U;
}

// A loaded rule with an emptied formula saves as Mac Excel 365 saves it: cbFmla 0 in the empty slot with the other
// formula kept in its own, a legacy rule with no formula when none is left (the x14 record included), and an x14
// rule with its one remaining formula in slot 2.
TEST(XlsbFeatureRecords, RuleWithAnEmptyFormulaSavesTheShapeExcelSaves) {
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.formula1 = "A1>2";
  cf::CFRule cross_sheet = expression;
  cross_sheet.formula1 = "A1>Data!$B$1";
  struct Shape {
    cf::CFRule rule;
    bool x14;
    std::size_t slot;
    std::uint16_t saved;
    bool keeps1;
    bool keeps2;
  };
  const Shape shapes[] = {
      {expression, false, 0, io::xlsb::kBrtBeginCFRule, false, false},
      {BetweenRule("2", "4"), false, 0, io::xlsb::kBrtBeginCFRule, false, true},
      {BetweenRule("2", "4"), false, 1, io::xlsb::kBrtBeginCFRule, true, false},
      {cross_sheet, true, 0, io::xlsb::kBrtBeginCFRule, false, false},
      {BetweenRule("Data!$B$1", "Data!$B$2"), true, 0, io::xlsb::kBeginCfRule14, false, true},
  };
  for (std::size_t s = 0; s < std::size(shapes); ++s) {
    const Shape& shape = shapes[s];
    const std::vector<std::uint8_t> package = RuleWithEmptyFormula(shape.rule, shape.x14, shape.slot);
    ASSERT_FALSE(package.empty()) << s;
    auto saved = io::xlsb::write_xlsb(ReadXlsbBytes(package));
    ASSERT_TRUE(static_cast<bool>(saved)) << s << saved.error().message();
    io::ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(saved.value())))) << s;
    auto part = zip.read_entry("xl/worksheets/sheet1.bin");
    ASSERT_TRUE(static_cast<bool>(part)) << s;
    std::vector<io::xlsb::FramedRecord> rules;
    for (const io::xlsb::FramedRecord& rec : io::xlsb::split_records(part.value())) {
      if (rec.type == io::xlsb::kBrtBeginCFRule || rec.type == io::xlsb::kBeginCfRule14) {
        rules.push_back(rec);
      }
    }
    ASSERT_EQ(rules.size(), 1U) << s;
    ASSERT_EQ(rules[0].type, shape.saved) << s;
    const std::vector<std::uint8_t> p(rules[0].payload.data, rules[0].payload.data + rules[0].payload.size);
    // x14: the FRT header and a formula count of 1, then (flags, cce, cb, rgce, rgcb) before the fixed fields.
    std::size_t fixed = 0;
    if (shape.saved == io::xlsb::kBeginCfRule14) {
      ASSERT_EQ(U32At(p, 0), io::xlsb::kFrtHeaderFormulas) << s;
      ASSERT_EQ(U32At(p, 4), 1U) << s;
      fixed = 8U + 12U + U32At(p, 12) + U32At(p, 16);
    }
    EXPECT_EQ(U32At(p, fixed + 30U) != 0U, shape.keeps1) << s;
    EXPECT_EQ(U32At(p, fixed + 34U) != 0U, shape.keeps2) << s;
    EXPECT_EQ(U32At(p, fixed + 38U), 0U) << s;
    if (!shape.keeps1 && !shape.keeps2) {
      const std::size_t cch = U32At(p, 42U);
      EXPECT_EQ(p.size(), 46U + (cch == 0xFFFFFFFFU ? 0U : 2U * cch)) << s;
    }
  }
}

// A model data bar with x14-only settings and no retained x14 record (an
// .xlsx source here) gets one written.
TEST(XlsbFeatureRecords, X14DataBarsFromAnXlsxSourceAreWritten) {
  const Workbook from_xlsx = ReadXlsx("x14bars");
  auto written = io::xlsb::write_xlsb(from_xlsx);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(DescribeCf(ReadXlsbBytes(written.value()).sheet(0)), DescribeCf(from_xlsx.sheet(0)));
}

// A bar without an x14 half has no axis; an automatic axis needs that half
// to survive, so it gets one written.
TEST(XlsbFeatureRecords, DataBarAxisFollowsTheX14Half) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {4, 0}});
  for (const cf::DataBarAxisPosition axis : {cf::DataBarAxisPosition::None, cf::DataBarAxisPosition::Automatic}) {
    cf::CFRule rule;
    rule.type = cf::RuleType::DataBar;
    rule.priority = static_cast<std::int32_t>(format.rules.size()) + 1;
    rule.id = axis == cf::DataBarAxisPosition::None ? "{FC000000-0000-0000-0000-000000000011}"
                                                    : "{FC000000-0000-0000-0000-000000000012}";
    cf::DataBarSpec bar;
    bar.min = {cf::CfvoType::Min, "", true};
    bar.max = {cf::CfvoType::Max, "", true};
    bar.fill = cf::Color{0x63, 0xBE, 0x7B, 255};
    bar.axis_position = axis;
    rule.data_bar = bar;
    format.rules.push_back(std::move(rule));
  }
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(CountRecords(written.value(), "xl/worksheets/sheet1.bin", 1048), 1U);
  const Workbook back = ReadXlsbBytes(written.value());
  const std::vector<cf::CFRule>& rules = back.sheet(0).conditional_formats().at(0).rules;
  ASSERT_EQ(rules.size(), 2U);
  EXPECT_EQ(rules[0].data_bar->axis_position, cf::DataBarAxisPosition::None);
  EXPECT_EQ(rules[1].data_bar->axis_position, cf::DataBarAxisPosition::Automatic);
}

// A linked x14 data bar whose minimum is a formula saves, and the threshold reads back as the same formula.
TEST(XlsbFeatureRecords, X14DataBarWithAFormulaThresholdIsWritten) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Bars");
  cf::CFRule rule;
  rule.type = cf::RuleType::DataBar;
  rule.priority = 1;
  rule.id = "{FC000000-0000-0000-0000-000000000021}";
  cf::DataBarSpec bar;
  bar.min = {cf::CfvoType::Formula, "$B$1", true};
  bar.max = {cf::CfvoType::Max, "", true};
  bar.fill = cf::Color{0x63, 0xBE, 0x7B, 255};
  bar.axis_position = cf::DataBarAxisPosition::Automatic;
  rule.data_bar = bar;
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {4, 0}});
  format.rules.push_back(std::move(rule));
  wb.sheet(1).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  const cf::DataBarSpec& read_bar = *back.sheet(1).conditional_formats().at(0).rules.at(0).data_bar;
  EXPECT_EQ(read_bar.min.type, cf::CfvoType::Formula);
  EXPECT_EQ(read_bar.min.value, "$B$1");
  EXPECT_EQ(read_bar.max.type, cf::CfvoType::Max);
}

// A visual rule whose threshold names another sheet lives in the extension alone: it is written as a standalone x14
// rule with no legacy record, and read back as a rule of the model.
TEST(XlsbFeatureRecords, VisualRuleWithAThresholdNamingAnotherSheetIsWrittenAsAStandaloneX14Rule) {
  const cf::CfValueObject other_sheet{cf::CfvoType::Formula, "Sheet1!$A$1", true};
  cf::CFRule bar_rule;
  bar_rule.type = cf::RuleType::DataBar;
  bar_rule.priority = 1;
  cf::DataBarSpec bar;
  bar.min = other_sheet;
  bar.max = {cf::CfvoType::Max, "", true};
  bar.fill = cf::Color{0x63, 0xBE, 0x7B, 255};
  bar.axis_position = cf::DataBarAxisPosition::None;
  bar_rule.data_bar = bar;
  cf::CFRule scale_rule;
  scale_rule.type = cf::RuleType::ColorScale;
  scale_rule.priority = 1;
  cf::ColorScaleSpec scale;
  scale.thresholds = {other_sheet, {cf::CfvoType::Max, "", true}};
  scale.colors = {cf::Color{0xF8, 0x69, 0x6B, 255}, cf::Color{0x63, 0xBE, 0x7B, 255}};
  scale_rule.color_scale = scale;
  for (const cf::CFRule& rule : {bar_rule, scale_rule}) {
    Workbook wb = Workbook::create();
    wb.add_sheet("Bars");
    cf::ConditionalFormat format;
    format.sqref.push_back({{0, 0}, {4, 0}});
    format.rules.push_back(rule);
    wb.sheet(1).mutable_conditional_formats().push_back(std::move(format));
    auto written = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    EXPECT_EQ(CountRecords(written.value(), "xl/worksheets/sheet2.bin", 1048), 1U);
    EXPECT_EQ(CountRecords(written.value(), "xl/worksheets/sheet2.bin", 463), 0U);
    const Workbook back = ReadXlsbBytes(written.value());
    ASSERT_EQ(back.sheet(1).conditional_formats().size(), 1U);
    ASSERT_EQ(back.sheet(1).conditional_formats()[0].rules.size(), 1U);
    EXPECT_EQ(back.sheet(1).conditional_formats()[0].rules[0].type, rule.type);
  }
}

TEST(XlsbFeatureRecords, EditedX14DataBarsReachASavedXlsx) {
  Workbook wb = ReadXlsx("x14bars");
  cf::DataBarSpec& bar = *wb.sheet(0).mutable_conditional_formats()[0].rules[0].data_bar;
  bar.negative_fill = cf::Color{0x12, 0x34, 0x56, 255};
  bar.axis_position = cf::DataBarAxisPosition::None;
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto back = io::read_ooxml(SpanOf(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  // A bar without an axis keeps no axis colour, as Excel saves it.
  bar.axis_color = cf::DataBarSpec{}.axis_color;
  EXPECT_EQ(DescribeCf(back.value().workbook.sheet(0)), DescribeCf(wb.sheet(0)));
}

/// Every BrtDXF payload of a styles part, hex-encoded. Excel writes the
/// resolved RGB beside a theme, indexed or automatic colour; the model does
/// not carry it, so those four bytes are masked.
std::vector<std::string> DxfRecords(io::ByteSpan styles) {
  std::vector<std::string> out;
  while (styles.size != 0U) {
    auto rec = io::xlsb::read_record(styles);
    if (!rec) {
      ADD_FAILURE() << "record walk failed";
      break;
    }
    if (rec.value().type == 507) {
      std::vector<std::uint8_t> p(rec.value().payload.data, rec.value().payload.data + rec.value().payload.size);
      static constexpr std::uint16_t kColorProps[] = {1, 2, 5, 6, 7, 8, 9, 10};
      for (std::size_t at = 6; at + 4U <= p.size();) {
        const std::uint16_t type = static_cast<std::uint16_t>(p[at] | (p[at + 1] << 8U));
        const std::uint16_t size = static_cast<std::uint16_t>(p[at + 2] | (p[at + 3] << 8U));
        const bool color = std::find(std::begin(kColorProps), std::end(kColorProps), type) != std::end(kColorProps);
        if (color && size >= 12U && (p[at + 4] >> 1U) != 2U) {
          std::fill(p.begin() + static_cast<std::ptrdiff_t>(at + 8), p.begin() + static_cast<std::ptrdiff_t>(at + 12),
                    std::uint8_t{0});
        }
        at += size == 0U ? p.size() : size;
      }
      std::string line;
      for (std::uint8_t byte : p) {
        char hex[4];
        std::snprintf(hex, sizeof(hex), "%02x ", byte);
        line += hex;
      }
      out.push_back(std::move(line));
    }
  }
  return out;
}

// The dxfs Excel wrote into its .xlsx, written to XLSB, match the BrtDXF
// records Excel wrote into the .xlsb of the same book.
TEST(XlsbFeatureRecords, DxfRecordsMatchExcel) {
  for (const char* name : {"dxf", "dxfnum", "dxfhand"}) {
    const Workbook from_xlsx = ReadXlsx(name);
    const std::vector<std::uint8_t> written = io::xlsb::write_styles_bin(from_xlsx.styles()).value();
    io::ZipReader zip;
    const std::vector<std::uint8_t> excel = ReadFileBytes(FixturePath(name, "xlsb"));
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(excel))));
    auto styles = zip.read_entry("xl/styles.bin");
    ASSERT_TRUE(static_cast<bool>(styles));
    EXPECT_EQ(Joined(DxfRecords(SpanOf(written))), Joined(DxfRecords(SpanOf(styles.value())))) << name;
  }
}

void DescribeColorSpec(std::ostream& os, const ColorSpec& c) {
  os << "<" << static_cast<int>(c.kind);
  switch (c.kind) {
    case ColorSpec::Kind::kRgb:
      os << " rgb=" << std::hex << c.rgb << std::dec;
      break;
    case ColorSpec::Kind::kTheme:
      os << " theme=" << c.theme << " tint=" << std::lround(c.tint * 1e4);
      break;
    case ColorSpec::Kind::kIndexed:
      os << " indexed=" << c.indexed;
      break;
    case ColorSpec::Kind::kNone:
    case ColorSpec::Kind::kAuto:
      break;
  }
  os << ">";
}

void DescribeBorderSide(std::ostream& os, const BorderSide& side) {
  os << " " << static_cast<int>(side.style);
  if (side.style != 0U) {
    DescribeColorSpec(os, side.color);
  }
}

/// Every dxf field Excel keeps for a CF dxf; alignment and protection are
/// not modelled structurally on the wire.
std::string DescribeDxfs(const StylesTable& styles) {
  std::ostringstream os;
  for (const DifferentialFormat& d : styles.dxfs) {
    os << "{";
    if (d.has_font) {
      const FontRecord& f = d.font;
      os << "font name=" << f.name << " size=" << (f.has_size ? f.size : -1.0) << " b=" << f.has_bold << f.bold
         << " i=" << f.has_italic << f.italic << " s=" << f.has_strike << f.strike
         << " u=" << static_cast<int>(f.underline) << " v=" << static_cast<int>(f.vert_align) << " color";
      DescribeColorSpec(os, f.color);
      os << ";";
    }
    if (d.has_fill) {
      os << "fill " << static_cast<int>(d.fill.pattern);
      DescribeColorSpec(os, d.fill.fg);
      DescribeColorSpec(os, d.fill.bg);
      os << ";";
    }
    if (d.has_border) {
      const BorderRecord& b = d.border;
      os << "border up=" << b.diagonal_up << " down=" << b.diagonal_down;
      for (const BorderSide* side : {&b.top, &b.bottom, &b.left, &b.right, &b.diagonal}) {
        DescribeBorderSide(os, *side);
      }
      os << ";";
    }
    if (d.has_num_fmt) {
      os << "numfmt " << d.num_fmt_id << " " << d.num_fmt_code << ";";
    }
    os << "}\n";
  }
  return os.str();
}

// The dxfs decoded from Excel's .xlsb equal those Excel wrote into its .xlsx.
TEST(XlsbFeatureRecords, DxfsDecodeLikeExcelsXlsx) {
  for (const char* name : {"dxf", "dxfnum", "dxfhand"}) {
    const Workbook from_xlsx = ReadXlsx(name);
    const Workbook from_xlsb = ReadXlsbBytes(ReadFileBytes(FixturePath(name, "xlsb")));
    ASSERT_FALSE(from_xlsx.styles().dxfs.empty()) << name;
    EXPECT_EQ(DescribeDxfs(from_xlsb.styles()), DescribeDxfs(from_xlsx.styles())) << name;
  }
}

// Decoded dxfs write back to the same BrtDXF bytes, and survive an XLSB save.
TEST(XlsbFeatureRecords, DxfsSurviveXlsbSaveAndLoad) {
  for (const char* name : {"dxf", "dxfnum", "dxfhand"}) {
    const Workbook from_xlsb = ReadXlsbBytes(ReadFileBytes(FixturePath(name, "xlsb")));
    const std::vector<std::uint8_t> first = io::xlsb::write_styles_bin(from_xlsb.styles()).value();
    auto reread = io::xlsb::read_styles_bin(SpanOf(first));
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
    EXPECT_EQ(DescribeDxfs(reread.value()), DescribeDxfs(from_xlsb.styles())) << name;
    const std::vector<std::uint8_t> second = io::xlsb::write_styles_bin(reread.value()).value();
    EXPECT_EQ(Joined(DxfRecords(SpanOf(second))), Joined(DxfRecords(SpanOf(first)))) << name;

    auto saved = io::xlsb::write_xlsb(from_xlsb);
    ASSERT_TRUE(static_cast<bool>(saved)) << name << ": " << saved.error().message();
    const Workbook back = ReadXlsbBytes(saved.value());
    EXPECT_EQ(DescribeDxfs(back.styles()), DescribeDxfs(from_xlsb.styles())) << name;
  }
}

/// Bytes of `part` inside an XLSB package; empty when absent.
std::vector<std::uint8_t> PartBytes(const std::vector<std::uint8_t>& xlsb, const std::string& part) {
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    return {};
  }
  auto body = zip.read_entry(part);
  return body ? body.value() : std::vector<std::uint8_t>{};
}

// An unedited load -> save under the UI locale the file was saved in keeps
// Excel's styles.bin byte for byte.
TEST(XlsbFeatureRecords, UneditedSaveKeepsStylesBinVerbatim) {
  const std::vector<std::uint8_t> source = ReadFileBytes(FixturePath("dxf", "xlsb"));
  Workbook loaded = ReadXlsbBytes(source);
  loaded.set_excel_profile(mac_365_ja_jp_profile());
  auto written = io::xlsb::write_xlsb(loaded);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const std::vector<std::uint8_t> original = PartBytes(source, "xl/styles.bin");
  ASSERT_FALSE(original.empty());
  EXPECT_EQ(PartBytes(written.value(), "xl/styles.bin"), original);
}

// Adding a dxf to a loaded .xlsb regenerates styles.bin. Excel's dxfs and the
// dxf ids CF rules name survive; the added dxf, which nothing references, is
// not saved, as Excel drops an unreferenced dxf.
TEST(XlsbFeatureRecords, AddingADxfAfterLoadRegeneratesStylesBin) {
  const Workbook source = ReadXlsbBytes(ReadFileBytes(FixturePath("dxf", "xlsb")));
  Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath("dxf", "xlsb")));
  const std::size_t original_count = wb.styles().dxfs.size();
  ASSERT_GT(original_count, 0U);
  DifferentialFormat added;
  added.has_font = true;
  added.font.has_bold = true;
  added.font.bold = true;
  wb.mutable_styles().dxfs.push_back(added);

  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  ASSERT_EQ(back.styles().dxfs.size(), original_count);
  EXPECT_EQ(wb.styles().dxfs.size(), original_count + 1U);
  EXPECT_EQ(DescribeDxfs(back.styles()), DescribeDxfs(source.styles()));
  EXPECT_EQ(DescribeCf(back.sheet(0)), DescribeCf(source.sheet(0)));
  for (const cf::ConditionalFormat& f : back.sheet(0).conditional_formats()) {
    for (const cf::CFRule& r : f.rules) {
      if (r.dxf_id) {
        EXPECT_LT(*r.dxf_id, back.styles().dxfs.size());
      }
    }
  }
}

// CF rules loaded from an .xlsb keep the dxf they name, and it resolves.
TEST(XlsbFeatureRecords, CfRulesFromXlsbReportTheirDxf) {
  const Workbook from_xlsx = ReadXlsx("dxf");
  const Workbook from_xlsb = ReadXlsbBytes(ReadFileBytes(FixturePath("dxf", "xlsb")));
  std::vector<std::optional<std::uint32_t>> expected;
  for (const cf::ConditionalFormat& f : from_xlsx.sheet(0).conditional_formats()) {
    for (const cf::CFRule& r : f.rules) {
      expected.push_back(r.dxf_id);
    }
  }
  std::vector<std::optional<std::uint32_t>> actual;
  for (const cf::ConditionalFormat& f : from_xlsb.sheet(0).conditional_formats()) {
    for (const cf::CFRule& r : f.rules) {
      actual.push_back(r.dxf_id);
      if (r.dxf_id) {
        EXPECT_LT(*r.dxf_id, from_xlsb.styles().dxfs.size());
      }
    }
  }
  ASSERT_FALSE(expected.empty());
  EXPECT_EQ(actual, expected);
}

// CF and DV formulas are held in formula-bar spelling, like cell formulas:
// storage prefixes stripped from known names, SINGLE / ANCHORARRAY shown as
// `@` / `#`, an unknown `_xlfn.` name left as is. The .xlsx writer spells
// them back the way Excel stores them.
constexpr const char* kCanonicalFeatureFormula = "AND(XLOOKUP(A1,B1:B3,C1:C3)>0,@A1>0,SUM(A1#)>0,_xlfn.FOOBAR(1))";
constexpr const char* kStoredFeatureFormula =
    "AND(_xlfn.XLOOKUP(A1,B1:B3,C1:C3)&gt;0,_xlfn.SINGLE(A1)&gt;0,SUM(_xlfn.ANCHORARRAY(A1))&gt;0,_xlfn.FOOBAR(1))";

Workbook FeatureFormulaWorkbook() {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{{0, 3}, {4, 3}});
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.formula1 = kCanonicalFeatureFormula;
  format.rules.push_back(expression);
  cf::CFRule scale;
  scale.type = cf::RuleType::ColorScale;
  scale.priority = 2;
  cf::ColorScaleSpec spec;
  spec.thresholds = {cf::CfValueObject{cf::CfvoType::Min, "", true},
                     cf::CfValueObject{cf::CfvoType::Formula, "@A1", true}};
  spec.colors = {cf::Color{1, 2, 3, 255}, cf::Color{4, 5, 6, 255}};
  scale.color_scale = spec;
  format.rules.push_back(scale);
  sheet.mutable_conditional_formats().push_back(format);
  DataValidation dv;
  dv.ranges.push_back(MergeRange{0, 4, 4, 4});
  dv.type = 7;  // custom
  dv.formula1 = kCanonicalFeatureFormula;
  sheet.mutable_validations().push_back(dv);
  return wb;
}

void ExpectCanonicalFeatureFormulas(const Workbook& wb, const char* where) {
  const Sheet& sheet = wb.sheet(0);
  ASSERT_EQ(sheet.conditional_formats().size(), 1U) << where;
  const cf::ConditionalFormat& format = sheet.conditional_formats()[0];
  ASSERT_EQ(format.rules.size(), 2U) << where;
  EXPECT_EQ(format.rules[0].formula1.value_or(""), kCanonicalFeatureFormula) << where;
  ASSERT_TRUE(format.rules[1].color_scale.has_value()) << where;
  EXPECT_EQ(format.rules[1].color_scale->thresholds[1].value, "@A1") << where;
  ASSERT_EQ(sheet.validations().size(), 1U) << where;
  EXPECT_EQ(sheet.validations()[0].formula1, kCanonicalFeatureFormula) << where;
}

void ExpectStoredFeatureFormulas(const std::vector<std::uint8_t>& xlsx, const char* where) {
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(xlsx)))) << where;
  auto part = zip.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(part)) << where;
  const std::string xml(part.value().begin(), part.value().end());
  EXPECT_NE(xml.find(std::string("<formula>") + kStoredFeatureFormula + "</formula>"), std::string::npos)
      << where << "\n"
      << xml;
  EXPECT_NE(xml.find(std::string("<formula1>") + kStoredFeatureFormula + "</formula1>"), std::string::npos)
      << where << "\n"
      << xml;
  EXPECT_NE(xml.find("<cfvo type=\"formula\" val=\"_xlfn.SINGLE(A1)\"/>"), std::string::npos) << where << "\n" << xml;
}

TEST(XlsbFeatureRecords, CfAndDvFormulasAreCanonicalInTheModel) {
  auto first = io::write_ooxml(FeatureFormulaWorkbook());
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  ExpectStoredFeatureFormulas(first.value(), "xlsx");
  auto loaded = io::read_ooxml(SpanOf(first.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ExpectCanonicalFeatureFormulas(loaded.value().workbook, "xlsx -> model");

  auto xlsb = io::xlsb::write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  const Workbook from_xlsb = ReadXlsbBytes(xlsb.value());
  ExpectCanonicalFeatureFormulas(from_xlsb, "xlsx -> xlsb -> model");
  auto again = io::write_ooxml(from_xlsb);
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  ExpectStoredFeatureFormulas(again.value(), "xlsx -> xlsb -> xlsx");
}

// The text of every BrtName record in an xlsb package.
std::vector<std::string> DefinedNameTexts(const std::vector<std::uint8_t>& package) {
  io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/workbook.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  std::vector<std::string> out;
  if (!part) {
    return out;
  }
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(part.value())) {
    if (r.type != static_cast<std::uint16_t>(io::xlsb::XlsbRecordType::BrtName)) {
      continue;
    }
    io::ByteSpan cursor = r.payload;
    // Flags (u32), the keyboard shortcut (u8) and the sheet index (u32) come before the name.
    const bool header = io::xlsb::read_u32(cursor) && io::xlsb::read_u8(cursor) && io::xlsb::read_u32(cursor);
    auto name = io::xlsb::read_xlwidestring(cursor);
    EXPECT_TRUE(header && name.has_value());
    if (name) {
      out.push_back(std::move(name.value()));
    }
  }
  return out;
}

void ExpectNoCallStubs(const std::vector<std::uint8_t>& package, const char* where) {
  for (const std::string& name : DefinedNameTexts(package)) {
    EXPECT_NE(name.rfind("_xludf.", 0), 0U) << where << ": " << name;
    EXPECT_NE(name, "x") << where;
  }
}

bool ValidationAccepts(const Workbook& wb, const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const auto outcome = validate_value(wb, sheet, row, col, Value::number(7.0));
  EXPECT_TRUE(outcome.has_value()) << outcome.error().message();
  EXPECT_TRUE(outcome.has_value() && outcome.value().has_rule);
  return outcome.has_value() && outcome.value().valid;
}

bool ConditionalFormatMatches(const Workbook& wb, const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  Arena arena;
  eval::EvalState state;
  eval::EvalContext eval_ctx(wb, sheet, state);
  cf::CFHost host;
  host.arena = &arena;
  host.registry = &eval::default_registry();
  host.eval_ctx = &eval_ctx;
  return !cf::evaluate_cf_at(sheet, CellAddress{row, col}, host).empty();
}

// A rule formula read from xlsb is the rendering of its tokens, as a cell formula is: a LET, a LAMBDA or a future
// function in it is the call Excel stored, not a user-defined function of that name, so the rule evaluates and the
// save declares no `_xludf.` stub for it. A1 holds 1 and A2 holds -1; each rule covers rows 1-2 of its column.
TEST(XlsbFeatureRecords, RuleFormulasWithFutureFunctionsReadBackAsTheirCalls) {
  const char* const kValidations[] = {
      "LET(x,A1,x>0)",
      "LAMBDA(x,x>0)(A1)",
      "XLOOKUP(A1,A1:A2,A1:A2)>0",
      "SUM(FILTER(A1,A1>0,0))>0",
  };
  const char* const kConditionalFormat = "LET(x,A1,x>0)";
  Workbook wb = Workbook::create_empty();
  const std::size_t index = wb.add_sheet("S1");
  ASSERT_TRUE(wb.set_cell_value(index, 0U, 0U, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_value(index, 1U, 0U, Value::number(-1.0)).has_value());
  Sheet& sheet = wb.sheet(index);
  std::uint32_t col = 1U;
  for (const char* formula : kValidations) {
    DataValidation dv;
    dv.ranges.push_back(MergeRange{0, col, 1, col});
    dv.type = 7;  // custom
    dv.formula1 = formula;
    sheet.mutable_validations().push_back(dv);
    ++col;
  }
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{{0, col}, {1, col}});
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.formula1 = kConditionalFormat;
  format.rules.push_back(expression);
  sheet.mutable_conditional_formats().push_back(format);

  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  const Workbook loaded = ReadXlsbBytes(xlsb.value());
  const Sheet& back = loaded.sheet(0);
  ASSERT_EQ(back.validations().size(), std::size(kValidations));
  for (std::size_t i = 0; i < std::size(kValidations); ++i) {
    SCOPED_TRACE(kValidations[i]);
    const auto rule_col = static_cast<std::uint32_t>(1U + i);
    EXPECT_EQ(back.validations()[i].formula1, kValidations[i]);
    EXPECT_TRUE(ValidationAccepts(loaded, back, 0U, rule_col));
    EXPECT_FALSE(ValidationAccepts(loaded, back, 1U, rule_col));
  }
  ASSERT_EQ(back.conditional_formats().size(), 1U);
  ASSERT_EQ(back.conditional_formats()[0].rules.size(), 1U);
  EXPECT_EQ(back.conditional_formats()[0].rules[0].formula1.value_or(""), kConditionalFormat);
  EXPECT_TRUE(ConditionalFormatMatches(loaded, back, 0U, col));
  EXPECT_FALSE(ConditionalFormatMatches(loaded, back, 1U, col));

  auto again = io::xlsb::write_xlsb(loaded);
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  ExpectNoCallStubs(again.value(), "xlsb -> model -> xlsb");
}

// Excel's own tokens for a validation's LET read back as the LET call it stored.
TEST(XlsbFeatureRecords, ExcelSavedValidationLetReadsBackAsItsCall) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(FixturePath("let_rule", "xlsb"));
  Workbook wb = ReadXlsbBytes(bytes);
  std::size_t index = wb.sheet_count();
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).name() == "dvl") {
      index = i;
    }
  }
  ASSERT_LT(index, wb.sheet_count());
  const Sheet& sheet = wb.sheet(index);
  ASSERT_EQ(sheet.validations().size(), 1U);
  EXPECT_EQ(sheet.validations()[0].formula1, "LET(x,A2,x>0)");
  EXPECT_TRUE(ValidationAccepts(wb, sheet, 1U, 4U));
  ASSERT_TRUE(wb.set_cell_value(index, 2U, 0U, Value::number(-2.0)).has_value());
  EXPECT_FALSE(ValidationAccepts(wb, wb.sheet(index), 2U, 4U));

  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  ExpectNoCallStubs(saved.value(), "Excel xlsb -> model -> xlsb");
}

// The formula1 token stream of each BrtDVal in the first sheet of an xlsb package.
std::vector<std::string> ValidationFormulaTokens(const std::vector<std::uint8_t>& package) {
  io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto sheet = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(sheet));
  std::vector<std::string> out;
  if (!sheet) {
    return out;
  }
  const auto u32 = [](const std::uint8_t* p) {
    return static_cast<std::uint32_t>(p[0]) | (static_cast<std::uint32_t>(p[1]) << 8U) |
           (static_cast<std::uint32_t>(p[2]) << 16U) | (static_cast<std::uint32_t>(p[3]) << 24U);
  };
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(sheet.value())) {
    if (r.type != io::xlsb::kBrtDVal) {
      continue;
    }
    const std::uint8_t* p = r.payload.data;
    // Flags, the sqref (count then 16 bytes a range), four XLWideStrings, then formula1's cce and rgce.
    std::size_t at = 8U + (16U * u32(p + 4));
    for (int i = 0; i < 4; ++i) {
      const std::uint32_t chars = u32(p + at);
      at += 4U + (chars == 0xFFFFFFFFU ? 0U : 2U * chars);
    }
    const std::uint32_t cce = u32(p + at);
    std::ostringstream hex;
    for (std::uint32_t i = 0; i < cce; ++i) {
      hex << "0123456789abcdef"[p[at + 4U + i] >> 4U] << "0123456789abcdef"[p[at + 4U + i] & 0xFU];
    }
    out.push_back(hex.str());
  }
  return out;
}

// A validation's LET evaluates its bindings and body as an array: a use of the name at an operator or call operand is
// array class, and so are a call and a reference computed inside a binding, while a reference bound whole and the
// name taken whole stay reference class. Tokens as Mac Excel 16.118 saves the same custom rule over E2:E7.
TEST(XlsbFeatureRecords, ValidationLetTokensMatchExcel) {
  const std::pair<const char*, const char*> kRows[] = {
      {"LET(x,A2,x+1)>0", "230100000023020000002c00000000fcff63020000001e0100034204ff001e00000d"},
      {"LET(x,A2,ABS(ROUND(x,0))>0)", "230100000023020000002c00000000fcff63020000001e0000611b006118001e00000d4204ff00"},
      {"LET(x,INDEX(A2:B2,1),x>0)",
       "230100000023020000002d0000000000000000fcfffdff1e010022021d0063020000001e00000d4204ff00"},
      {"LET(x,A2+0,x>0)", "230100000023020000006c00000000fcff1e00000363020000001e00000d4204ff00"},
      {"LET(x,ABS(A2),x>0)", "230100000023020000006c00000000fcff61180063020000001e00000d4204ff00"},
      {"LET(x,A2,y,x*2,y>0)",
       "230100000023020000002c00000000fcff230300000063020000001e02000563030000001e00000d4206ff00"},
      {"LET(x,A2:B2,SUM(x*2))>0",
       "230100000023020000002d0000000000000000fcfffdff63020000001e020005191000004204ff001e00000d"},
      {"ISNUMBER(LET(x,A2,x))", "230100000023020000002c00000000fcff23020000004204ff00418000"},
  };
  for (const auto& [formula, tokens] : kRows) {
    SCOPED_TRACE(formula);
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    DataValidation dv;
    dv.ranges.push_back(MergeRange{1, 4, 6, 4});
    dv.type = 7;  // custom
    dv.formula1 = formula;
    sheet.mutable_validations().push_back(dv);
    auto xlsb = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    EXPECT_EQ(ValidationFormulaTokens(xlsb.value()), std::vector<std::string>{tokens});
  }
}

// A rule's formula keeps its spaces, with the tokens and the size field Mac Excel 16.118 saves.
TEST(XlsbFeatureRecords, SpacesOfARuleFormulaAreKept) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 1}, {2, 1}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "1+ SUM(A1,1)>2";
  format.rules.push_back(std::move(rule));
  sheet.mutable_conditional_formats().push_back(std::move(format));
  DataValidation custom;
  custom.ranges.push_back(MergeRange{0, 3, 2, 3});
  custom.type = 7;  // custom
  custom.formula1 = "1+ SUM(A1,1)>2";
  DataValidation whole;
  whole.ranges.push_back(MergeRange{0, 4, 2, 4});
  whole.type = 1;
  whole.formula1 = " SUM(A1,1)";
  whole.formula2 = "10+ SUM(A1,1)";
  sheet.mutable_validations() = {custom, whole};

  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  const std::string cf_rule = RecordPayload(xlsb.value(), "xl/worksheets/sheet1.bin", io::xlsb::kBrtBeginCFRule);
  EXPECT_NE(cf_rule.find("1c 00 00 00 00 00 00 00 00 00 00 00 ff ff ff ff 1a 00 00 00 1e 01 00 2c 00 00 00 00 ff ff "
                         "1e 01 00 19 40 00 01 42 02 04 00 03 1e 02 00 0d "),
            std::string::npos)
      << cf_rule;
  EXPECT_EQ(ValidationFormulaTokens(xlsb.value()),
            (std::vector<std::string>{"1e01002c00000000fdff1e01001940000142020400031e02000d",
                                      "2c00000000fcff1e01001940000142020400"}));

  const Workbook back = ReadXlsbBytes(xlsb.value());
  EXPECT_EQ(back.sheet(0).conditional_formats().at(0).rules.at(0).formula1.value(), "1+ SUM(A1,1)>2");
  ASSERT_EQ(back.sheet(0).validations().size(), 2U);
  EXPECT_EQ(back.sheet(0).validations()[0].formula1, "1+ SUM(A1,1)>2");
  EXPECT_EQ(back.sheet(0).validations()[1].formula1, " SUM(A1,1)");
  EXPECT_EQ(back.sheet(0).validations()[1].formula2, "10+ SUM(A1,1)");
}

// The space and the line feed ahead of a rule's operand, with the tokens Mac Excel 16.118 saves for a rule over C1:C3.
TEST(XlsbFeatureRecords, WhitespaceAheadOfARuleOperandMatchesExcel) {
  const std::vector<std::pair<std::string, std::string>> cases = {
      {"A1>1", "4c 00 00 00 00 fe ff 1e 01 00 0d "},
      {"A1> 1", "4c 00 00 00 00 fe ff 19 40 00 01 1e 01 00 0d "},
      {"A1>\n1", "4c 00 00 00 00 fe ff 19 40 01 01 1e 01 00 0d "}};
  for (const auto& [formula, tokens] : cases) {
    SCOPED_TRACE(formula);
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    cf::ConditionalFormat format;
    format.sqref.push_back({{0, 2}, {2, 2}});
    cf::CFRule rule;
    rule.type = cf::RuleType::Expression;
    rule.priority = 1;
    rule.formula1 = formula;
    format.rules.push_back(std::move(rule));
    sheet.mutable_conditional_formats().push_back(std::move(format));
    auto xlsb = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    const std::string record = RecordPayload(xlsb.value(), "xl/worksheets/sheet1.bin", io::xlsb::kBrtBeginCFRule);
    EXPECT_NE(record.find(tokens), std::string::npos) << record;
    EXPECT_EQ(ReadXlsbBytes(xlsb.value()).sheet(0).conditional_formats().at(0).rules.at(0).formula1.value(), formula);
  }
}

// Mac Excel 16.118 saves a custom validation it opened from a file with a cell formula's classes (the area under `*`
// inside SUM is intersected, 0x45) and one added through the object model with a rule's (0x65).
TEST(XlsbFeatureRecords, CustomValidationClassesFollowHowTheRuleCame) {
  for (const bool loaded : {true, false}) {
    SCOPED_TRACE(loaded ? "loaded" : "entered");
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    DataValidation dv;
    dv.ranges.push_back(MergeRange{1, 4, 6, 4});
    dv.type = 7;  // custom
    dv.formula1 = "SUM($A$1:$A$3*2)>5";
    dv.loaded = loaded;
    sheet.mutable_validations().push_back(dv);
    auto xlsb = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    const std::string area = loaded ? "45" : "65";
    EXPECT_EQ(ValidationFormulaTokens(xlsb.value()),
              std::vector<std::string>{area + "0000000002000000000000001e020005191000001e05000d"});
  }
}

// Mac Excel 16.118 keeps the classes an .xlsb record carried when it saves that workbook to .xlsb again, whichever
// route wrote them.
TEST(XlsbFeatureRecords, CustomValidationReadFromXlsbKeepsItsClasses) {
  for (const bool loaded : {true, false}) {
    SCOPED_TRACE(loaded ? "cell classes" : "rule classes");
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    DataValidation dv;
    dv.ranges.push_back(MergeRange{1, 4, 6, 4});
    dv.type = 7;  // custom
    dv.formula1 = "SUM($A$1:$A$3*2)>5";
    dv.loaded = loaded;
    sheet.mutable_validations().push_back(dv);
    auto first = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
    const Workbook reread = ReadXlsbBytes(first.value());
    ASSERT_EQ(reread.sheet(0).validations().size(), 1U);
    EXPECT_FALSE(reread.sheet(0).validations().front().read_classes.empty());
    auto second = io::xlsb::write_xlsb(reread);
    ASSERT_TRUE(static_cast<bool>(second)) << second.error().message();
    EXPECT_EQ(ValidationFormulaTokens(second.value()), ValidationFormulaTokens(first.value()));
  }
}

// A list validation's source is a reference: a call at its root, LET included, takes reference class. Below the
// root a reference takes its slot's class (`ABS(A2)` value class, as Mac Excel 365 writes it).
TEST(XlsbFeatureRecords, ListValidationRootTakesReferenceClass) {
  const std::pair<const char*, const char*> kRows[] = {
      {"A2:B2", "2d0000000000000000fcfffdff"},
      {"LET(x,A2:B2,x)", "230100000023020000002d0000000000000000fcfffdff23020000002204ff00"},
      {"LET(x,1,A2:B2)", "230100000023020000001e01002d0000000000000000fcfffdff2204ff00"},
      {"CHOOSE(1,A2:B2)", "1e010019040100040015002d0000000000000000fcfffdff1908030022026400"},
      {"INDEX(A2:B2,1,0)", "2d0000000000000000fcfffdff1e01001e000022031d00"},
      {"IF(TRUE,A2:B2)", "1d01190211002d0000000000000000fcfffdff1908030022020100"},
      {"$A$2:$B$2", "25010000000100000000000100"},
      // OFFSET's volatile mark is compared by kind alone: its data bytes are not a fixed value.
      {"OFFSET(A2,0,0,1,2)", "2c00000000fcff1e00001e00001e01001e020022054e00"},
      {"INDEX(A2:B2,ABS(A2))", "2d0000000000000000fcfffdff4c00000000fcff41180022021d00"},
  };
  for (const auto& [formula, tokens] : kRows) {
    SCOPED_TRACE(formula);
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    DataValidation dv;
    dv.ranges.push_back(MergeRange{1, 4, 6, 4});
    dv.type = 3;  // list
    dv.formula1 = formula;
    sheet.mutable_validations().push_back(dv);
    auto xlsb = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    const std::vector<std::string> written = ValidationFormulaTokens(xlsb.value());
    ASSERT_EQ(written.size(), 1U);
    const std::string& got = written.front();
    EXPECT_EQ(got.rfind("1901", 0) == 0 ? got.substr(8U) : got, tokens);
  }
}

TEST(XlsbFeatureRecords, WorkbookProtectionMatchesExcelsXlsxElement) {
  const Workbook legacy = ReadXlsbBytes(ReadFileBytes(FixturePath("prot", "xlsb")));
  EXPECT_EQ(legacy.workbook_protection_xml(), "<workbookProtection lockStructure=\"1\"/>");
  const Workbook hashed = ReadXlsbBytes(ReadFileBytes(FixturePath("excelprot", "xlsb")));
  EXPECT_EQ(hashed.workbook_protection_xml(),
            "<workbookProtection workbookAlgorithmName=\"SHA-512\" "
            "workbookHashValue=\"YhLLtvALkasOXe1ZYvzxNtMgaAj2ywh3OdVST63BDWPewtyR2NZPdIBHYYguN/5vxAfbiBRXywV69D95/"
            "ehrpQ==\" workbookSaltValue=\"1Ha2LwKiFItTdyxsunmdgQ==\" workbookSpinCount=\"100000\" "
            "lockStructure=\"1\"/>");
}

TEST(XlsbFeatureRecords, ModelEditsReachTheSavedFile) {
  Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath("base", "xlsb")));
  Sheet& sheet = wb.sheet(0);
  ASSERT_FALSE(sheet.conditional_formats().empty());
  ASSERT_FALSE(sheet.validations().empty());
  sheet.mutable_conditional_formats().pop_back();
  sheet.mutable_conditional_formats().front().rules.front().priority = 42;
  sheet.mutable_validations().front().prompt_message = "edited";
  sheet.mutable_protection().enabled = true;
  sheet.mutable_protection().sheet = true;
  sheet.mutable_protection().legacy_password = "CC1A";
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  Workbook back = ReadXlsbBytes(written.value());
  // A saved block lists its rules by priority, so the re-prioritised rule moves last.
  auto& edited_rules = sheet.mutable_conditional_formats().front().rules;
  std::stable_sort(edited_rules.begin(), edited_rules.end(),
                   [](const cf::CFRule& lhs, const cf::CFRule& rhs) { return lhs.priority < rhs.priority; });
  // The removed block's dxf is no longer saved, so the surviving ids are
  // renumbered; each must still name the same record.
  const auto one_dxf = [](const StylesTable& styles, std::uint32_t id) {
    StylesTable single;
    single.dxfs.push_back(styles.dxfs.at(id));
    return DescribeDxfs(single);
  };
  auto& back_blocks = back.sheet(0).mutable_conditional_formats();
  const auto& model_blocks = wb.sheet(0).conditional_formats();
  ASSERT_EQ(back_blocks.size(), model_blocks.size());
  for (std::size_t b = 0; b < back_blocks.size(); ++b) {
    ASSERT_EQ(back_blocks[b].rules.size(), model_blocks[b].rules.size());
    for (std::size_t r = 0; r < back_blocks[b].rules.size(); ++r) {
      auto& saved_id = back_blocks[b].rules[r].dxf_id;
      const auto& model_id = model_blocks[b].rules[r].dxf_id;
      ASSERT_EQ(saved_id.has_value(), model_id.has_value());
      if (saved_id) {
        EXPECT_EQ(one_dxf(back.styles(), *saved_id), one_dxf(wb.styles(), *model_id));
        saved_id = model_id;
      }
    }
  }
  EXPECT_EQ(DescribeFeatures(back), DescribeFeatures(wb));
  EXPECT_EQ(back.sheet(0).conditional_formats().front().rules.back().priority, 42);
  EXPECT_EQ(back.sheet(0).protection().legacy_password, "CC1A");
}

// Every CF block of an .xlsx source reaches the .xlsb, the ones whose rules
// reference a dxf included: the generated styles part carries the dxfs.
TEST(XlsbFeatureRecords, XlsxSourcedFeaturesAreWrittenToXlsb) {
  const Workbook from_xlsx = ReadXlsx("base");
  auto written = io::xlsb::write_xlsb_with_result(from_xlsx);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value().bytes);
  EXPECT_EQ(DescribeCf(back.sheet(0)), DescribeCf(from_xlsx.sheet(0)));
  EXPECT_EQ(DescribeDv(back.sheet(0)), DescribeDv(from_xlsx.sheet(0)));
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value().bytes))));
  auto styles = zip.read_entry("xl/styles.bin");
  ASSERT_TRUE(static_cast<bool>(styles));
  EXPECT_EQ(DxfRecords(SpanOf(styles.value())).size(), from_xlsx.styles().dxfs.size());
}

/// The `<sheetProtection>` element of the first sheet of an `.xlsx` save of `wb`, empty when there is none.
std::string XlsxSheetProtection(const Workbook& wb) {
  auto written = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  if (!written) {
    return std::string();
  }
  io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value()))));
  auto part = zip.read_entry("xl/worksheets/sheet1.xml");
  EXPECT_TRUE(static_cast<bool>(part));
  if (!part) {
    return std::string();
  }
  const std::string xml(part.value().begin(), part.value().end());
  const std::size_t at = xml.find("<sheetProtection");
  return at == std::string::npos ? std::string() : xml.substr(at, xml.find("/>", at) + 2U - at);
}

// The xlsx reader keeps a `<sheetProtection>` without sheet="1" (enabled, sheet off); the xlsb records
// carry it as an fLocked-clear pair that reads back to the same state.
TEST(XlsbFeatureRecords, UnlockedSheetProtectionSurvivesAnXlsbRoundTrip) {
  Workbook wb = Workbook::create();
  SheetProtection& p = wb.sheet(0).mutable_protection();
  p.enabled = true;
  p.sheet = false;
  p.legacy_password = "CC1A";
  p.algorithm_name = "SHA-512";
  p.hash_value = "AAECAwQFBgc=";
  p.salt_value = "CAkKCwwNDg8=";
  p.spin_count = 100000U;
  p.format_cells = false;
  p.sort = false;
  const std::string expected = XlsxSheetProtection(wb);
  ASSERT_FALSE(expected.empty());
  auto written = io::xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(written.value().diagnostics.deferred_feature_count, 0U);
  const Workbook back = ReadXlsbBytes(written.value().bytes);
  const SheetProtection& q = back.sheet(0).protection();
  EXPECT_TRUE(q.enabled);
  EXPECT_FALSE(q.sheet);
  EXPECT_EQ(q.legacy_password, "CC1A");
  EXPECT_EQ(q.algorithm_name, "SHA-512");
  EXPECT_EQ(q.hash_value, "AAECAwQFBgc=");
  EXPECT_EQ(q.salt_value, "CAkKCwwNDg8=");
  EXPECT_EQ(q.spin_count, 100000U);
  EXPECT_EQ(XlsxSheetProtection(back), expected);
}

// Mac Excel 16.118 saves a legacy password as the value of its leading hex digits, none when there are none or the
// text is over four characters, the protection kept: ZZZZ, 12345, 01234 and 0000 save with no password, 12G4 as
// 0012.
TEST(XlsbFeatureRecords, LegacyPasswordSavesAsItsLeadingHexValue) {
  EXPECT_EQ(io::legacy_password_verifier("ZZZZ"), 0U);
  EXPECT_EQ(io::legacy_password_verifier("12G4"), 0x12U);
  EXPECT_EQ(io::legacy_password_verifier("12345"), 0U);
  EXPECT_EQ(io::legacy_password_verifier("01234"), 0U);
  EXPECT_EQ(io::legacy_password_verifier("cc1a"), 0xCC1AU);
  EXPECT_EQ(io::saved_legacy_password("CC1A"), "CC1A");
  EXPECT_EQ(io::saved_legacy_password("12G4"), "0012");
  EXPECT_EQ(io::saved_legacy_password("ZZZZ"), "");
  EXPECT_EQ(io::saved_legacy_password("12345"), "");
  EXPECT_EQ(io::saved_legacy_password("01234"), "");
  EXPECT_EQ(io::saved_legacy_password("0000"), "");
  struct Row {
    const char* typed;
    const char* saved;
  };
  for (const Row& row : {Row{"ZZZZ", ""}, Row{"12G4", "0012"}, Row{"12345", ""}, Row{"01234", ""}, Row{"0000", ""}}) {
    SCOPED_TRACE(row.typed);
    Workbook wb = Workbook::create();
    SheetProtection& p = wb.sheet(0).mutable_protection();
    p.enabled = true;
    p.sheet = true;
    p.legacy_password = row.typed;
    wb.set_workbook_protection_xml(std::string("<workbookProtection workbookPassword=\"") + row.typed +
                                   "\" lockStructure=\"1\"/>");
    ProtectedRange range;
    range.name = "R1";
    range.sqref = "A1:B2";
    range.password = row.typed;
    io::write_protected_ranges(wb.sheet(0).mutable_raw_extensions(), {range});
    const std::string book = std::string("<workbookProtection") +
                             (*row.saved != '\0' ? std::string(" workbookPassword=\"") + row.saved + "\"" : "") +
                             " lockStructure=\"1\"/>";

    auto as_xlsb = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsb)) << as_xlsb.error().message();
    const Workbook from_xlsb = ReadXlsbBytes(as_xlsb.value().bytes);
    EXPECT_TRUE(from_xlsb.sheet(0).protection().enabled);
    EXPECT_TRUE(from_xlsb.sheet(0).protection().sheet);
    EXPECT_EQ(from_xlsb.sheet(0).protection().legacy_password, row.saved);
    EXPECT_EQ(from_xlsb.workbook_protection_xml(), book);
    const std::vector<ProtectedRange> xlsb_ranges = io::read_protected_ranges(from_xlsb.sheet(0).raw_extensions());
    ASSERT_EQ(xlsb_ranges.size(), 1U);
    EXPECT_EQ(xlsb_ranges[0].password, row.saved);

    auto as_xlsx = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsx)) << as_xlsx.error().message();
    auto from_xlsx = io::read_ooxml(SpanOf(as_xlsx.value()));
    ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
    const Workbook& back = from_xlsx.value().workbook;
    EXPECT_EQ(back.sheet(0).protection().legacy_password, row.saved);
    EXPECT_EQ(back.workbook_protection_xml(), book);
    const std::vector<ProtectedRange> xlsx_ranges = io::read_protected_ranges(back.sheet(0).raw_extensions());
    ASSERT_EQ(xlsx_ranges.size(), 1U);
    EXPECT_EQ(xlsx_ranges[0].password, row.saved);
    // The model keeps the typed text; only the saved file changes.
    EXPECT_EQ(wb.sheet(0).protection().legacy_password, row.typed);
  }
}

// Mac Excel saves a file-sharing user name only beside a reservation password, in both formats; the reservation
// password saves by the legacy password rule. An element left with nothing to say is not saved.
TEST(XlsbFeatureRecords, FileSharingUserNameIsSavedOnlyWithAReservation) {
  struct Row {
    const char* set;
    const char* saved;
  };
  const Row rows[] = {
      {"<fileSharing readOnlyRecommended=\"1\" userName=\"user\"/>", "<fileSharing readOnlyRecommended=\"1\"/>"},
      {"<fileSharing readOnlyRecommended=\"1\" userName=\"user\" reservationPassword=\"C99D\"/>",
       "<fileSharing readOnlyRecommended=\"1\" userName=\"user\" reservationPassword=\"C99D\"/>"},
      {"<fileSharing readOnlyRecommended=\"1\" userName=\"user\" reservationPassword=\"12G4\"/>",
       "<fileSharing readOnlyRecommended=\"1\" userName=\"user\" reservationPassword=\"0012\"/>"},
      {"<fileSharing readOnlyRecommended=\"1\" userName=\"user\" reservationPassword=\"ZZZZ\"/>",
       "<fileSharing readOnlyRecommended=\"1\"/>"},
      {"<fileSharing userName=\"user\" reservationPassword=\"0000\"/>", ""},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.set);
    Workbook wb = Workbook::create();
    wb.set_file_sharing_xml(row.set);
    auto as_xlsb = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsb)) << as_xlsb.error().message();
    EXPECT_EQ(ReadXlsbBytes(as_xlsb.value().bytes).file_sharing_xml(), row.saved);
    auto as_xlsx = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsx)) << as_xlsx.error().message();
    auto from_xlsx = io::read_ooxml(SpanOf(as_xlsx.value()));
    ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
    EXPECT_EQ(from_xlsx.value().workbook.file_sharing_xml(), row.saved);
    EXPECT_EQ(wb.file_sharing_xml(), row.set);
  }
}

// A bare `<sheetProtection/>` writes Excel's unprotected record, so the save reports it rather than dropping it.
TEST(XlsbFeatureRecords, BareSheetProtectionIsCountedAsDeferred) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_protection().enabled = true;
  auto written = io::xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(written.value().diagnostics.deferred_feature_count, 1U);
  EXPECT_FALSE(ReadXlsbBytes(written.value().bytes).sheet(0).protection().enabled);
}

constexpr std::uint16_t kDVal = 64;
constexpr std::uint16_t kBeginDVals = 573;
constexpr std::uint16_t kEndDVals = 574;
constexpr std::uint16_t kDVal14 = 1053;
constexpr std::uint16_t kBeginDVals14 = 1054;
constexpr std::uint16_t kEndDVals14 = 1154;
const char* const kM7Sheet3 = "xl/worksheets/sheet2.bin";

std::string M7Path(const char* ext) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/structural_ref_m7." + ext;
}

std::string Hex(io::ByteSpan bytes) {
  std::string out;
  for (std::size_t i = 0; i < bytes.size; ++i) {
    char hex[4];
    std::snprintf(hex, sizeof(hex), "%02x ", bytes.data[i]);
    out += hex;
  }
  return out;
}

/// Payloads of every `type` record in `part`, hex-encoded, in stream order.
std::vector<std::string> RecordPayloads(const std::vector<std::uint8_t>& xlsb, const std::string& part,
                                        std::uint16_t type) {
  std::vector<std::string> out;
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    ADD_FAILURE() << "zip open failed";
    return out;
  }
  auto body = zip.read_entry(part);
  if (!body) {
    ADD_FAILURE() << "missing part " << part;
    return out;
  }
  io::ByteSpan cursor = SpanOf(body.value());
  while (cursor.size != 0U) {
    auto rec = io::xlsb::read_record(cursor);
    if (!rec) {
      ADD_FAILURE() << "record walk failed";
      break;
    }
    if (rec.value().type == type) {
      out.push_back(Hex(rec.value().payload));
    }
  }
  return out;
}

// Measured: Excel marks both halves of a pivot table's data bar as pivot-scoped.
TEST(XlsbFeatureRecords, TheX14HalfOfAPivotDataBarIsPivotScoped) {
  for (const bool pivot : {false, true}) {
    SCOPED_TRACE(pivot);
    Workbook wb = ReadXlsx("x14bars");
    for (cf::ConditionalFormat& format : wb.sheet(0).mutable_conditional_formats()) {
      format.pivot_scope = pivot;
    }
    auto written = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    const std::vector<std::string> heads = RecordPayloads(written.value(), "xl/worksheets/sheet1.bin", 1046);
    ASSERT_FALSE(heads.empty());
    for (const std::string& head : heads) {
      ASSERT_GE(head.size(), 12U);
      EXPECT_EQ(head.substr(head.size() - 12U), pivot ? "01 00 00 00 " : "00 00 00 00 ");
    }
  }
}

// Both halves of a loaded data bar state an edited threshold or show-value, so the bar reads back as edited.
TEST(XlsbFeatureRecords, EditedDataBarThresholdsAndShowValueReachTheX14Half) {
  Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath("x14bars", "xlsb")));
  std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).mutable_conditional_formats();
  ASSERT_EQ(formats.size(), 5U);
  formats[0].rules[0].data_bar->min = {cf::CfvoType::Number, "3", true};
  formats[1].rules[0].data_bar->min = {cf::CfvoType::Min, "", true};
  formats[2].rules[0].data_bar->max = {cf::CfvoType::Formula, "$K$1", true};
  formats[3].rules[0].data_bar->show_value = !formats[3].rules[0].data_bar->show_value;
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  EXPECT_EQ(DescribeFeatures(back), DescribeFeatures(wb));
  const std::vector<cf::ConditionalFormat>& read = back.sheet(0).conditional_formats();
  ASSERT_EQ(read.size(), 5U);
  EXPECT_EQ(read[1].rules[0].data_bar->min.type, cf::CfvoType::Min);
  EXPECT_EQ(read[3].rules[0].data_bar->border, formats[3].rules[0].data_bar->border);
  // The first bar's x14 threshold is the number 3, not the automatic bound it was loaded with.
  const std::vector<std::string> thresholds = RecordPayloads(written.value(), "xl/worksheets/sheet1.bin", 1050);
  ASSERT_FALSE(thresholds.empty());
  EXPECT_EQ(thresholds[0].substr(0, 48), "00 00 00 00 01 00 00 00 00 00 00 00 00 00 08 40 ");
}

// The x14 halves of the data bars of one block stay in one block when the block moves.
TEST(XlsbFeatureRecords, MovedDataBarsOfOneBlockShareAnX14Block) {
  constexpr const char* kPart = "xl/worksheets/sheet1.bin";
  Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath("x14bars", "xlsb")));
  std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).mutable_conditional_formats();
  ASSERT_EQ(formats.size(), 5U);
  formats[0].rules.push_back(formats[1].rules.at(0));
  formats.erase(formats.begin() + 1);
  auto joined = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(joined)) << joined.error().message();
  Workbook back = ReadXlsbBytes(joined.value());
  std::vector<cf::ConditionalFormat>& loaded = back.sheet(0).mutable_conditional_formats();
  std::rotate(loaded.begin(), loaded.begin() + 1, loaded.end());
  loaded.back().sqref = {{{20, 7}, {24, 7}}};
  auto moved = io::xlsb::write_xlsb(back);
  ASSERT_TRUE(static_cast<bool>(moved)) << moved.error().message();
  EXPECT_EQ(CountRecords(moved.value(), kPart, 1048), 5U);
  EXPECT_EQ(CountRecords(moved.value(), kPart, 1046), 4U);
  EXPECT_EQ(DescribeFeatures(ReadXlsbBytes(moved.value())), DescribeFeatures(back));
}

// The x14 half of a data bar covers the cells its legacy half does.
TEST(XlsbFeatureRecords, AMovedDataBarTakesItsX14HalfAlong) {
  constexpr const char* kPart = "xl/worksheets/sheet1.bin";
  Workbook wb = ReadXlsbBytes(ReadFileBytes(FixturePath("x14bars", "xlsb")));
  std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).mutable_conditional_formats();
  ASSERT_EQ(formats.size(), 5U);
  // Blocks are written by their first cell, so the moved one comes last.
  std::rotate(formats.begin() + 1, formats.begin() + 2, formats.end());
  formats.back().sqref = {{{20, 7}, {24, 7}}};
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(CountRecords(written.value(), kPart, 1048), 5U);
  EXPECT_EQ(CountRecords(written.value(), kPart, 1046), 5U);
  const Workbook back = ReadXlsbBytes(written.value());
  EXPECT_EQ(DescribeFeatures(back), DescribeFeatures(wb));
  // The head of an x14 block holds each range as its first and last row, then its first and last column.
  std::size_t over_new_ranges = 0;
  for (const std::string& head : RecordPayloads(written.value(), kPart, 1046)) {
    over_new_ranges += head.find("14 00 00 00 18 00 00 00 07 00 00 00 07 00 00 00 ") != std::string::npos ? 1U : 0U;
  }
  EXPECT_EQ(over_new_ranges, 1U);
}

/// The validation records of `part` that the model owns, one list per kind.
std::vector<std::vector<std::string>> ValidationRecords(const std::vector<std::uint8_t>& xlsb,
                                                        const std::string& part) {
  std::vector<std::vector<std::string>> out;
  for (const std::uint16_t type : {kBeginDVals, kDVal, kBeginDVals14, kDVal14, kEndDVals14}) {
    out.push_back(RecordPayloads(xlsb, part, type));
  }
  return out;
}

TEST(XlsbDv14, LoadsToTheModelOfExcelsXlsx) {
  const Workbook from_xlsb = ReadXlsbBytes(ReadFileBytes(M7Path("xlsb")));
  const std::vector<std::uint8_t> xlsx = ReadFileBytes(M7Path("xlsx"));
  auto from_xlsx = io::read_ooxml(SpanOf(xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  EXPECT_EQ(DescribeFeatures(from_xlsb), DescribeFeatures(from_xlsx.value().workbook));

  const std::vector<DataValidation>& dvs = from_xlsb.sheet(1).validations();
  ASSERT_EQ(dvs.size(), 5U);
  EXPECT_EQ(dvs[3].type, 3U);
  EXPECT_EQ(Canonical(dvs[3].formula1), Canonical(std::string("Sheet1!$A$1:$A$3")));
  ASSERT_EQ(dvs[3].ranges.size(), 1U);
  EXPECT_EQ(dvs[3].ranges[0].first_row, 3U);
  EXPECT_EQ(dvs[3].ranges[0].first_col, 6U);
  EXPECT_FALSE(dvs[3].allow_blank);
  EXPECT_TRUE(dvs[3].show_dropdown);
  EXPECT_EQ(dvs[4].type, 7U);
  EXPECT_EQ(Canonical(dvs[4].formula1), Canonical(std::string("Sheet1!$A$1>0")));
  EXPECT_TRUE(dvs[4].formula2.empty());
  ASSERT_EQ(dvs[4].ranges.size(), 1U);
  EXPECT_EQ(dvs[4].ranges[0].first_row, 4U);
}

// An engine save keeps Excel's split and Excel's bytes: the own-sheet
// validations in BrtDVal with a count of 3, G4 and G5 in BrtDVal14.
TEST(XlsbDv14, EngineSaveRoutesCrossSheetValidationsToDv14) {
  const std::vector<std::uint8_t> source = ReadFileBytes(M7Path("xlsb"));
  const Workbook wb = ReadXlsbBytes(source);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const auto records = ValidationRecords(written.value(), kM7Sheet3);
  EXPECT_EQ(records, ValidationRecords(source, kM7Sheet3));
  EXPECT_EQ(records[1].size(), 3U);
  EXPECT_EQ(records[3].size(), 2U);

  const Workbook back = ReadXlsbBytes(written.value());
  EXPECT_EQ(DescribeFeatures(back), DescribeFeatures(wb));
  auto again = io::xlsb::write_xlsb(back);
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  EXPECT_EQ(ValidationRecords(again.value(), kM7Sheet3), records);
}

// A BrtDVal14 formula stored with an empty token list reads as absent, as in BrtDVal, and the validation stays in
// the model.
TEST(XlsbDv14, EmptyFormulaReadsAsAbsent) {
  const std::vector<std::uint8_t> package = ReadFileBytes(M7Path("xlsb"));
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry(kM7Sheet3);
  ASSERT_TRUE(static_cast<bool>(part));
  std::vector<std::uint8_t> stream;
  std::size_t seen = 0;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(part.value())) {
    if (r.type == kDVal14 && ++seen == 2U) {
      // G5's one FRTFormula starts at offset 36 (flags, cce, cb, then its 13-byte rgce); cce and cb become 0.
      ASSERT_EQ(r.payload.size, 81U);
      std::vector<std::uint8_t> payload(r.payload.data, r.payload.data + 40);
      payload.insert(payload.end(), 8U, std::uint8_t{0});
      payload.insert(payload.end(), r.payload.data + 61, r.payload.data + r.payload.size);
      io::xlsb::emit_record(stream, r.type, payload);
      continue;
    }
    io::xlsb::emit_record(stream, r.type, r.payload);
  }
  ASSERT_EQ(seen, 2U);
  const Workbook wb = ReadXlsbBytes(io::xlsb::RepackWithEntries(package, {{kM7Sheet3, stream}}));
  const std::vector<DataValidation>& dvs = wb.sheet(1).validations();
  ASSERT_EQ(dvs.size(), 5U);
  EXPECT_EQ(dvs[4].type, 7U);
  EXPECT_TRUE(dvs[4].formula1.empty());
  EXPECT_TRUE(dvs[4].formula2.empty());
  ASSERT_EQ(dvs[4].ranges.size(), 1U);
  EXPECT_EQ(dvs[4].ranges[0].first_row, 4U);
  EXPECT_EQ(dvs[4].ranges[0].first_col, 6U);
}

/// Sheets S1 and Data with one validation over S1!C1:C3: whole between `f1` / `f2`, or custom `f1` when `f2` is empty.
Workbook ValidationBook(const std::string& f1, const std::string& f2) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("S1");
  wb.add_sheet("Data");
  DataValidation dv;
  dv.ranges.push_back(MergeRange{0, 2, 2, 2});
  dv.type = f2.empty() ? 7U : 1U;
  dv.formula1 = f1;
  dv.formula2 = f2;
  dv.show_error_message = true;
  wb.sheet(0).mutable_validations().push_back(std::move(dv));
  return wb;
}

std::uint32_t LoadU32(const std::string& hex, std::size_t at) {
  std::uint32_t out = 0;
  for (std::size_t i = 0; i < 4U; ++i) {
    out |= static_cast<std::uint32_t>(std::strtoul(hex.substr((at + i) * 3U, 2U).c_str(), nullptr, 16)) << (8U * i);
  }
  return out;
}

// A loaded validation with an emptied formula saves as Mac Excel 365 saves it: a BrtDVal14 listing the remaining
// formula alone with only its own slot bit, and one left with no formula as a BrtDVal with none.
TEST(XlsbDv14, ValidationWithAnEmptyFormulaSavesTheShapeExcelSaves) {
  const char* const part = "xl/worksheets/sheet1.bin";
  struct Shape {
    const char* f1;
    const char* f2;
    std::size_t slot;
    std::uint32_t bits;
  };
  // Slot bits of BrtDVal14's flag word: formula 1 present, formula 2 present.
  const std::uint32_t kSlot1 = 1U << 24U;
  const std::uint32_t kSlot2 = 1U << 25U;
  for (const Shape& shape : {Shape{"Data!$B$1", "Data!$B$2", 0, kSlot2}, Shape{"Data!$B$1", "Data!$B$2", 1, kSlot1},
                             Shape{"Data!$B$1>0", "", 0, 0U}}) {
    auto written = io::xlsb::write_xlsb(ValidationBook(shape.f1, shape.f2));
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    ASSERT_EQ(RecordPayloads(written.value(), part, kDVal).size(), 0U) << shape.slot << shape.f2;
    io::ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value()))));
    auto body = zip.read_entry(part);
    ASSERT_TRUE(static_cast<bool>(body));
    std::vector<std::uint8_t> stream;
    std::size_t seen = 0;
    for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
      if (r.type != kDVal14) {
        io::xlsb::emit_record(stream, r.type, r.payload);
        continue;
      }
      ++seen;
      // The FRTHeader, then one FRTSqref of one range, the formula count and (flags, cce, cb, rgce, rgcb) per formula;
      // the emptied one keeps its flags and gets cce and cb 0.
      std::vector<std::uint8_t> p(r.payload.data, r.payload.data + r.payload.size);
      std::size_t at = 36U;
      for (std::size_t i = 0; i < shape.slot; ++i) {
        at += 12U + U32At(p, at + 4U) + U32At(p, at + 8U);
      }
      const std::size_t end = at + 12U + U32At(p, at + 4U) + U32At(p, at + 8U);
      p.erase(p.begin() + static_cast<std::ptrdiff_t>(at + 4U), p.begin() + static_cast<std::ptrdiff_t>(end));
      p.insert(p.begin() + static_cast<std::ptrdiff_t>(at + 4U), 8U, std::uint8_t{0});
      io::xlsb::emit_record(stream, r.type, p);
    }
    ASSERT_EQ(seen, 1U);
    auto saved = io::xlsb::write_xlsb(ReadXlsbBytes(io::xlsb::RepackWithEntries(written.value(), {{part, stream}})));
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const std::vector<std::string> dv14 = RecordPayloads(saved.value(), part, kDVal14);
    const std::vector<std::string> dv = RecordPayloads(saved.value(), part, kDVal);
    if (shape.bits == 0U) {
      EXPECT_TRUE(dv14.empty());
      ASSERT_EQ(dv.size(), 1U);
      // cce and cb of both formulas close the record.
      std::string zeros;
      for (std::size_t i = 0; i < 16U; ++i) {
        zeros += "00 ";
      }
      EXPECT_EQ(dv[0].substr(dv[0].size() - zeros.size()), zeros);
      continue;
    }
    EXPECT_TRUE(dv.empty()) << shape.slot;
    ASSERT_EQ(dv14.size(), 1U) << shape.slot;
    ASSERT_EQ(LoadU32(dv14[0], 32U), 1U) << shape.slot;
    const std::size_t flags_at = 36U + 12U + LoadU32(dv14[0], 40U) + LoadU32(dv14[0], 44U);
    EXPECT_EQ(LoadU32(dv14[0], flags_at) & (kSlot1 | kSlot2), shape.bits) << shape.slot;
  }
}

// An .xlsx validation with an empty first formula, legacy or x14, saves as Mac Excel 365 saves it: a legacy
// validation holding formula 2 alone, with no x14 copy.
TEST(XlsbDv14, XlsxValidationWithAnEmptyFirstFormulaSavesFormula2Alone) {
  const std::string part = "xl/worksheets/sheet1.xml";
  const std::pair<const char*, const char*> books[] = {{"1", "<formula1>1</formula1>"},
                                                       {"Data!$B$1", "<xm:f>Data!$B$1</xm:f>"}};
  for (const auto& [first, element] : books) {
    auto written = io::write_ooxml(ValidationBook(first, "10"));
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    io::ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value()))));
    auto body = zip.read_entry(part);
    ASSERT_TRUE(static_cast<bool>(body));
    std::string xml(body.value().begin(), body.value().end());
    const std::size_t at = xml.find(element);
    ASSERT_NE(at, std::string::npos) << first;
    xml.replace(at, std::string(element).size(), first[0] == '1' ? "<formula1/>" : "<xm:f></xm:f>");
    const std::vector<std::uint8_t> patched =
        io::xlsb::RepackWithEntries(written.value(), {{part, std::vector<std::uint8_t>(xml.begin(), xml.end())}});
    auto loaded = io::read_ooxml(SpanOf(patched));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto saved = io::write_ooxml(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    io::ZipReader saved_zip;
    ASSERT_TRUE(static_cast<bool>(saved_zip.open(SpanOf(saved.value()))));
    auto saved_body = saved_zip.read_entry(part);
    ASSERT_TRUE(static_cast<bool>(saved_body));
    const std::string out(saved_body.value().begin(), saved_body.value().end());
    EXPECT_NE(out.find("<formula2>10</formula2></dataValidation>"), std::string::npos) << first << out;
    EXPECT_EQ(out.find("<formula1"), std::string::npos) << first;
    EXPECT_EQ(out.find("x14:dataValidation"), std::string::npos) << first;
  }
}

// Validations from the .xlsx twin carry no retained records; the writer
// builds the BrtDVal14 container itself.
TEST(XlsbDv14, XlsxSourcedCrossSheetValidationsAreWrittenAsDv14) {
  const std::vector<std::uint8_t> xlsx = ReadFileBytes(M7Path("xlsx"));
  auto from_xlsx = io::read_ooxml(SpanOf(xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  const Workbook& wb = from_xlsx.value().workbook;
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const auto records = ValidationRecords(written.value(), kM7Sheet3);
  const auto excel = ValidationRecords(ReadFileBytes(M7Path("xlsb")), kM7Sheet3);
  EXPECT_EQ(records[0], excel[0]);
  EXPECT_EQ(records[1], excel[1]);
  EXPECT_EQ(records[2], excel[2]);
  EXPECT_EQ(records[3].size(), 2U);
  EXPECT_EQ(records[4].size(), 1U);
  EXPECT_EQ(DescribeFeatures(ReadXlsbBytes(written.value())), DescribeFeatures(wb));
}

// A BrtDVal14 the reader cannot adopt (here one with a flag bit outside the
// model) is written back byte for byte beside the adopted one.
TEST(XlsbDv14, UnadoptableRecordSurvivesASave) {
  Workbook wb = ReadXlsbBytes(ReadFileBytes(M7Path("xlsb")));
  Sheet& sheet = wb.sheet(1);
  XlsbSheetTail tail = sheet.xlsb_tail();
  std::vector<io::ByteSpan> dv14;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(tail.after_hyperlinks)) {
    if (r.type == kDVal14) {
      dv14.push_back(r.payload);
    }
  }
  ASSERT_EQ(dv14.size(), 2U);
  ASSERT_EQ(dv14[1].size, 81U);
  // G5's flag word follows the FRTHeader, its FRTSqref and its 13-byte
  // formula, at payload offset 61; bit 31 is unused.
  const std::size_t g5 = static_cast<std::size_t>(dv14[1].data - tail.after_hyperlinks.data());
  tail.after_hyperlinks[g5 + 64U] |= 0x80U;
  const std::string patched = Hex(io::ByteSpan{tail.after_hyperlinks.data() + g5, 81U});
  sheet.set_xlsb_tail(std::move(tail));
  // The reader would not have adopted it.
  sheet.mutable_validations().pop_back();

  const std::vector<std::string> excel = RecordPayloads(ReadFileBytes(M7Path("xlsb")), kM7Sheet3, kDVal14);
  ASSERT_EQ(excel.size(), 2U);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(RecordPayloads(written.value(), kM7Sheet3, kDVal14), (std::vector<std::string>{excel[0], patched}));
  EXPECT_EQ(RecordPayloads(written.value(), kM7Sheet3, kBeginDVals14),
            RecordPayloads(ReadFileBytes(M7Path("xlsb")), kM7Sheet3, kBeginDVals14));

  const Workbook back = ReadXlsbBytes(written.value());
  EXPECT_EQ(back.sheet(1).validations().size(), 4U);
  auto again = io::xlsb::write_xlsb(back);
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  EXPECT_EQ(RecordPayloads(again.value(), kM7Sheet3, kDVal14), (std::vector<std::string>{excel[0], patched}));
}

// A BrtDVal covering no cells has no anchor for its formulas, so it stays out of the model and is kept as read.
TEST(XlsbFeatureRecords, ValidationWithAnEmptySqrefSurvivesASave) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  DataValidation dv;
  dv.ranges.push_back(MergeRange{1, 4, 6, 4});
  dv.type = 1;  // whole
  dv.formula1 = "1";
  dv.formula2 = "10";
  sheet.mutable_validations().push_back(dv);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();

  const char* const part = "xl/worksheets/sheet1.bin";
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value()))));
  auto body = zip.read_entry(part);
  ASSERT_TRUE(static_cast<bool>(body));
  std::vector<std::uint8_t> patched;
  std::string patched_payload;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
    if (r.type != kDVal) {
      io::xlsb::append_record(patched, body.value(), r);
      continue;
    }
    // Flags, then the sqref: a count and one 16-byte range.
    std::vector<std::uint8_t> payload(r.payload.data, r.payload.data + r.payload.size);
    ASSERT_EQ(io::xlsb::load_u32(payload.data() + 4), 1U);
    io::xlsb::store_u32(payload.data() + 4, 0U);
    payload.erase(payload.begin() + 8, payload.begin() + 24);
    patched_payload = Hex(SpanOf(payload));
    io::xlsb::emit_record(patched, kDVal, payload);
  }
  ASSERT_FALSE(patched_payload.empty());

  const Workbook back = ReadXlsbBytes(io::xlsb::RepackWithEntries(written.value(), {{part, patched}}));
  EXPECT_TRUE(back.sheet(0).validations().empty());
  auto again = io::xlsb::write_xlsb(back);
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  EXPECT_EQ(RecordPayloads(again.value(), part, kDVal), std::vector<std::string>{patched_payload});
  EXPECT_EQ(RecordPayloads(again.value(), part, kBeginDVals), RecordPayloads(written.value(), part, kBeginDVals));
}

/// Whole-number validation over S1 row 0 at `col`, between `low` and `high`.
DataValidation WholeValidation(std::uint32_t col, const char* low, const char* high) {
  DataValidation dv;
  dv.ranges.push_back(MergeRange{0, col, 0, col});
  dv.type = 1;  // whole
  dv.formula1 = low;
  dv.formula2 = high;
  return dv;
}

/// A saved book whose sheet S1 holds three BrtDVal, `mask` ORed into the middle one's flag word, and the three
/// payloads in stream order.
struct UnreadValidationBook {
  std::vector<std::uint8_t> bytes;
  std::vector<std::string> payloads;
};

UnreadValidationBook BookWithMiddleValidationFlags(std::uint32_t mask) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  sheet.mutable_validations().push_back(WholeValidation(2, "1", "10"));
  sheet.mutable_validations().push_back(WholeValidation(3, "2", "20"));
  sheet.mutable_validations().push_back(WholeValidation(4, "3", "30"));
  UnreadValidationBook out;
  auto written = io::xlsb::write_xlsb(wb);
  if (!written) {
    ADD_FAILURE() << written.error().message();
    return out;
  }
  const char* const part = "xl/worksheets/sheet1.bin";
  io::ZipReader zip;
  if (!zip.open(SpanOf(written.value()))) {
    ADD_FAILURE() << "zip open failed";
    return out;
  }
  auto body = zip.read_entry(part);
  if (!body) {
    ADD_FAILURE() << "missing part " << part;
    return out;
  }
  std::vector<std::uint8_t> patched;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
    if (r.type != kDVal) {
      io::xlsb::append_record(patched, body.value(), r);
      continue;
    }
    std::vector<std::uint8_t> payload(r.payload.data, r.payload.data + r.payload.size);
    if (out.payloads.size() == 1U) {
      io::xlsb::store_u32(payload.data(), io::xlsb::load_u32(payload.data()) | mask);
    }
    out.payloads.push_back(Hex(SpanOf(payload)));
    io::xlsb::emit_record(patched, kDVal, payload);
  }
  EXPECT_EQ(out.payloads.size(), 3U);
  out.bytes = io::xlsb::RepackWithEntries(written.value(), {{part, patched}});
  return out;
}

/// The book above with the middle record's type set to 15, outside the model.
UnreadValidationBook BookWithAnUnreadValidation() {
  return BookWithMiddleValidationFlags(0x0FU);
}

/// The record count of the single BrtBeginDVals header of S1.
std::uint32_t ListedValidationCount(const std::vector<std::uint8_t>& xlsb) {
  const std::vector<std::string> heads = RecordPayloads(xlsb, "xl/worksheets/sheet1.bin", kBeginDVals);
  if (heads.size() != 1U) {
    ADD_FAILURE() << "BrtBeginDVals records: " << heads.size();
    return 0;
  }
  return LoadU32(heads[0], 14U);
}

// A BrtDVal outside the model is skipped and counted; the validations around it load.
TEST(XlsbFeatureRecords, UnreadValidationIsSkippedAndItsNeighboursLoad) {
  const UnreadValidationBook book = BookWithAnUnreadValidation();
  auto result = io::xlsb::read_xlsb(SpanOf(book.bytes));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const std::vector<DataValidation>& dvs = result.value().workbook.sheet(0).validations();
  ASSERT_EQ(dvs.size(), 2U);
  EXPECT_EQ(dvs[0].ranges.at(0).first_col, 2U);
  EXPECT_EQ(dvs[0].formula2, "10");
  EXPECT_EQ(dvs[1].ranges.at(0).first_col, 4U);
  EXPECT_EQ(dvs[1].formula2, "30");
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
}

// An unedited save writes the container back as read: the skipped record in its place and a count of three.
TEST(XlsbFeatureRecords, UnreadValidationKeepsItsPlaceOnSave) {
  const UnreadValidationBook book = BookWithAnUnreadValidation();
  auto written = io::xlsb::write_xlsb(ReadXlsbBytes(book.bytes));
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(RecordPayloads(written.value(), "xl/worksheets/sheet1.bin", kDVal), book.payloads);
  EXPECT_EQ(ListedValidationCount(written.value()), 3U);
}

// A validation added beside a skipped record goes to the end of the container.
TEST(XlsbFeatureRecords, ValidationAddedBesideAnUnreadOneSaves) {
  const UnreadValidationBook book = BookWithAnUnreadValidation();
  Workbook wb = ReadXlsbBytes(book.bytes);
  wb.sheet(0).mutable_validations().push_back(WholeValidation(5, "4", "40"));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const std::vector<std::string> payloads = RecordPayloads(written.value(), "xl/worksheets/sheet1.bin", kDVal);
  ASSERT_EQ(payloads.size(), 4U);
  EXPECT_EQ(std::vector<std::string>(payloads.begin(), payloads.begin() + 3), book.payloads);
  EXPECT_EQ(ListedValidationCount(written.value()), 4U);
  auto back = io::xlsb::read_xlsb(SpanOf(written.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const std::vector<DataValidation>& dvs = back.value().workbook.sheet(0).validations();
  ASSERT_EQ(dvs.size(), 3U);
  EXPECT_EQ(dvs[2].ranges.at(0).first_col, 5U);
  EXPECT_EQ(dvs[2].formula2, "40");
  EXPECT_EQ(back.value().skipped_feature_count, 1U);
}

// Deleting a loaded validation drops a slot: the remaining one takes the first, the skipped record stays.
TEST(XlsbFeatureRecords, DeletedValidationBesideAnUnreadOneDropsItsSlot) {
  const UnreadValidationBook book = BookWithAnUnreadValidation();
  Workbook wb = ReadXlsbBytes(book.bytes);
  std::vector<DataValidation>& dvs = wb.sheet(0).mutable_validations();
  ASSERT_EQ(dvs.size(), 2U);
  dvs.erase(dvs.begin());
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(RecordPayloads(written.value(), "xl/worksheets/sheet1.bin", kDVal),
            (std::vector<std::string>{book.payloads[2], book.payloads[1]}));
  EXPECT_EQ(ListedValidationCount(written.value()), 2U);
}

/// `xlsb` with one revision-uid wrapper, its uid sixteen `id` bytes, inserted into `part` ahead of the `ordinal`-th
/// (1-based) record of `type`.
std::vector<std::uint8_t> WithUidWrapper(const std::vector<std::uint8_t>& xlsb, const char* part, std::uint16_t type,
                                         std::size_t ordinal, std::uint8_t id) {
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    ADD_FAILURE() << "zip open failed";
    return xlsb;
  }
  auto body = zip.read_entry(part);
  if (!body) {
    ADD_FAILURE() << "missing part " << part;
    return xlsb;
  }
  std::vector<std::uint8_t> patched;
  std::size_t seen = 0;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
    if (r.type == type && ++seen == ordinal) {
      io::xlsb::emit_record(
          patched, io::xlsb::kAcBegin,
          std::vector<std::uint8_t>(io::xlsb::kAcUidBeginPayload.begin(), io::xlsb::kAcUidBeginPayload.end()));
      io::xlsb::emit_record(patched, io::xlsb::kUid, std::vector<std::uint8_t>(16, id));
      io::xlsb::emit_record(patched, io::xlsb::kAcEnd, io::ByteSpan{});
    }
    io::xlsb::append_record(patched, body.value(), r);
  }
  EXPECT_GE(seen, ordinal);
  return io::xlsb::RepackWithEntries(xlsb, {{part, patched}});
}

const char* const kS1 = "xl/worksheets/sheet1.bin";

// A uid wrapper in the validation container that no BrtDVal directly follows is dropped, as Mac Excel 365 drops it:
// one ahead of the end record, and the first of two ahead of one record. Every validation loads.
TEST(XlsbFeatureRecords, StrayUidWrapperInTheValidationContainerIsDropped) {
  std::vector<std::uint8_t> bytes = BookWithMiddleValidationFlags(0U).bytes;
  bytes = WithUidWrapper(bytes, kS1, kDVal, 2, 0x11);
  bytes = WithUidWrapper(bytes, kS1, kDVal, 2, 0x22);
  bytes = WithUidWrapper(bytes, kS1, kEndDVals, 1, 0x33);
  auto result = io::xlsb::read_xlsb(SpanOf(bytes));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().workbook.sheet(0).validations().size(), 3U);
  EXPECT_EQ(result.value().skipped_feature_count, 0U);
}

// In a container kept for a record outside the model, that record keeps the wrapper directly ahead of it on save and
// the stray ones go.
TEST(XlsbFeatureRecords, KeptValidationRecordKeepsOnlyItsOwnUidWrapper) {
  std::vector<std::uint8_t> bytes = BookWithAnUnreadValidation().bytes;
  bytes = WithUidWrapper(bytes, kS1, kDVal, 2, 0x11);
  bytes = WithUidWrapper(bytes, kS1, kDVal, 2, 0x22);
  bytes = WithUidWrapper(bytes, kS1, kEndDVals, 1, 0x33);
  auto result = io::xlsb::read_xlsb(SpanOf(bytes));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().workbook.sheet(0).validations().size(), 2U);
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
  auto written = io::xlsb::write_xlsb(result.value().workbook);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  // The sheet's own closing wrapper also carries a uid.
  const std::vector<std::string> uids = RecordPayloads(written.value(), kS1, io::xlsb::kUid);
  for (const int id : {0x11, 0x22, 0x33}) {
    const std::string uid = Hex(SpanOf(std::vector<std::uint8_t>(16, static_cast<std::uint8_t>(id))));
    EXPECT_EQ(std::count(uids.begin(), uids.end(), uid), id == 0x22 ? 1 : 0) << id;
  }
  EXPECT_EQ(RecordPayloads(written.value(), kS1, kDVal).size(), 3U);
  EXPECT_EQ(ListedValidationCount(written.value()), 3U);
}

/// `xlsb` with byte `offset` of the `ordinal`-th (1-based) `type` record of `part` or-ed with `mask`.
std::vector<std::uint8_t> WithPayloadBits(const std::vector<std::uint8_t>& xlsb, const char* part, std::uint16_t type,
                                          std::size_t ordinal, std::size_t offset, std::uint8_t mask) {
  io::ZipReader zip;
  if (!zip.open(SpanOf(xlsb))) {
    ADD_FAILURE() << "zip open failed";
    return xlsb;
  }
  auto body = zip.read_entry(part);
  if (!body) {
    ADD_FAILURE() << "missing part " << part;
    return xlsb;
  }
  std::vector<std::uint8_t> patched;
  std::size_t seen = 0;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
    if (r.type == type && ++seen == ordinal && offset < r.payload.size) {
      std::vector<std::uint8_t> payload(r.payload.data, r.payload.data + r.payload.size);
      payload[offset] |= mask;
      io::xlsb::emit_record(patched, r.type, payload);
      continue;
    }
    io::xlsb::append_record(patched, body.value(), r);
  }
  EXPECT_GE(seen, ordinal);
  return io::xlsb::RepackWithEntries(xlsb, {{part, patched}});
}

// The BrtDVals14 container takes the same rule: a wrapper ahead of its end record and the first of two ahead of G5's
// record are dropped, and every validation loads.
TEST(XlsbDv14, StrayUidWrapperInTheX14ContainerIsDropped) {
  std::vector<std::uint8_t> bytes = ReadFileBytes(M7Path("xlsb"));
  bytes = WithUidWrapper(bytes, kM7Sheet3, kDVal14, 2, 0x22);
  bytes = WithUidWrapper(bytes, kM7Sheet3, kEndDVals14, 1, 0x33);
  auto result = io::xlsb::read_xlsb(SpanOf(bytes));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().workbook.sheet(1).validations().size(), 5U);
  EXPECT_EQ(result.value().skipped_feature_count, 0U);
}

// G5's BrtDVal14 with a validation type outside the model is kept with the wrapper directly ahead of it; the record's
// earlier wrapper and the one ahead of the end record go.
TEST(XlsbDv14, KeptX14ValidationRecordKeepsOnlyItsOwnUidWrapper) {
  std::vector<std::uint8_t> bytes = ReadFileBytes(M7Path("xlsb"));
  // G5's flag word is at payload offset 61; its low bits hold the validation type.
  bytes = WithPayloadBits(bytes, kM7Sheet3, kDVal14, 2, 61, 0x0FU);
  bytes = WithUidWrapper(bytes, kM7Sheet3, kDVal14, 2, 0x22);
  bytes = WithUidWrapper(bytes, kM7Sheet3, kEndDVals14, 1, 0x33);
  auto result = io::xlsb::read_xlsb(SpanOf(bytes));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().workbook.sheet(1).validations().size(), 4U);
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
  auto written = io::xlsb::write_xlsb(result.value().workbook);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const std::vector<std::string> uids = RecordPayloads(written.value(), kM7Sheet3, io::xlsb::kUid);
  for (const int id : {0x22, 0x33}) {
    const std::string uid = Hex(SpanOf(std::vector<std::uint8_t>(16, static_cast<std::uint8_t>(id))));
    EXPECT_EQ(std::count(uids.begin(), uids.end(), uid), id == 0x22 ? 1 : 0) << id;
  }
  EXPECT_EQ(RecordPayloads(written.value(), kM7Sheet3, kDVal14).size(), 2U);
}

// Bit 31, and the string-lookup bit on a rule that is not a list, are read as clear and saved clear, as Mac Excel
// 365 reads and saves them.
TEST(XlsbFeatureRecords, ValidationFlagBitsExcelIgnoresLoadAndSaveClear) {
  for (const std::uint32_t mask : {0x80000000U, 0x80U}) {
    SCOPED_TRACE(mask);
    const UnreadValidationBook book = BookWithMiddleValidationFlags(mask);
    auto result = io::xlsb::read_xlsb(SpanOf(book.bytes));
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    const std::vector<DataValidation>& dvs = result.value().workbook.sheet(0).validations();
    ASSERT_EQ(dvs.size(), 3U);
    EXPECT_EQ(dvs[1].type, 1U);
    EXPECT_EQ(dvs[1].ranges.at(0).first_col, 3U);
    EXPECT_EQ(dvs[1].formula1, "2");
    EXPECT_EQ(dvs[1].formula2, "20");
    EXPECT_EQ(result.value().skipped_feature_count, 0U);
    auto written = io::xlsb::write_xlsb(result.value().workbook);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    const std::vector<std::string> payloads = RecordPayloads(written.value(), "xl/worksheets/sheet1.bin", kDVal);
    ASSERT_EQ(payloads.size(), 3U);
    EXPECT_EQ(LoadU32(payloads[1], 0U), LoadU32(payloads[0], 0U));
    EXPECT_EQ(LoadU32(payloads[1], 0U) & mask, 0U);
  }
}

// A list over D1 is saved with the string-lookup bit when its whole source is one text, without a space ahead of that
// text, as Mac Excel 16.118 saves it. The same record with the other bit is read too.
TEST(XlsbFeatureRecords, ListSourceOpeningWithATextMatchesExcel) {
  struct Case {
    std::string source;
    bool lookup;
    std::string tokens;
    std::string read;
  };
  const std::vector<Case> cases = {{"\"a,b\"", true, "17030061002c006200", "\"a,b\""},
                                   {" \"a,b\"", true, "17030061002c006200", "\"a,b\""},
                                   {"\"a\"&B1", false, "17010061004c00000000feff08", "\"a\"&B1"},
                                   {"\"a\"&\"b\"", false, "1701006100170100620008", "\"a\"&\"b\""}};
  for (const Case& c : cases) {
    SCOPED_TRACE(c.source);
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    DataValidation list;
    list.ranges.push_back(MergeRange{0, 3, 0, 3});
    list.type = 3;
    list.formula1 = c.source;
    sheet.mutable_validations().push_back(list);
    auto written = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    const std::string part = "xl/worksheets/sheet1.bin";
    const std::vector<std::string> payloads = RecordPayloads(written.value(), part, kDVal);
    ASSERT_EQ(payloads.size(), 1U);
    EXPECT_EQ((LoadU32(payloads[0], 0U) & 0x80U) != 0U, c.lookup);
    EXPECT_EQ(ValidationFormulaTokens(written.value()), std::vector<std::string>{c.tokens});

    io::ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value()))));
    auto body = zip.read_entry(part);
    ASSERT_TRUE(static_cast<bool>(body));
    std::vector<std::uint8_t> flipped;
    for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
      if (r.type != kDVal) {
        io::xlsb::append_record(flipped, body.value(), r);
        continue;
      }
      std::vector<std::uint8_t> payload(r.payload.data, r.payload.data + r.payload.size);
      payload[0] = static_cast<std::uint8_t>(payload[0] ^ 0x80U);
      io::xlsb::emit_record(flipped, kDVal, payload);
    }
    for (const std::vector<std::uint8_t>& bytes :
         {written.value(), io::xlsb::RepackWithEntries(written.value(), {{part, flipped}})}) {
      auto back = io::xlsb::read_xlsb(SpanOf(bytes));
      ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
      EXPECT_EQ(back.value().skipped_feature_count, 0U);
      ASSERT_EQ(back.value().workbook.sheet(0).validations().size(), 1U);
      EXPECT_EQ(back.value().workbook.sheet(0).validations()[0].formula1, c.read);
      auto xlsx = io::write_ooxml(back.value().workbook);
      ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
      auto again = io::read_ooxml(SpanOf(xlsx.value()));
      ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
      EXPECT_EQ(again.value().workbook.sheet(0).validations().size(), 1U);
    }
  }
}

// An empty formula is written with no formula bytes (cb 0), which reads back as an absent formula. The rules differ
// in formula1 so the load-time merge of identical rules keeps all three.
TEST(XlsbFeatureRecords, EmptyRuleFormulaIsWrittenAndReadAsAbsent) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {4, 0}});
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.priority = 1;
  expression.formula1 = "";
  format.rules.push_back(expression);
  cf::CFRule between;
  between.type = cf::RuleType::CellIs;
  between.op = cf::CellIsOperator::Between;
  between.priority = 2;
  between.formula1 = "2";
  between.formula2 = "";
  format.rules.push_back(between);
  cf::CFRule one_bound = between;
  one_bound.priority = 3;
  one_bound.formula1 = "3";
  one_bound.formula2.reset();
  format.rules.push_back(one_bound);
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  const auto& rules = back.sheet(0).conditional_formats().at(0).rules;
  ASSERT_EQ(rules.size(), 3U);
  EXPECT_FALSE(rules[0].formula1.has_value());
  EXPECT_EQ(rules[1].formula1.value_or(""), "2");
  EXPECT_EQ(rules[2].formula1.value_or(""), "3");
  for (std::size_t i = 1; i < 3U; ++i) {
    EXPECT_FALSE(rules[i].formula2.has_value()) << i;
  }
}

/// The `type` records of `part` after `xlsb` is loaded, `edit` applied and the book saved.
std::vector<std::string> PayloadsAfterEdit(const std::vector<std::uint8_t>& xlsb, const char* part, std::uint16_t type,
                                           const std::function<bool(Workbook&)>& edit) {
  Workbook wb = ReadXlsbBytes(xlsb);
  EXPECT_TRUE(edit(wb));
  auto written = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  return written ? RecordPayloads(written.value(), part, type) : std::vector<std::string>{};
}

/// Checks that record `ordinal` (1-based) of `type`, made unreadable by or-ing its byte `offset` with `mask`, is moved
/// by `edit` as the readable record of the same book is. A save may write the records in another order.
void ExpectKeptRecordMovesWithTheModel(const std::vector<std::uint8_t>& xlsb, const char* part, std::uint16_t type,
                                       std::size_t ordinal, std::size_t offset, std::uint8_t mask,
                                       const std::function<bool(Workbook&)>& edit) {
  const std::vector<std::uint8_t> unread = WithPayloadBits(xlsb, part, type, ordinal, offset, mask);
  // `Hex` prints three characters a byte.
  const std::string readable = RecordPayloads(xlsb, part, type).at(ordinal - 1U).substr(3U * offset, 2U);
  const std::string tampered = RecordPayloads(unread, part, type).at(ordinal - 1U).substr(3U * offset, 2U);
  ASSERT_NE(readable, tampered);
  std::vector<std::string> model = PayloadsAfterEdit(xlsb, part, type, edit);
  std::vector<std::string> kept = PayloadsAfterEdit(unread, part, type, edit);
  std::size_t still_unread = 0;
  for (std::string& payload : kept) {
    if (payload.substr(3U * offset, 2U) == tampered) {
      payload.replace(3U * offset, 2U, readable);
      ++still_unread;
    }
  }
  EXPECT_EQ(still_unread, 1U) << "the record was not kept";
  std::sort(model.begin(), model.end());
  std::sort(kept.begin(), kept.end());
  EXPECT_EQ(kept, model);
}

bool InsertTwoTopRows(Workbook& wb) {
  return static_cast<bool>(wb.insert_rows(0, 0, 2));
}

// A kept BrtDVal follows a row insert above it: its range and the absolute and relative references of its formulas.
TEST(XlsbFeatureRecords, KeptValidationRecordMovesWithARowInsert) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  sheet.mutable_validations().push_back(WholeValidation(2, "1", "10"));
  sheet.mutable_validations().push_back(WholeValidation(3, "$A$5", "A6"));
  sheet.mutable_validations().push_back(WholeValidation(4, "3", "30"));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  ExpectKeptRecordMovesWithTheModel(written.value(), kS1, kDVal, 2, 0, 0x0FU, InsertTwoTopRows);
}

// So does a kept BrtDVal14, for an insert on its own sheet and for one on the sheet its formula names.
TEST(XlsbDv14, KeptX14ValidationRecordMovesWithARowInsert) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(M7Path("xlsb"));
  for (const std::size_t sheet : {std::size_t{0}, std::size_t{1}}) {
    SCOPED_TRACE(sheet);
    // G5's flag word is at payload offset 61.
    ExpectKeptRecordMovesWithTheModel(bytes, kM7Sheet3, kDVal14, 2, 61, 0x0FU,
                                      [sheet](Workbook& wb) { return static_cast<bool>(wb.insert_rows(sheet, 0, 2)); });
  }
}

// So does a kept legacy conditional-format block: the ranges of its head and the formulas of its rule.
TEST(XlsbFeatureRecords, KeptLegacyFormatBlockMovesWithARowInsert) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{2, 1}, {6, 1}});
  format.rules.push_back(BetweenRule("$A$5", "A6"));
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  // An unknown iType in the rule keeps the whole block.
  ExpectKeptRecordMovesWithTheModel(written.value(), kS1, io::xlsb::kBrtBeginCFRule, 1, 0, 0x40U, InsertTwoTopRows);
  const std::vector<std::uint8_t> unread =
      WithPayloadBits(written.value(), kS1, io::xlsb::kBrtBeginCFRule, 1, 0, 0x40U);
  EXPECT_EQ(PayloadsAfterEdit(unread, kS1, io::xlsb::kBrtBeginConditionalFormatting, InsertTwoTopRows),
            PayloadsAfterEdit(written.value(), kS1, io::xlsb::kBrtBeginConditionalFormatting, InsertTwoTopRows));
}

// Every edit moves a kept validation's ranges as it moves a modelled one's: columns, cells, and lines closing up under
// a range that reaches the sheet's last row or column.
TEST(XlsbFeatureRecords, KeptValidationRangesFollowEveryEdit) {
  struct Case {
    const char* name;
    MergeRange range;
    std::function<bool(Workbook&)> edit;
  };
  const MergeRange block{4, 3, 9, 5};
  const Case cases[] = {
      {"insert columns", block, [](Workbook& wb) { return static_cast<bool>(wb.insert_cols(0, 0, 2)); }},
      {"insert rows inside", block, [](Workbook& wb) { return static_cast<bool>(wb.insert_rows(0, 6, 1)); }},
      {"shift cells down", block,
       [](Workbook& wb) { return static_cast<bool>(wb.insert_cells(0, MergeRange{6, 4, 7, 4}, CellShift::kDown)); }},
      {"shift cells up", block,
       [](Workbook& wb) { return static_cast<bool>(wb.delete_cells(0, MergeRange{2, 4, 3, 4}, CellShift::kUp)); }},
      {"last row", MergeRange{4, 3, Sheet::kMaxRows - 1U, 3},
       [](Workbook& wb) { return static_cast<bool>(wb.delete_rows(0, 1, 2)); }},
      {"last column", MergeRange{4, 3, 4, Sheet::kMaxCols - 1U},
       [](Workbook& wb) { return static_cast<bool>(wb.delete_cols(0, 1, 1)); }},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.name);
    Workbook wb = Workbook::create_empty();
    Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
    DataValidation dv = WholeValidation(0, "1", "10");
    dv.ranges = {c.range};
    sheet.mutable_validations().push_back(dv);
    auto written = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    ExpectKeptRecordMovesWithTheModel(written.value(), kS1, kDVal, 1, 0, 0x0FU, c.edit);
  }
}

// A kept validation on deleted rows goes with its revision uid; the container keeps the ones left, and goes with the
// last of them.
TEST(XlsbFeatureRecords, KeptValidationOnDeletedRowsGoes) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  for (const std::uint32_t row : {2U, 5U, 8U}) {
    DataValidation dv = WholeValidation(2, "1", "10");
    dv.ranges = {MergeRange{row, 2, row, 2}};
    sheet.mutable_validations().push_back(dv);
  }
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  std::vector<std::uint8_t> bytes = written.value();
  for (const std::size_t ordinal : {std::size_t{1}, std::size_t{2}, std::size_t{3}}) {
    bytes = WithPayloadBits(bytes, kS1, kDVal, ordinal, 0, 0x0FU);
    bytes = WithUidWrapper(bytes, kS1, kDVal, ordinal, static_cast<std::uint8_t>(0x10U + ordinal));
  }
  const auto after = [&bytes](std::uint16_t type, std::uint32_t row, std::uint32_t count) {
    return PayloadsAfterEdit(
        bytes, kS1, type, [row, count](Workbook& book) { return static_cast<bool>(book.delete_rows(0, row, count)); });
  };
  const std::vector<std::string> left = after(kDVal, 5, 1);
  ASSERT_EQ(left.size(), 2U);
  EXPECT_EQ(left[0].substr(24, 24), "02 00 00 00 02 00 00 00 ");
  EXPECT_EQ(left[1].substr(24, 24), "07 00 00 00 07 00 00 00 ");
  const std::vector<std::string> uids = after(io::xlsb::kUid, 5, 1);
  const auto uid = [](std::uint8_t id) { return Hex(SpanOf(std::vector<std::uint8_t>(16, id))); };
  EXPECT_EQ(std::count(uids.begin(), uids.end(), uid(0x11)), 1);
  EXPECT_EQ(std::count(uids.begin(), uids.end(), uid(0x12)), 0);
  EXPECT_EQ(std::count(uids.begin(), uids.end(), uid(0x13)), 1);
  const std::vector<std::string> head = after(kBeginDVals, 5, 1);
  ASSERT_EQ(head.size(), 1U);
  EXPECT_EQ(head[0].substr(42, 12), "02 00 00 00 ");
  EXPECT_TRUE(after(kDVal, 2, 7).empty());
  EXPECT_TRUE(after(kBeginDVals, 2, 7).empty());
}

// A kept legacy conditional-format block takes the ranges the model gives one with its rules, whose kind decides
// where a cell shift puts the pieces, and its threshold formulas follow too.
TEST(XlsbFeatureRecords, KeptLegacyFormatBlockFollowsACellShiftAsItsRulesDo) {
  cf::CFRule rank;
  rank.type = cf::RuleType::Top10;
  rank.rank = 3;
  cf::CFRule scale;
  scale.type = cf::RuleType::ColorScale;
  scale.color_scale = cf::ColorScaleSpec{{cf::CfValueObject{cf::CfvoType::Percentile, "10", true},
                                          cf::CfValueObject{cf::CfvoType::Formula, "$A$20", true}},
                                         {cf::Color{}, cf::Color{}}};
  const std::pair<const char*, cf::CFRule> rules[] = {
      {"value", BetweenRule("1", "5")}, {"rank", rank}, {"colour scale", scale}};
  const std::pair<const char*, std::function<bool(Workbook&)>> edits[] = {
      {"down",
       [](Workbook& wb) { return static_cast<bool>(wb.insert_cells(0, MergeRange{4, 2, 5, 2}, CellShift::kDown)); }},
      {"up",
       [](Workbook& wb) { return static_cast<bool>(wb.delete_cells(0, MergeRange{4, 2, 5, 2}, CellShift::kUp)); }},
      {"far edge",
       [](Workbook& wb) { return static_cast<bool>(wb.delete_cells(0, MergeRange{9, 2, 9, 2}, CellShift::kUp)); }},
      {"rows", [](Workbook& wb) { return static_cast<bool>(wb.insert_rows(0, 0, 2)); }},
  };
  for (const auto& [rule_name, rule] : rules) {
    Workbook wb = Workbook::create();
    cf::ConditionalFormat format;
    format.sqref.push_back(cf::CFCellRange{{2, 1}, {9, 3}});
    format.sqref.push_back(cf::CFCellRange{{12, 2}, {14, 2}});
    format.rules.push_back(rule);
    wb.sheet(0).mutable_conditional_formats().push_back(format);
    auto written = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    // A set reserved field keeps the block and leaves its rule kind readable.
    const std::vector<std::uint8_t> unread =
        WithPayloadBits(written.value(), kS1, io::xlsb::kBrtBeginCFRule, 1, 20, 0x01U);
    ASSERT_TRUE(ReadXlsbBytes(unread).sheet(0).conditional_formats().empty());
    for (const auto& [edit_name, edit] : edits) {
      SCOPED_TRACE(std::string(rule_name) + ", " + edit_name);
      for (const std::uint16_t type : {io::xlsb::kBrtBeginConditionalFormatting, io::xlsb::kBrtCFVO}) {
        EXPECT_EQ(PayloadsAfterEdit(unread, kS1, type, edit), PayloadsAfterEdit(written.value(), kS1, type, edit));
      }
    }
    EXPECT_TRUE(PayloadsAfterEdit(unread, kS1, io::xlsb::kBrtBeginCFRule, [](Workbook& book) {
                  return static_cast<bool>(book.delete_rows(0, 2, 13));
                }).empty());
  }
}

// A formula with a token the walk does not know stays as stored while its record's range moves.
TEST(XlsbFeatureRecords, KeptValidationWithAnUnknownTokenMovesItsRangeOnly) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("S1"));
  sheet.mutable_validations().push_back(WholeValidation(2, "$A$5", "A6"));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  // The first token of formula1 is at payload offset 44.
  const std::vector<std::uint8_t> bytes = WithPayloadBits(written.value(), kS1, kDVal, 1, 44, 0x3FU);
  const std::string before = RecordPayloads(bytes, kS1, kDVal).at(0);
  const std::string after = PayloadsAfterEdit(bytes, kS1, kDVal, InsertTwoTopRows).at(0);
  EXPECT_EQ(after.substr(24, 24), "02 00 00 00 02 00 00 00 ");
  EXPECT_EQ(after.substr(72), before.substr(72));
}

// Table1 over A1:B6 of the first sheet, with a header and a totals row.
void AddTotalsTable(Workbook& wb) {
  for (std::uint32_t row = 0; row < 6U; ++row) {
    for (std::uint32_t col = 0; col < 2U; ++col) {
      ASSERT_TRUE(row == 0U ? wb.set_cell_text(0, row, col, col == 0U ? "h1" : "h2").has_value()
                            : wb.set_cell_value(0, row, col, Value::number(row)).has_value());
    }
  }
  TableMetadata table;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A1:B6";
  table.header_row = true;
  table.totals_row = true;
  for (const char* name : {"h1", "h2"}) {
    TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
}

// A table resize that moves its totals row takes the kept validations and legacy formats of those rows along.
TEST(XlsbFeatureRecords, KeptRecordsFollowARowATableResizeMoves) {
  Workbook wb = Workbook::create();
  AddTotalsTable(wb);
  DataValidation dv = WholeValidation(0, "1", "10");
  dv.ranges = {MergeRange{4, 0, 4, 0}};
  wb.sheet(0).mutable_validations().push_back(dv);
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{{4, 1}, {4, 1}});
  format.rules.push_back(BetweenRule("1", "5"));
  wb.sheet(0).mutable_conditional_formats().push_back(format);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const auto shrink = [](Workbook& book) { return static_cast<bool>(book.resize_table(0, MergeRange{0, 0, 4, 1})); };
  ExpectKeptRecordMovesWithTheModel(written.value(), kS1, kDVal, 1, 0, 0x0FU, shrink);
  const std::vector<std::uint8_t> unread =
      WithPayloadBits(written.value(), kS1, io::xlsb::kBrtBeginCFRule, 1, 0, 0x40U);
  const std::vector<std::string> heads =
      PayloadsAfterEdit(unread, kS1, io::xlsb::kBrtBeginConditionalFormatting, shrink);
  EXPECT_EQ(heads, PayloadsAfterEdit(written.value(), kS1, io::xlsb::kBrtBeginConditionalFormatting, shrink));
  ASSERT_EQ(heads.size(), 1U);
  EXPECT_EQ(heads[0].substr(36, 24), "05 00 00 00 05 00 00 00 ");
}

// Rules over all the rows such a resize moves keep their range, and their formulas keep reading each cell's own row.
TEST(XlsbFeatureRecords, KeptRuleFormulasReadTheirOwnRowAfterATableResize) {
  Workbook wb = Workbook::create();
  AddTotalsTable(wb);
  DataValidation dv = WholeValidation(0, "$B5", "$B5+9");
  dv.ranges = {MergeRange{4, 0, 5, 0}};
  wb.sheet(0).mutable_validations().push_back(dv);
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{{4, 1}, {5, 1}});
  format.rules.push_back(BetweenRule("A5", "$B5"));
  wb.sheet(0).mutable_conditional_formats().push_back(format);
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const auto shrink = [](Workbook& book) { return static_cast<bool>(book.resize_table(0, MergeRange{0, 0, 4, 1})); };
  const auto untouched = [](Workbook&) { return true; };
  ExpectKeptRecordMovesWithTheModel(written.value(), kS1, kDVal, 1, 0, 0x0FU, shrink);
  ExpectKeptRecordMovesWithTheModel(written.value(), kS1, io::xlsb::kBrtBeginCFRule, 1, 0, 0x40U, shrink);
  const std::vector<std::uint8_t> kept_cf =
      WithPayloadBits(written.value(), kS1, io::xlsb::kBrtBeginCFRule, 1, 0, 0x40U);
  EXPECT_EQ(PayloadsAfterEdit(kept_cf, kS1, io::xlsb::kBrtBeginCFRule, shrink),
            PayloadsAfterEdit(kept_cf, kS1, io::xlsb::kBrtBeginCFRule, untouched));
}

// A rule above or below the average by any whole number of deviations the record can hold is written and read back
// as it was, so a book read from .xlsb saves again.
TEST(XlsbFeatureRecords, AboveAverageDeviationsRoundTrip) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {4, 0}});
  int priority = 1;
  for (const double deviations : {1.0, 3.0, 4.0, 100.0}) {
    cf::CFRule rule;
    rule.type = cf::RuleType::AboveAverage;
    rule.priority = priority++;
    rule.above_average = deviations != 4.0;
    rule.std_dev = deviations;
    format.rules.push_back(rule);
  }
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  const auto& rules = back.sheet(0).conditional_formats().at(0).rules;
  ASSERT_EQ(rules.size(), 4U);
  const double expected[] = {1.0, 3.0, 4.0, 100.0};
  for (std::size_t i = 0; i < rules.size(); ++i) {
    SCOPED_TRACE(i);
    EXPECT_EQ(rules[i].std_dev, std::optional<double>(expected[i]));
    EXPECT_EQ(rules[i].above_average, expected[i] != 4.0);
  }
  auto again = io::xlsb::write_xlsb(back);
  EXPECT_TRUE(static_cast<bool>(again)) << again.error().message();
}

// A deviation of 0 is written as none, and equalAverage beside a deviation is left out, as neither changes the rule.
TEST(XlsbFeatureRecords, AboveAverageSettingsWithoutEffectAreLeftOut) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back({{0, 0}, {4, 0}});
  cf::CFRule zero;
  zero.type = cf::RuleType::AboveAverage;
  zero.priority = 1;
  zero.above_average = true;
  zero.equal_average = true;
  zero.std_dev = 0.0;
  format.rules.push_back(zero);
  cf::CFRule both = zero;
  both.priority = 2;
  both.std_dev = 2.0;
  format.rules.push_back(both);
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const Workbook back = ReadXlsbBytes(written.value());
  const auto& rules = back.sheet(0).conditional_formats().at(0).rules;
  ASSERT_EQ(rules.size(), 2U);
  EXPECT_FALSE(rules[0].std_dev.has_value());
  EXPECT_TRUE(rules[0].equal_average);
  EXPECT_EQ(rules[1].std_dev, std::optional<double>(2.0));
  EXPECT_FALSE(rules[1].equal_average);
}

// A main container kept for BrtDVal records outside the model carries the container attributes, so the x14
// container writes none, as when the model's own validations fill the main container.
TEST(XlsbDv14, ContainerAttributesStayOnAKeptMainContainer) {
  Workbook wb = ReadXlsbBytes(ReadFileBytes(M7Path("xlsb")));
  wb.sheet(1).set_validations_extra_attrs(" disablePrompts=\"1\"");
  auto written = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const std::vector<std::string> heads14 = RecordPayloads(written.value(), kM7Sheet3, kBeginDVals14);
  ASSERT_EQ(heads14.size(), 1U);

  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(written.value()))));
  auto body = zip.read_entry(kM7Sheet3);
  ASSERT_TRUE(static_cast<bool>(body));
  // Every main validation loses its ranges, so the reader keeps the main container as read.
  std::vector<std::uint8_t> patched;
  for (const io::xlsb::FramedRecord& r : io::xlsb::split_records(body.value())) {
    if (r.type != kDVal) {
      io::xlsb::append_record(patched, body.value(), r);
      continue;
    }
    // Flags, then the sqref: a count and 16 bytes per range.
    std::vector<std::uint8_t> payload(r.payload.data, r.payload.data + r.payload.size);
    const std::uint32_t ranges = io::xlsb::load_u32(payload.data() + 4);
    io::xlsb::store_u32(payload.data() + 4, 0U);
    payload.erase(payload.begin() + 8, payload.begin() + 8 + static_cast<std::ptrdiff_t>(16U * ranges));
    io::xlsb::emit_record(patched, kDVal, payload);
  }

  const Workbook back = ReadXlsbBytes(io::xlsb::RepackWithEntries(written.value(), {{kM7Sheet3, patched}}));
  EXPECT_EQ(back.sheet(1).validations().size(), 2U);
  EXPECT_EQ(back.sheet(1).validations_extra_attrs(), " disablePrompts=\"1\"");
  auto again = io::xlsb::write_xlsb(back);
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  EXPECT_EQ(RecordPayloads(again.value(), kM7Sheet3, kBeginDVals),
            RecordPayloads(written.value(), kM7Sheet3, kBeginDVals));
  EXPECT_EQ(RecordPayloads(again.value(), kM7Sheet3, kBeginDVals14), heads14);
}

/// A rule head with `priority` as iPri: iType, iTemplate and dxfId first, behind an empty FRT header for x14.
std::vector<std::uint8_t> RuleHeadPayload(bool x14, std::uint32_t priority) {
  std::vector<std::uint8_t> out;
  if (x14) {
    io::xlsb::emit_u32(out, 0U);
  }
  for (int i = 0; i < 3; ++i) {
    io::xlsb::emit_u32(out, 0U);
  }
  io::xlsb::emit_u32(out, priority);
  return out;
}

std::vector<std::int64_t> RetainedPriorities(const Workbook& wb) {
  std::vector<std::int64_t> out;
  EXPECT_TRUE(io::xlsb::retained_cf_priorities(wb, 0, &out));
  return out;
}

// The retained rules' priorities read in record order across the tail slots, a linked data bar's absent priority
// excluded; a remap rewrites them all or, when one mapped value is out of range, none.
TEST(XlsbFeatureRecords, RetainedCfPrioritiesReadAndRemapTogether) {
  Workbook wb = Workbook::create();
  XlsbSheetTail tail;
  io::xlsb::emit_record(tail.before_merges, io::xlsb::kBrtBeginCFRule, RuleHeadPayload(false, 5U));
  io::xlsb::emit_record(tail.after_hyperlinks, io::xlsb::kBeginCfRule14, RuleHeadPayload(true, 7U));
  io::xlsb::emit_record(tail.after_hyperlinks, io::xlsb::kBeginCfRule14, RuleHeadPayload(true, 0xFFFFFFFFU));
  wb.sheet(0).set_xlsb_tail(tail);
  EXPECT_EQ(RetainedPriorities(wb), (std::vector<std::int64_t>{5, 7}));
  std::int64_t max = 0;
  ASSERT_TRUE(io::xlsb::retained_cf_priority_max(wb, 0, &max));
  EXPECT_EQ(max, 7);

  const auto raised = [](std::int64_t p) { return p + 10; };
  ASSERT_TRUE(io::xlsb::remap_retained_cf_priorities(wb, 0, raised));
  EXPECT_EQ(RetainedPriorities(wb), (std::vector<std::int64_t>{15, 17}));
  const std::vector<std::uint8_t>& last = wb.sheet(0).xlsb_tail().after_hyperlinks;
  ASSERT_GE(last.size(), 4U);
  EXPECT_EQ(io::xlsb::load_u32(last.data() + last.size() - 4U), 0xFFFFFFFFU);

  const XlsbSheetTail before = wb.sheet(0).xlsb_tail();
  const auto one_zero = [](std::int64_t p) { return p == 17 ? 0 : p + 1; };
  EXPECT_FALSE(io::xlsb::remap_retained_cf_priorities(wb, 0, one_zero));
  const auto one_past = [](std::int64_t p) {
    return p == 17 ? std::int64_t{std::numeric_limits<std::int32_t>::max()} + 1 : p;
  };
  EXPECT_FALSE(io::xlsb::remap_retained_cf_priorities(wb, 0, one_past));
  EXPECT_EQ(wb.sheet(0).xlsb_tail().before_merges, before.before_merges);
  EXPECT_EQ(wb.sheet(0).xlsb_tail().after_hyperlinks, before.after_hyperlinks);

  // A stored priority the map leaves as it is stays, even outside the range a changed one must fall in.
  XlsbSheetTail zero;
  io::xlsb::emit_record(zero.before_merges, io::xlsb::kBrtBeginCFRule, RuleHeadPayload(false, 0U));
  io::xlsb::emit_record(zero.before_merges, io::xlsb::kBrtBeginCFRule, RuleHeadPayload(false, 3U));
  wb.sheet(0).set_xlsb_tail(zero);
  const auto three_raised = [](std::int64_t p) { return p == 3 ? 4 : p; };
  ASSERT_TRUE(io::xlsb::remap_retained_cf_priorities(wb, 0, three_raised));
  EXPECT_EQ(RetainedPriorities(wb), (std::vector<std::int64_t>{0, 4}));
}

// A legacy record's priority is signed: a negative one ranks below every positive one and never raises the maximum.
TEST(XlsbFeatureRecords, RetainedCfPrioritiesAreSigned) {
  const auto priority_bytes = static_cast<std::uint32_t>(-5);
  Workbook wb = Workbook::create();
  XlsbSheetTail tail;
  io::xlsb::emit_record(tail.before_merges, io::xlsb::kBrtBeginCFRule, RuleHeadPayload(false, priority_bytes));
  wb.sheet(0).set_xlsb_tail(tail);
  std::int64_t max = -1;
  EXPECT_TRUE(io::xlsb::retained_cf_priority_max(wb, 0, &max));
  EXPECT_EQ(max, 0);

  io::xlsb::emit_record(tail.before_merges, io::xlsb::kBrtBeginCFRule, RuleHeadPayload(false, 3U));
  wb.sheet(0).set_xlsb_tail(tail);
  EXPECT_EQ(RetainedPriorities(wb), (std::vector<std::int64_t>{-5, 3}));
  EXPECT_TRUE(io::xlsb::retained_cf_priority_max(wb, 0, &max));
  EXPECT_EQ(max, 3);

  const auto unchanged = [](std::int64_t p) { return p; };
  EXPECT_TRUE(io::xlsb::remap_retained_cf_priorities(wb, 0, unchanged));
  EXPECT_EQ(wb.sheet(0).xlsb_tail().before_merges, tail.before_merges);
  const auto raised = [](std::int64_t p) { return p + 10; };
  EXPECT_TRUE(io::xlsb::remap_retained_cf_priorities(wb, 0, raised));
  EXPECT_EQ(RetainedPriorities(wb), (std::vector<std::int64_t>{5, 13}));
}

}  // namespace
}  // namespace formulon
