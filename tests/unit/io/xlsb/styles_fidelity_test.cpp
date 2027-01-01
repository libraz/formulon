// Gradient fills (BrtFill fls 0x28, XFPropGradient / XFPropGradientStop) and
// the dxf font outline / shadow / condense / extend toggles survive the
// xlsx-model -> xl/styles.bin -> model and xlsb -> xlsb paths.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <iterator>
#include <limits>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "color_resolve.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/sparkline_groups.h"
#include "io/styles_reader.h"
#include "io/styles_writer.h"
#include "io/xlsb/brt_color.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/emission_plan.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/styles_reader.h"
#include "io/xlsb/styles_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"
#include "writer_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr const char* kStylesXml =
    R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
    R"(<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
    R"(<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>)"
    R"(<fills count="4">)"
    R"(<fill><patternFill patternType="none"/></fill>)"
    R"(<fill><patternFill patternType="gray125"/></fill>)"
    R"(<fill><gradientFill degree="45"><stop position="0"><color rgb="FF112233"/></stop>)"
    R"(<stop position="1"><color theme="4" tint="0.5"/></stop></gradientFill></fill>)"
    R"(<fill><gradientFill type="path" left="0.2" right="0.8" top="0.3" bottom="0.7">)"
    R"(<stop position="0"><color indexed="10"/></stop><stop position="0.5"><color rgb="FF00FF00"/></stop>)"
    R"(<stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>)"
    R"(</fills>)"
    R"(<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>)"
    R"(<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>)"
    R"(<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>)"
    R"(<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>)"
    R"(<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/></cellXfs>)"
    R"(<dxfs count="2">)"
    R"(<dxf><font><outline/><shadow/><condense val="0"/><extend/></font></dxf>)"
    R"(<dxf><font><i val="0"/></font><fill><gradientFill degree="90">)"
    R"(<stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color theme="1"/></stop>)"
    R"(</gradientFill></fill></dxf>)"
    R"(</dxfs></styleSheet>)";

StylesTable ParseXlsxStyles() {
  const std::string xml(kStylesXml);
  auto parsed = io::read_styles(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  EXPECT_TRUE(static_cast<bool>(parsed)) << (parsed ? "" : parsed.error().message());
  return parsed ? std::move(parsed.value()) : StylesTable{};
}

void ExpectSameColor(const ColorSpec& a, const ColorSpec& b, const std::string& where) {
  EXPECT_EQ(a.kind, b.kind) << where;
  EXPECT_EQ(a.tint, b.tint) << where;
  switch (a.kind) {
    case ColorSpec::Kind::kRgb:
      EXPECT_EQ(a.rgb, b.rgb) << where;
      break;
    case ColorSpec::Kind::kTheme:
      EXPECT_EQ(a.theme, b.theme) << where;
      break;
    case ColorSpec::Kind::kIndexed:
      EXPECT_EQ(a.indexed, b.indexed) << where;
      break;
    case ColorSpec::Kind::kNone:
    case ColorSpec::Kind::kAuto:
      break;
  }
}

void ExpectSameGradient(const GradientFill& a, const GradientFill& b, const std::string& where) {
  EXPECT_EQ(a.path, b.path) << where;
  EXPECT_EQ(a.degree, b.degree) << where;
  EXPECT_EQ(a.left, b.left) << where;
  EXPECT_EQ(a.right, b.right) << where;
  EXPECT_EQ(a.top, b.top) << where;
  EXPECT_EQ(a.bottom, b.bottom) << where;
  ASSERT_EQ(a.stops.size(), b.stops.size()) << where;
  for (std::size_t i = 0; i < a.stops.size(); ++i) {
    EXPECT_EQ(a.stops[i].position, b.stops[i].position) << where << " stop " << i;
    ExpectSameColor(a.stops[i].color, b.stops[i].color, where + " stop " + std::to_string(i));
  }
}

void ExpectSameToggles(const FontRecord& a, const FontRecord& b) {
  EXPECT_EQ(a.has_outline, b.has_outline);
  EXPECT_EQ(a.outline, b.outline);
  EXPECT_EQ(a.has_shadow, b.has_shadow);
  EXPECT_EQ(a.shadow, b.shadow);
  EXPECT_EQ(a.has_condense, b.has_condense);
  EXPECT_EQ(a.condense, b.condense);
  EXPECT_EQ(a.has_extend, b.has_extend);
  EXPECT_EQ(a.extend, b.extend);
  EXPECT_EQ(a.has_italic, b.has_italic);
  EXPECT_EQ(a.italic, b.italic);
}

void ExpectFidelity(const StylesTable& source, const StylesTable& back) {
  ASSERT_EQ(back.fills.size(), source.fills.size());
  for (std::size_t i = 0; i < source.fills.size(); ++i) {
    EXPECT_EQ(back.fills[i].has_gradient, source.fills[i].has_gradient) << "fill " << i;
    if (source.fills[i].has_gradient) {
      ExpectSameGradient(source.fills[i].gradient, back.fills[i].gradient, "fill " + std::to_string(i));
    }
  }
  ASSERT_EQ(back.dxfs.size(), source.dxfs.size());
  for (std::size_t i = 0; i < source.dxfs.size(); ++i) {
    EXPECT_EQ(back.dxfs[i].has_font, source.dxfs[i].has_font) << "dxf " << i;
    ExpectSameToggles(source.dxfs[i].font, back.dxfs[i].font);
    EXPECT_EQ(back.dxfs[i].has_fill, source.dxfs[i].has_fill) << "dxf " << i;
    EXPECT_EQ(back.dxfs[i].fill.has_gradient, source.dxfs[i].fill.has_gradient) << "dxf " << i;
    ExpectSameGradient(source.dxfs[i].fill.gradient, back.dxfs[i].fill.gradient, "dxf " + std::to_string(i));
  }
}

TEST(XlsbStylesFidelity, XlsxModelSurvivesStylesBin) {
  const StylesTable source = ParseXlsxStyles();
  ASSERT_EQ(source.fills.size(), 4U);
  ASSERT_TRUE(source.fills[3].gradient.path);
  ASSERT_TRUE(source.dxfs[0].font.has_condense);
  const std::vector<std::uint8_t> bin = write_styles_bin(source).value();
  auto back = read_styles_bin(SpanOf(bin));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  ExpectFidelity(source, back.value());
  // An explicit `val="0"` stays stated rather than collapsing to absent.
  EXPECT_TRUE(back.value().dxfs[0].font.has_condense);
  EXPECT_FALSE(back.value().dxfs[0].font.condense);
  EXPECT_TRUE(back.value().dxfs[1].font.has_italic);
  EXPECT_FALSE(back.value().dxfs[1].font.italic);
}

TEST(XlsbStylesFidelity, StylesBinRewritesByteForByte) {
  const std::vector<std::uint8_t> first = write_styles_bin(ParseXlsxStyles()).value();
  auto reread = read_styles_bin(SpanOf(first));
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
  EXPECT_EQ(write_styles_bin(reread.value()).value(), first);
}

TEST(XlsbStylesFidelity, NonFiniteGradientNumbersKeepTheirBitsInStylesBinAndAreLeftOutOfXlsx) {
  StylesTable source = ParseXlsxStyles();
  GradientFill& gradient = source.fills[2].gradient;
  ASSERT_TRUE(source.fills[2].has_gradient);
  gradient.degree = std::numeric_limits<double>::quiet_NaN();
  gradient.stops[0].position = std::numeric_limits<double>::infinity();
  EXPECT_EQ(io::unwritable_gradient_numbers(source.fills[2]), 2U);
  EXPECT_EQ(io::unwritable_gradient_numbers(source), 2U);

  auto bin = read_styles_bin(SpanOf(write_styles_bin(source).value()));
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
  EXPECT_TRUE(std::isnan(bin.value().fills[2].gradient.degree));
  EXPECT_EQ(bin.value().fills[2].gradient.stops[0].position, std::numeric_limits<double>::infinity());

  const std::string fragment = io::fill_fragment(source.fills[2]);
  EXPECT_EQ(fragment.find("degree"), std::string::npos) << fragment;
  EXPECT_NE(fragment.find("<stop><color"), std::string::npos) << fragment;
  const std::string xml = io::write_styles(source);
  auto xlsx = io::read_styles(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  EXPECT_EQ(xlsx.value().fills[2].gradient.degree, 0.0);
  EXPECT_EQ(xlsx.value().fills[2].gradient.stops[0].position, 0.0);

  Workbook wb = Workbook::create();
  wb.mutable_styles().fills.push_back(source.fills[2]);
  const auto baseline = io::write_ooxml_with_result(Workbook::create());
  const auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(baseline) && static_cast<bool>(saved));
  EXPECT_EQ(saved.value().diagnostics.deferred_feature_count, baseline.value().diagnostics.deferred_feature_count + 2U);
}

TEST(XlsbStylesFidelity, ANonFiniteGradientNumberKeepsItsFillApartFromTheDefault) {
  const StylesTable source = ParseXlsxStyles();
  FillRecord nan_fill = source.fills[2];
  FillRecord zero_fill = source.fills[2];
  nan_fill.gradient.degree = std::numeric_limits<double>::quiet_NaN();
  zero_fill.gradient.degree = 0.0;
  EXPECT_EQ(io::fill_fragment(nan_fill), io::fill_fragment(zero_fill));
  EXPECT_NE(io::fill_identity(nan_fill), io::fill_identity(zero_fill));
  StylesTable table;
  DifferentialFormat dxf;
  dxf.has_fill = true;
  dxf.fill = zero_fill;
  EXPECT_EQ(io::intern_dxf(table, dxf), 0U);
  dxf.fill = nan_fill;
  EXPECT_EQ(io::intern_dxf(table, dxf), 1U);
  EXPECT_EQ(io::intern_dxf(table, dxf), 1U);
}

/// Payloads of every record of `type` in a styles part.
std::vector<std::vector<std::uint8_t>> Payloads(const std::vector<std::uint8_t>& bin, std::uint16_t type) {
  std::vector<std::vector<std::uint8_t>> out;
  ByteSpan cursor = SpanOf(bin);
  while (cursor.size > 0U) {
    auto rec = read_record(cursor);
    if (!rec) {
      break;
    }
    if (rec.value().type == type) {
      out.emplace_back(rec.value().payload.data, rec.value().payload.data + rec.value().payload.size);
    }
  }
  return out;
}

TEST(XlsbStylesFidelity, GradientBrtFillLayout) {
  const auto fills =
      Payloads(write_styles_bin(ParseXlsxStyles()).value(), static_cast<std::uint16_t>(XlsbRecordType::BrtFill));
  ASSERT_EQ(fills.size(), 4U);
  const std::vector<std::uint8_t>& path = fills[3];
  // fls, 2 x BrtColor, iGradientType, 5 x Xnum, cNumStop, 3 x (BrtColor, Xnum).
  ASSERT_EQ(path.size(), 4U + 16U + 4U + 40U + 4U + 3U * 16U);
  std::uint32_t fls = 0;
  std::memcpy(&fls, path.data(), 4U);
  EXPECT_EQ(fls, kBrtFillGradient);
  std::uint32_t type = 0;
  std::memcpy(&type, path.data() + 20U, 4U);
  EXPECT_EQ(type, 1U);
  double left = 0.0;
  std::memcpy(&left, path.data() + 32U, 8U);
  EXPECT_EQ(left, 0.2);
  std::uint32_t stops = 0;
  std::memcpy(&stops, path.data() + 64U, 4U);
  EXPECT_EQ(stops, 3U);
  double second_position = 0.0;
  std::memcpy(&second_position, path.data() + 68U + 16U + 8U, 8U);
  EXPECT_EQ(second_position, 0.5);
}

// An unset fill or border colour is written as Excel writes it. A fill's reads back unset; a line's reads back
// automatic, the colour Excel's .xlsx states for every line it saves.
TEST(XlsbStylesFidelity, UnsetFillColoursStayUnsetAndLinesReadBackAutomatic) {
  const std::vector<std::uint8_t> excel_package =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/globals/bookview_extlst.xlsb");
  std::string excel_styles;
  ASSERT_TRUE(test::extract_part(test::span_of(excel_package), "xl/styles.bin", &excel_styles));
  const std::vector<std::uint8_t> excel(excel_styles.begin(), excel_styles.end());
  const std::vector<std::uint8_t> ours = write_styles_bin(ParseXlsxStyles()).value();
  const auto fill_type = static_cast<std::uint16_t>(XlsbRecordType::BrtFill);
  const auto border_type = static_cast<std::uint16_t>(XlsbRecordType::BrtBorder);
  ASSERT_GE(Payloads(excel, fill_type).size(), 2U);
  EXPECT_EQ(Payloads(ours, fill_type)[0], Payloads(excel, fill_type)[0]);
  EXPECT_EQ(Payloads(ours, fill_type)[1], Payloads(excel, fill_type)[1]);
  ASSERT_GE(Payloads(excel, border_type).size(), 1U);
  EXPECT_EQ(Payloads(ours, border_type)[0], Payloads(excel, border_type)[0]);

  const std::string xml =
      R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
      R"(<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
      R"(<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>)"
      R"(<fills count="4"><fill><patternFill patternType="none"/></fill>)"
      R"(<fill><patternFill patternType="gray125"/></fill>)"
      R"(<fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill>)"
      R"(<fill><patternFill patternType="darkGray"><bgColor rgb="FF00FF00"/></patternFill></fill></fills>)"
      R"(<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>)"
      R"(<border><left style="thin"/><right/><top/><bottom style="thin"><color theme="1"/></bottom><diagonal/></border>)"
      R"(</borders>)"
      R"(<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>)"
      R"(<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>)"
      R"(</styleSheet>)";
  auto source = io::read_styles(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  ASSERT_TRUE(static_cast<bool>(source)) << source.error().message();
  auto back = read_styles_bin(SpanOf(write_styles_bin(source.value()).value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  ASSERT_EQ(back.value().fills.size(), 4U);
  for (std::size_t i = 0; i < 4U; ++i) {
    ExpectSameColor(source.value().fills[i].fg, back.value().fills[i].fg, "fill fg " + std::to_string(i));
    ExpectSameColor(source.value().fills[i].bg, back.value().fills[i].bg, "fill bg " + std::to_string(i));
  }
  ASSERT_EQ(back.value().borders.size(), 2U);
  const BorderRecord& border = back.value().borders[1];
  EXPECT_EQ(border.left.style, 1U);
  EXPECT_EQ(border.left.color.kind, ColorSpec::Kind::kAuto);
  EXPECT_EQ(border.left.color.tint, 0.0);
  EXPECT_EQ(border.right.color.kind, ColorSpec::Kind::kNone);
  EXPECT_EQ(border.bottom.color.kind, ColorSpec::Kind::kTheme);
  EXPECT_EQ(border.bottom.color.theme, 1U);
}

// A font's automatic colour is saved as Excel saves it (Mac 16.118): the automatic slot with a zero RGB, the bytes
// of a font that states no colour.
TEST(XlsbStylesFidelity, AutomaticFontColourIsWrittenAsTheUnstatedColour) {
  const std::string xml = R"(<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
                          R"(<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>)"
                          R"(<font><sz val="11"/><color auto="1"/><name val="Calibri"/></font></fonts>)"
                          R"(<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>)"
                          R"(</styleSheet>)";
  auto source = io::read_styles(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  ASSERT_TRUE(static_cast<bool>(source)) << source.error().message();
  const std::vector<std::vector<std::uint8_t>> fonts =
      Payloads(write_styles_bin(source.value()).value(), static_cast<std::uint16_t>(XlsbRecordType::BrtFont));
  ASSERT_EQ(fonts.size(), 2U);
  // Height, flags, weight, script, underline, family, charset and a reserved byte precede the colour.
  constexpr std::size_t kColorAt = 12U;
  const std::vector<std::uint8_t> excel = {0x01, 0x40, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00};
  for (const std::vector<std::uint8_t>& font : fonts) {
    ASSERT_GE(font.size(), kColorAt + excel.size());
    const auto color = font.begin() + static_cast<std::ptrdiff_t>(kColorAt);
    EXPECT_EQ(std::vector<std::uint8_t>(color, color + static_cast<std::ptrdiff_t>(excel.size())), excel);
  }
}

// The reading-order field's fourth value names no `readingOrder`: it reads as the context order, so the .xlsx
// written from the loaded styles loads again.
TEST(XlsbStylesFidelity, UnnamedReadingOrderReadsAsTheContextOrder) {
  StylesTable source = ParseXlsxStyles();
  ASSERT_FALSE(source.cell_xfs.empty());
  source.cell_xfs[0].reading_order = 3U;
  source.cell_xfs[0].has_reading_order = true;
  auto back = read_styles_bin(SpanOf(write_styles_bin(source).value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_EQ(back.value().cell_xfs[0].reading_order, 0U);
  EXPECT_FALSE(back.value().cell_xfs[0].has_reading_order);
  const std::string xml = io::write_styles(back.value());
  auto reread = io::read_styles(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  EXPECT_TRUE(static_cast<bool>(reread)) << (reread ? "" : reread.error().message());
}

// A differential border states only its own edges; the others stay unchanged rather than cleared.
TEST(XlsbStylesFidelity, DifferentialBorderKeepsItsUnstatedEdgesAbsent) {
  const std::string xml =
      R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>)"
      R"(<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
      R"(<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>)"
      R"(<fills count="2"><fill><patternFill patternType="none"/></fill>)"
      R"(<fill><patternFill patternType="gray125"/></fill></fills>)"
      R"(<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>)"
      R"(<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>)"
      R"(<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>)"
      R"(<dxfs count="1"><dxf><border><bottom style="thin"><color rgb="FFFF0000"/></bottom></border></dxf></dxfs>)"
      R"(</styleSheet>)";
  auto source = io::read_styles(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  ASSERT_TRUE(static_cast<bool>(source)) << source.error().message();
  ASSERT_FALSE(source.value().dxfs.at(0).border.left.present);
  auto back = read_styles_bin(SpanOf(write_styles_bin(source.value()).value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  ASSERT_EQ(back.value().dxfs.size(), 1U);
  const BorderRecord& border = back.value().dxfs[0].border;
  EXPECT_TRUE(back.value().dxfs[0].has_border);
  EXPECT_TRUE(border.bottom.present);
  EXPECT_EQ(border.bottom.style, 1U);
  for (const BorderSide* side : {&border.left, &border.right, &border.top, &border.diagonal}) {
    EXPECT_FALSE(side->present);
  }
}

/// The property types of a BrtDXF payload, in order.
std::vector<std::uint16_t> PropTypes(const std::vector<std::uint8_t>& dxf) {
  std::vector<std::uint16_t> types;
  for (std::size_t at = 6U; at + 4U <= dxf.size();) {
    types.push_back(static_cast<std::uint16_t>(dxf[at] | (dxf[at + 1U] << 8U)));
    const std::size_t size = static_cast<std::size_t>(dxf[at + 2U] | (dxf[at + 3U] << 8U));
    at += size == 0U ? dxf.size() : size;
  }
  return types;
}

TEST(XlsbStylesFidelity, DxfPropertiesUseSpecTypes) {
  const auto dxfs = Payloads(write_styles_bin(ParseXlsxStyles()).value(), kBrtDxf);
  ASSERT_EQ(dxfs.size(), 2U);
  EXPECT_EQ(PropTypes(dxfs[0]),
            (std::vector<std::uint16_t>{kDxfPropOutline, kDxfPropShadow, kDxfPropCondense, kDxfPropExtend}));
  // A gradient replaces the pattern property (XFProps forbids both).
  EXPECT_EQ(PropTypes(dxfs[1]), (std::vector<std::uint16_t>{kDxfPropFillGradient, kDxfPropGradientStop,
                                                            kDxfPropGradientStop, kDxfPropItalic}));
}

TEST(XlsbStylesFidelity, WorkbookSaveKeepsGradientsAndToggles) {
  const StylesTable source = ParseXlsxStyles();
  Workbook wb = Workbook::create_empty();
  wb.sheet(wb.add_sheet("S")).set_cell_value(0U, 0U, Value::number(1.0));
  wb.set_styles(StylesTable(source));
  // A save writes only referenced dxfs, so one CF rule names each. Saved dxfs
  // run in reverse block order, so the blocks name the dxfs last to first.
  for (std::size_t i = source.dxfs.size(); i-- > 0U;) {
    cf::ConditionalFormat block;
    block.sqref = {cf::CFCellRange{{0, 0}, {0, 0}}};
    cf::CFRule rule;
    rule.priority = static_cast<std::int32_t>(source.dxfs.size() - i);
    rule.formula1 = "$A$1>0";
    rule.dxf_id = static_cast<std::uint32_t>(i);
    block.rules.push_back(std::move(rule));
    wb.sheet(0).mutable_conditional_formats().push_back(std::move(block));
  }
  auto first = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  auto loaded = read_xlsb(SpanOf(first.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ExpectFidelity(source, loaded.value().workbook.styles());

  // xlsb -> xlsb: the reloaded book saves and reloads with the same styles.
  auto second = write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(second)) << second.error().message();
  auto reloaded = read_xlsb(SpanOf(second.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  ExpectFidelity(source, reloaded.value().workbook.styles());
}

StylesTable WithNamedStyles() {
  StylesTable table = ParseXlsxStyles();
  table.cell_styles.clear();
  CellStyleRecord normal;
  normal.name = "Normal";
  normal.builtin_id = 0U;
  CellStyleRecord heading;
  heading.name = "Heading 1";
  heading.builtin_id = 16U;
  heading.i_level = 1U;
  heading.custom_builtin = true;
  CellStyleRecord custom;
  custom.name = "My Style";
  custom.hidden = true;
  table.cell_styles = {normal, heading, custom};
  return table;
}

TEST(XlsbStylesFidelity, NamedCellStylesRoundTripThroughStylesBin) {
  const StylesTable source = WithNamedStyles();
  auto back = read_styles_bin(SpanOf(write_styles_bin(source).value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  ASSERT_EQ(back.value().cell_styles.size(), source.cell_styles.size());
  for (std::size_t i = 0; i < source.cell_styles.size(); ++i) {
    const CellStyleRecord& a = back.value().cell_styles[i];
    const CellStyleRecord& e = source.cell_styles[i];
    EXPECT_EQ(a.name, e.name) << i;
    EXPECT_EQ(a.xf_id, e.xf_id) << i;
    EXPECT_EQ(a.builtin_id, e.builtin_id) << i;
    EXPECT_EQ(a.i_level, e.i_level) << i;
    EXPECT_EQ(a.hidden, e.hidden) << i;
    EXPECT_EQ(a.custom_builtin, e.custom_builtin) << i;
  }
}

TEST(XlsbStylesFidelity, ATruncatedBrtStyleFailsTheRead) {
  std::vector<std::uint8_t> bad;
  constexpr std::uint8_t kShortStyle[] = {48, 3, 0, 0, 0};
  bad.assign(std::begin(kShortStyle), std::end(kShortStyle));
  EXPECT_FALSE(static_cast<bool>(read_styles_bin(SpanOf(bad))));
}

TEST(XlsbStylesFidelity, NamedCellStylesSurviveXlsbToXlsbAndXlsx) {
  Workbook wb = Workbook::create_empty();
  wb.sheet(wb.add_sheet("S")).set_cell_value(0U, 0U, Value::number(1.0));
  wb.set_styles(WithNamedStyles());
  auto first = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  auto loaded = read_xlsb(SpanOf(first.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto second = write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(second)) << second.error().message();
  auto reloaded = read_xlsb(SpanOf(second.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  // Every style survives (Normal, a customBuiltin built-in, a custom), sorted
  // by saved name as Excel writes BrtStyle.
  const auto& styles = reloaded.value().workbook.styles().cell_styles;
  ASSERT_EQ(styles.size(), 3U);
  EXPECT_EQ(styles[0].name, "Heading 1");
  EXPECT_EQ(styles[0].builtin_id, 16U);
  EXPECT_EQ(styles[1].name, "My Style");
  EXPECT_EQ(styles[2].name, "Normal");

  auto xlsx = write_ooxml(reloaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  std::string xml;
  ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/styles.xml", &xml));
  EXPECT_NE(xml.find("name=\"Heading 1\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("name=\"My Style\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("builtinId=\"16\""), std::string::npos) << xml;
}

// A save under the ja-JP profile drops the unused built-in and writes the used
// one under its locale name, its cell xf following it to the new style xf.
TEST(XlsbStylesFidelity, JaProfileSaveDropsAnUnusedBuiltinAndLocalizesAUsedOne) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  StylesTable styles = wb.styles();
  for (const std::uint32_t builtin_id : {16U, 26U}) {
    CellXf xf;
    xf.num_fmt_id = static_cast<std::uint16_t>(builtin_id);
    styles.cell_style_xfs.push_back(xf);
    CellStyleRecord record;
    record.name = builtin_id == 16U ? "Heading 1" : "Good";
    record.builtin_id = builtin_id;
    record.xf_id = static_cast<std::uint32_t>(styles.cell_style_xfs.size() - 1U);
    styles.cell_styles.push_back(record);
  }
  CellXf cell_xf;
  cell_xf.xf_id = styles.cell_styles.back().xf_id;
  styles.cell_xfs.push_back(cell_xf);
  const auto cell_xf_index = static_cast<std::uint32_t>(styles.cell_xfs.size() - 1U);
  wb.set_styles(std::move(styles));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(0U, 0U, 0U, cell_xf_index)));

  auto saved = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = read_xlsb(SpanOf(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const StylesTable& back = loaded.value().workbook.styles();
  ASSERT_EQ(back.cell_styles.size(), 2U);
  const CellStyleRecord* good = nullptr;
  for (const CellStyleRecord& record : back.cell_styles) {
    EXPECT_NE(record.builtin_id, 16U) << record.name;
    good = record.builtin_id == 26U ? &record : good;
  }
  ASSERT_NE(good, nullptr);
  EXPECT_EQ(good->name, "良い");
  ASSERT_LT(good->xf_id, back.cell_style_xfs.size());
  EXPECT_EQ(back.cell_style_xfs[good->xf_id].num_fmt_id, 26U);
  ASSERT_LT(cell_xf_index, back.cell_xfs.size());
  EXPECT_EQ(back.cell_xfs[cell_xf_index].xf_id, good->xf_id);
  EXPECT_EQ(wb.styles().cell_styles.size(), 3U);
}

// A retained styles.bin still matching the model passes through byte for byte
// under any profile, keeping the names it stores; a style edit regenerates it.
TEST(XlsbStylesFidelity, ARetainedStylesPartPassesThroughUnderAnyProfile) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  auto first = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  auto loaded = read_xlsb(SpanOf(first.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& book = loaded.value().workbook;

  // Under ja-JP a regenerated part would say 標準; the retained one says Normal.
  book.set_excel_profile(mac_365_ja_jp_profile());
  PartNumberAllocator numbers;
  auto kept = BuildEmissionPlan(book, false, false, false, 0U, {}, claim_sheet_paths(book, numbers),
                                left_out_pivot_parts(book, nullptr), nullptr);
  ASSERT_TRUE(static_cast<bool>(kept)) << kept.error().message();
  EXPECT_FALSE(kept.value().has_generated_styles);
  auto second = write_xlsb(book);
  ASSERT_TRUE(static_cast<bool>(second)) << second.error().message();
  auto reloaded = read_xlsb(SpanOf(second.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  const auto& names = reloaded.value().workbook.styles().cell_styles;
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names[0].name, "Normal");
  EXPECT_EQ(names[0].builtin_id, 0U);
}

TEST(XlsbStylesFidelity, ExcelWrittenNamedStylesLoad) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/sheet_view_frozen.xlsb";
  std::vector<std::uint8_t> bytes;
  FILE* f = std::fopen(path.c_str(), "rb");
  ASSERT_NE(f, nullptr) << path;
  std::uint8_t buf[4096];
  for (std::size_t n; (n = std::fread(buf, 1, sizeof buf, f)) > 0;) {
    bytes.insert(bytes.end(), buf, buf + n);
  }
  std::fclose(f);
  auto loaded = read_xlsb(SpanOf(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const auto& styles = loaded.value().workbook.styles().cell_styles;
  ASSERT_GT(styles.size(), 10U);
  bool accent = false;
  bool normal = false;
  for (const CellStyleRecord& style : styles) {
    accent = accent || (style.builtin_id == 30U && style.xf_id == 19U);
    normal = normal || (style.builtin_id == 0U && style.xf_id == 0U);
  }
  EXPECT_TRUE(accent);
  EXPECT_TRUE(normal);
}

/// The bytes of `fixture` under the Excel PivotTable twins.
std::vector<std::uint8_t> PackageEntryFile(const std::string& fixture) {
  std::vector<std::uint8_t> bytes;
  FILE* f = std::fopen((std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_pivot_twins/" + fixture).c_str(), "rb");
  EXPECT_NE(f, nullptr) << fixture;
  if (f == nullptr) {
    return bytes;
  }
  std::uint8_t buf[4096];
  for (std::size_t n; (n = std::fread(buf, 1, sizeof buf, f)) > 0;) {
    bytes.insert(bytes.end(), buf, buf + n);
  }
  std::fclose(f);
  return bytes;
}

std::vector<std::uint8_t> PackageEntry(const std::string& fixture, const char* entry) {
  const std::vector<std::uint8_t> bytes = PackageEntryFile(fixture);
  ZipReader zip;
  if (!zip.open(SpanOf(bytes)) || !zip.has_entry(entry)) {
    ADD_FAILURE() << fixture << " has no " << entry;
    return {};
  }
  auto part = zip.read_entry(entry);
  return part ? std::move(part.value()) : std::vector<std::uint8_t>{};
}

/// The `<cellXfs>` positions whose BrtXF sets fSxButton.
std::vector<std::size_t> SxButtonXfs(const std::vector<std::uint8_t>& bin) {
  std::vector<std::size_t> out;
  ByteSpan cursor = SpanOf(bin);
  bool in_cell_xfs = false;
  std::size_t index = 0U;
  while (cursor.size > 0U) {
    auto rec = read_record(cursor);
    if (!rec) {
      break;
    }
    const std::uint16_t type = rec.value().type;
    in_cell_xfs = type == static_cast<std::uint16_t>(XlsbRecordType::BrtBeginCellXFs) ||
                  (in_cell_xfs && type != static_cast<std::uint16_t>(XlsbRecordType::BrtEndCellXFs));
    if (in_cell_xfs && type == static_cast<std::uint16_t>(XlsbRecordType::BrtXF)) {
      const std::uint8_t* p = rec.value().payload.data;
      if (rec.value().payload.size >= 14U && ((p[12] | (p[13] << 8)) & 0x4000) != 0) {
        out.push_back(index);
      }
      ++index;
    }
  }
  return out;
}

/// The `cell_xfs` positions whose unmodelled attributes are `pivotButton="1"`.
std::vector<std::size_t> PivotButtonXfs(const StylesTable& styles) {
  std::vector<std::size_t> out;
  for (std::size_t i = 0; i < styles.cell_xfs.size(); ++i) {
    if (styles.cell_xfs[i].extra_attrs == " pivotButton=\"1\"") {
      out.push_back(i);
    }
  }
  return out;
}

// Excel saves a PivotTable button xf as `pivotButton="1"` in .xlsx and as BrtXF fSxButton in .xlsb.
TEST(XlsbStylesFidelity, PivotButtonIsTheBrtXfSxButtonBit) {
  for (const char* name : {"C05_sort_asc", "B17_page_field", "D04_data_renamed"}) {
    SCOPED_TRACE(name);
    const std::string stem(name);
    const std::vector<std::uint8_t> excel_bin = PackageEntry(stem + ".xlsb", "xl/styles.bin");
    auto xlsx = io::read_styles(PackageEntry(stem + ".xlsx", "xl/styles.xml"));
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    const std::vector<std::size_t> buttons = PivotButtonXfs(xlsx.value());
    ASSERT_FALSE(buttons.empty());
    ASSERT_EQ(SxButtonXfs(excel_bin), buttons);

    auto from_bin = read_styles_bin(SpanOf(excel_bin));
    ASSERT_TRUE(static_cast<bool>(from_bin)) << from_bin.error().message();
    EXPECT_EQ(PivotButtonXfs(from_bin.value()), buttons);
    auto written = write_styles_bin(xlsx.value());
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    EXPECT_EQ(SxButtonXfs(written.value()), buttons);
  }
}

std::uint32_t DeferredOnXlsbSave(const Workbook& wb) {
  auto saved = write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(saved));
  return saved ? saved.value().diagnostics.deferred_feature_count : 0U;
}

// styles.bin carries no style extension beyond the built-in default slicer and timeline styles Excel's own .xlsx
// declares, and no colour list but the palette and the recently used colours; an .xlsb save counts each one left out.
TEST(XlsbStylesFidelity, StyleSheetContentTheBinaryPartLeavesOutIsCountedAsDeferred) {
  auto loaded = read_ooxml(SpanOf(PackageEntryFile("C05_sort_asc.xlsx")));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  ASSERT_NE(wb.styles().ext_lst_xml.find("defaultSlicerStyle=\"SlicerStyleLight1\""), std::string::npos);
  EXPECT_EQ(unwritten_styles(wb.styles()), 0U);
  const std::uint32_t base = DeferredOnXlsbSave(wb);

  StylesTable& styles = wb.mutable_styles();
  styles.colors_xml = "<colors><mruColors><color rgb=\"FF112233\"/></mruColors><other/></colors>";
  EXPECT_EQ(DeferredOnXlsbSave(wb), base + 1U);
  const std::string builtin = styles.ext_lst_xml;
  const std::string::size_type at = builtin.find("SlicerStyleLight1");
  ASSERT_NE(at, std::string::npos);
  styles.ext_lst_xml = std::string(builtin).replace(at, 17U, "SlicerStyleDark2");
  EXPECT_EQ(DeferredOnXlsbSave(wb), base + 2U);
  styles.ext_lst_xml = builtin;
  styles.unknown_top_level_xml.push_back("<futureSection/>");
  EXPECT_EQ(DeferredOnXlsbSave(wb), base + 2U);
}

// The recently used colours are the records Excel saves after the table styles: 473, 569, one 572 per colour, 570, 474.
TEST(XlsbStylesFidelity, RecentColorsAreRecordsInThePaletteBlock) {
  constexpr std::string_view kRecent =
      "<colors><mruColors><color rgb=\"FF808080\"/><color rgb=\"FFF2F2F2\"/></mruColors></colors>";
  StylesTable table = ParseXlsxStyles();
  const std::size_t base = unwritten_styles(table);
  table.colors_xml = std::string(kRecent);
  EXPECT_EQ(unwritten_styles(table), base);
  auto bytes = write_styles_bin(table);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  std::vector<std::pair<std::uint16_t, std::vector<std::uint8_t>>> palette;
  bool inside = false;
  for (const FramedRecord& rec : split_records(bytes.value())) {
    inside = inside || rec.type == 473U;
    if (inside) {
      palette.emplace_back(rec.type, std::vector<std::uint8_t>(rec.payload.data, rec.payload.data + rec.payload.size));
    }
    inside = inside && rec.type != 474U;
  }
  const std::vector<std::pair<std::uint16_t, std::vector<std::uint8_t>>> expected = {
      {473U, {}},
      {569U, {}},
      {572U, {0x05U, 0xFFU, 0U, 0U, 0x80U, 0x80U, 0x80U, 0xFFU}},
      {572U, {0x05U, 0xFFU, 0U, 0U, 0xF2U, 0xF2U, 0xF2U, 0xFFU}},
      {570U, {}},
      {474U, {}},
  };
  EXPECT_EQ(palette, expected);
  auto read = read_styles_bin(SpanOf(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  EXPECT_EQ(read.value().colors_xml, kRecent);

  // Beside a palette both lists read back; a colour with no value has no record.
  table.indexed_colors = {0xFF010203U, 0xFF040506U};
  table.colors_xml = "<colors><mruColors><color/><color theme=\"4\" tint=\"-0.5\"/></mruColors></colors>";
  EXPECT_EQ(unwritten_styles(table), base + 1U);
  bytes = write_styles_bin(table);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  read = read_styles_bin(SpanOf(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  EXPECT_EQ(read.value().indexed_colors, table.indexed_colors);
  EXPECT_NE(read.value().colors_xml.find("<mruColors><color theme=\"4\" tint=\"-0.4"), std::string::npos)
      << read.value().colors_xml;
}

// A style record field the binary records have no place for counts once per record that carries it.
TEST(XlsbStylesFidelity, StyleRecordFieldsTheBinaryPartLeavesOutAreCountedAsDeferred) {
  StylesTable table = ParseXlsxStyles();
  const std::size_t base = unwritten_styles(table);
  ASSERT_FALSE(table.borders.empty());
  table.borders[0].trailing_children_xml = "<vertical style=\"thin\"/>";
  EXPECT_EQ(unwritten_styles(table), base + 1U);

  DifferentialFormat dxf;
  dxf.has_font = true;
  dxf.font.scheme = 2U;
  dxf.has_border = true;
  dxf.border.leading_children_xml = "<start style=\"thin\"/>";
  table.dxfs.push_back(dxf);
  EXPECT_EQ(unwritten_styles(table), base + 3U);

  ASSERT_FALSE(table.cell_xfs.empty());
  table.cell_xfs[0].has_relative_indent = true;
  table.cell_xfs[0].relative_indent = 0;
  EXPECT_EQ(unwritten_styles(table), base + 3U);
  table.cell_xfs[0].relative_indent = 1;
  EXPECT_EQ(unwritten_styles(table), base + 4U);

  CellStyleRecord level;
  level.name = "RowLevel_9";
  level.builtin_id = 1U;
  level.i_level = 300U;
  table.cell_styles.push_back(level);
  EXPECT_EQ(unwritten_styles(table), base + 5U);

  CustomTableStyle style;
  style.name = "Custom";
  style.extra_attrs = " xr9:uid=\"{00000000-0000-0000-0000-000000000001}\"";
  TableStyleElement element;
  element.type = "wholeTable";
  style.elements.push_back(element);
  table.table_styles.styles.push_back(style);
  EXPECT_EQ(unwritten_styles(table), base + 5U);
  // A loaded style keeps the declaration of the prefix its uid uses.
  constexpr const char* kDeclared =
      " xmlns:xr9=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision9\""
      " xr9:uid=\"{00000000-0000-0000-0000-000000000001}\"";
  table.table_styles.styles.back().extra_attrs = std::string(kDeclared) + " future=\"1\"";
  EXPECT_EQ(unwritten_styles(table), base + 6U);
  table.table_styles.styles.back().extra_attrs = kDeclared;
  EXPECT_EQ(unwritten_styles(table), base + 5U);
  table.table_styles.styles.back().elements.back().extra_attrs = " future=\"1\"";
  EXPECT_EQ(unwritten_styles(table), base + 6U);

  table.borders[0].extra_attrs = " outline=\"0\"";
  EXPECT_EQ(unwritten_styles(table), base + 6U);
  table.borders[0].trailing_children_xml.clear();
  EXPECT_EQ(unwritten_styles(table), base + 6U);
  table.borders[0].extra_attrs.clear();
  EXPECT_EQ(unwritten_styles(table), base + 5U);

  DifferentialFormat aligned;
  aligned.alignment_xml = "<alignment horizontal=\"center\"/>";
  table.dxfs.push_back(aligned);
  EXPECT_EQ(unwritten_styles(table), base + 6U);
  table.dxfs.back().protection_xml = "<protection locked=\"0\"/>";
  EXPECT_EQ(unwritten_styles(table), base + 6U);
}

StylesTable TableWithGradientStops(std::size_t stops, bool in_dxf) {
  StylesTable table = ParseXlsxStyles();
  GradientFill gradient;
  gradient.stops.assign(stops, GradientStop{});
  if (in_dxf) {
    table.dxfs[1].fill.gradient = gradient;
    table.dxfs[1].fill.has_gradient = true;
  } else {
    table.fills[3].gradient = gradient;
  }
  return table;
}

TEST(XlsbStylesFidelity, EveryGradientStopIsWrittenAndThoseOverTheEngineCeilingFailTheLoad) {
  for (const bool in_dxf : {false, true}) {
    // 300 stops are past the 256 a BrtFill record is documented to hold; all of them survive.
    const std::vector<std::uint8_t> wide = write_styles_bin(TableWithGradientStops(300U, in_dxf)).value();
    auto back = read_styles_bin(SpanOf(wide));
    ASSERT_TRUE(static_cast<bool>(back)) << in_dxf << ": " << back.error().message();
    const GradientFill& kept = in_dxf ? back.value().dxfs[1].fill.gradient : back.value().fills[3].gradient;
    EXPECT_EQ(kept.stops.size(), 300U);

    const std::vector<std::uint8_t> over =
        write_styles_bin(TableWithGradientStops(kMaxGradientStops + 1U, in_dxf)).value();
    auto refused = read_styles_bin(SpanOf(over));
    ASSERT_FALSE(static_cast<bool>(refused)) << in_dxf;
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kSecurityResourceLimit);
    EXPECT_EQ(refused.error().context(), "part=gradient_stops requested=1025 limit=1024");
  }
}

// Excel stores a tint as trunc(tint * 32767), and every stored step survives load and save unchanged.
TEST(BrtColorTint, StoresTruncatedTowardZeroAsExcelDoes) {
  EXPECT_EQ(encode_brt_tint(0.5), 16383);
  EXPECT_EQ(encode_brt_tint(-0.25), -8191);
  EXPECT_EQ(encode_brt_tint(0.123455), 4045);
  EXPECT_EQ(encode_brt_tint(0.00003), 0);
  for (int raw = -32767; raw <= 32767; ++raw) {
    ASSERT_EQ(encode_brt_tint(quantize_tint(static_cast<double>(raw) / kTintScale)), raw);
  }
}

// Excel's own saves of tinted rgb / indexed / system / auto colours: columns A..K of row 1 (font), 2 (fill) and
// 3 (left border) hold fonts 1..11, fills 2..12 and borders 1..11; palette.xlsx redefines indexed 10 as green.
std::vector<std::uint8_t> ColorTintFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/color_tint/" + name;
  std::vector<std::uint8_t> bytes;
  FILE* f = std::fopen(path.c_str(), "rb");
  EXPECT_NE(f, nullptr) << path;
  if (f == nullptr) {
    return bytes;
  }
  std::uint8_t buf[4096];
  for (std::size_t n; (n = std::fread(buf, 1, sizeof buf, f)) > 0;) {
    bytes.insert(bytes.end(), buf, buf + n);
  }
  std::fclose(f);
  return bytes;
}

Workbook LoadColorTint(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ColorTintFixture(name);
  if (name.size() > 5U && name.compare(name.size() - 5U, 5U, ".xlsb") == 0) {
    auto read = read_xlsb(SpanOf(bytes));
    EXPECT_TRUE(static_cast<bool>(read)) << name;
    return read ? std::move(read.value().workbook) : Workbook::create_empty();
  }
  auto read = io::read_ooxml(SpanOf(bytes));
  EXPECT_TRUE(static_cast<bool>(read)) << name;
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

std::string PartText(const std::vector<std::uint8_t>& package, const char* part) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto entry = zip.read_entry(part);
  EXPECT_TRUE(static_cast<bool>(entry)) << part;
  return entry ? std::string(entry.value().begin(), entry.value().end()) : std::string();
}

// The colours Excel draws for columns A..K, as its object model reports them.
constexpr std::uint32_t kTintedFont[] = {0xFF800000U, 0xFF800000U, 0xFFFF6666U, 0xFFB4C6E7U, 0xFF800000U, 0xFFFF6666U,
                                         0xFF000000U, 0xFF808080U, 0xFF000000U, 0xFF7E350EU, 0xFF0000FFU};
constexpr std::uint32_t kTintedFill[] = {0xFF800000U, 0xFF800000U, 0xFFFF6666U, 0xFFB4C6E7U, 0xFF800000U, 0xFFFF6666U,
                                         0xFFFFFFFFU, 0xFF808080U, 0xFFFFFFFFU, 0xFF7E350EU, 0xFF0000FFU};

// A tint draws on a literal, palette and theme colour and on the system background, not on auto or indexed 64.
TEST(ColorTint, ExcelTintedSelectorsDrawAsExcelDoes) {
  for (const char* name : {"colors.xlsx", "colors.xlsb", "palette.xlsx", "palette.xlsb"}) {
    const Workbook wb = LoadColorTint(name);
    const StylesTable& styles = wb.styles();
    ASSERT_GE(styles.fonts.size(), 12U) << name;
    ASSERT_GE(styles.fills.size(), 13U) << name;
    ASSERT_GE(styles.borders.size(), 12U) << name;
    const bool palette = std::string(name).rfind("palette", 0) == 0;
    for (std::size_t c = 0; c < 11U; ++c) {
      std::uint32_t font = kTintedFont[c];
      std::uint32_t fill = kTintedFill[c];
      if (palette && c == 4U) {
        font = fill = 0xFF008000U;
      } else if (palette && c == 5U) {
        font = fill = 0xFF66FF66U;
      }
      const std::string where = std::string(name) + " column " + static_cast<char>('A' + c);
      EXPECT_EQ(resolve_color(wb, styles.fonts[c + 1U].color, ColorContext::kFont).argb, font) << where;
      EXPECT_EQ(resolve_color(wb, styles.fills[c + 2U].fg, ColorContext::kFillForeground).argb, fill) << where;
      EXPECT_EQ(resolve_color(wb, styles.borders[c + 1U].left.color, ColorContext::kBorder).argb, font) << where;
    }
  }
}

// Both containers carry the tint on every selector, a tinted automatic fill or line colour included; Excel's .xlsx
// states no colour for an automatic font.
TEST(ColorTint, XlsxAndXlsbLoadTheSameTints) {
  const Workbook xlsx = LoadColorTint("colors.xlsx");
  const Workbook xlsb = LoadColorTint("colors.xlsb");
  const StylesTable& a = xlsx.styles();
  const StylesTable& b = xlsb.styles();
  ASSERT_GE(b.fills.size(), 13U);
  EXPECT_EQ(a.fonts[5].color.kind, ColorSpec::Kind::kIndexed);
  EXPECT_EQ(a.fonts[5].color.tint, -16383.0 / kTintScale);
  EXPECT_EQ(a.fills[10].fg.kind, ColorSpec::Kind::kAuto);
  EXPECT_EQ(a.fills[10].fg.tint, -16383.0 / kTintScale);
  EXPECT_EQ(a.borders[9].left.color.kind, ColorSpec::Kind::kAuto);
  for (std::size_t c = 0; c < 11U; ++c) {
    const std::string where = std::string("column ") + static_cast<char>('A' + c);
    ExpectSameColor(a.fonts[c + 1U].color, b.fonts[c + 1U].color, where + " font");
    ExpectSameColor(a.fills[c + 2U].fg, b.fills[c + 2U].fg, where + " fill");
    ExpectSameColor(a.borders[c + 1U].left.color, b.borders[c + 1U].left.color, where + " border");
  }
  const std::vector<SparklineGroup> ga = read_sparkline_groups(xlsx.sheet(0).ext_lst_xml());
  const std::vector<SparklineGroup> gb = read_sparkline_groups(xlsb.sheet(0).ext_lst_xml());
  ASSERT_EQ(ga.size(), 1U);
  ASSERT_EQ(gb.size(), 1U);
  EXPECT_EQ(gb[0].color_series.kind, ColorSpec::Kind::kRgb);
  EXPECT_EQ(gb[0].color_series.tint, -16383.0 / kTintScale);
  ExpectSameColor(ga[0].color_series, gb[0].color_series, "colorSeries");
  ExpectSameColor(ga[0].color_negative, gb[0].color_negative, "colorNegative");
  ExpectSameColor(ga[0].color_markers, gb[0].color_markers, "colorMarkers");
  ExpectSameColor(ga[0].color_last, gb[0].color_last, "colorLast");
}

// A save writes each tint in Excel's spelling, on the selector it came with.
TEST(ColorTint, XlsxSaveKeepsTintOnEverySelector) {
  for (const char* name : {"colors.xlsx", "colors.xlsb"}) {
    const Workbook wb = LoadColorTint(name);
    auto saved = wb.save();
    ASSERT_TRUE(static_cast<bool>(saved)) << name;
    const std::string styles = PartText(saved.value(), "xl/styles.xml");
    for (const char* expected : {
             R"(<color rgb="FFFF0000" tint="-0.499984740745262"/>)",
             R"(<color rgb="FF4472C4" tint="0.59999389629810485"/>)",
             R"(<color indexed="10" tint="0.39997558519241921"/>)",
             R"(<color indexed="64" tint="-0.499984740745262"/>)",
             R"(<fgColor indexed="65" tint="-0.499984740745262"/>)",
             R"(<color theme="5" tint="-0.499984740745262"/>)",
         }) {
      EXPECT_NE(styles.find(expected), std::string::npos) << name << ": " << expected;
    }
    const std::string sheet = PartText(saved.value(), "xl/worksheets/sheet1.xml");
    EXPECT_NE(sheet.find(R"(<tabColor rgb="FFFF0000" tint="-0.499984740745262"/>)"), std::string::npos) << name;
    EXPECT_NE(sheet.find(R"(<x14:colorSeries rgb="FFFF0000" tint="-0.499984740745262"/>)"), std::string::npos) << name;
    EXPECT_NE(sheet.find(R"(<x14:colorNegative indexed="10" tint="0.39997558519241921"/>)"), std::string::npos) << name;
  }
  const std::string auto_border = R"(<color auto="1" tint="-0.499984740745262"/>)";
  auto saved = LoadColorTint("colors.xlsx").save();
  ASSERT_TRUE(static_cast<bool>(saved));
  EXPECT_NE(PartText(saved.value(), "xl/styles.xml").find(auto_border), std::string::npos);
}

// The tab colour carries its tint through both containers and draws through the workbook palette.
TEST(ColorTint, TabColourTintSurvivesBothContainers) {
  struct Case {
    const char* book;
    ColorSpec::Kind kind;
    double tint;
    std::uint32_t drawn;
  };
  for (const Case& t : {Case{"colors", ColorSpec::Kind::kRgb, -16383.0 / kTintScale, 0xFF800000U},
                        Case{"palette", ColorSpec::Kind::kIndexed, -16383.0 / kTintScale, 0xFF008000U},
                        Case{"tab_indexed", ColorSpec::Kind::kIndexed, 13106.0 / kTintScale, 0xFFFF6666U}}) {
    for (const char* ext : {".xlsx", ".xlsb"}) {
      const std::string name = std::string(t.book) + ext;
      const Workbook wb = LoadColorTint(name);
      const ColorSpec& tab = wb.sheet(0).print_settings().tab_color;
      EXPECT_EQ(tab.kind, t.kind) << name;
      EXPECT_EQ(tab.tint, t.tint) << name;
      EXPECT_EQ(resolve_color(wb, tab, ColorContext::kFillForeground).argb, t.drawn) << name;
    }
  }
}

// The written BrtWsProp tab colour carries the tint and, for an indexed colour, the tinted RGBA, as Excel's does.
TEST(ColorTint, XlsbTabColourBytesMatchExcel) {
  const std::vector<std::uint8_t> excel = ColorTintFixture("tab_indexed.xlsb");
  auto written = write_xlsb(LoadColorTint("tab_indexed.xlsx"));
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const auto tab_bytes = [](const std::vector<std::uint8_t>& package) {
    ZipReader zip;
    EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
    auto sheet = zip.read_entry("xl/worksheets/sheet1.bin");
    EXPECT_TRUE(static_cast<bool>(sheet));
    std::vector<std::uint8_t> color;
    if (!sheet) {
      return color;
    }
    ByteSpan rest = SpanOf(sheet.value());
    while (rest.size > 0U) {
      auto rec = read_record(rest);
      if (!rec) {
        break;
      }
      if (rec.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp) &&
          rec.value().payload.size >= 11U) {
        color.assign(rec.value().payload.data + 3U, rec.value().payload.data + 11U);
        break;
      }
    }
    return color;
  };
  const std::vector<std::uint8_t> expected = {0x03U, 0x0AU, 0x32U, 0x33U, 0xFFU, 0x66U, 0x66U, 0xFFU};
  EXPECT_EQ(tab_bytes(excel), expected);
  EXPECT_EQ(tab_bytes(written.value()), expected);
}

// The custom palette loads from both containers and is written as Excel's palette records.
TEST(ColorTint, XlsbPaletteMatchesExcel) {
  const auto palette_records = [](const std::vector<std::uint8_t>& package) {
    ZipReader zip;
    EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
    auto styles = zip.read_entry("xl/styles.bin");
    EXPECT_TRUE(static_cast<bool>(styles));
    std::vector<std::vector<std::uint8_t>> records;
    if (!styles) {
      return records;
    }
    ByteSpan rest = SpanOf(styles.value());
    bool inside = false;
    while (rest.size > 0U) {
      auto rec = read_record(rest);
      if (!rec) {
        break;
      }
      inside = inside || rec.value().type == kBrtBeginColorPalette;
      if (inside) {
        std::vector<std::uint8_t> bytes = {static_cast<std::uint8_t>(rec.value().type),
                                           static_cast<std::uint8_t>(rec.value().type >> 8U)};
        bytes.insert(bytes.end(), rec.value().payload.data, rec.value().payload.data + rec.value().payload.size);
        records.push_back(bytes);
      }
      if (rec.value().type == kBrtEndColorPalette) {
        break;
      }
    }
    return records;
  };
  for (const char* name : {"palette.xlsx", "palette.xlsb"}) {
    const Workbook wb = LoadColorTint(name);
    ASSERT_EQ(wb.styles().indexed_colors.size(), 64U) << name;
    EXPECT_EQ(wb.styles().indexed_colors[2], 0xFFFF0000U) << name;
    EXPECT_EQ(wb.styles().indexed_colors[10], 0xFF00FF00U) << name;
  }
  auto written = write_xlsb(LoadColorTint("palette.xlsx"));
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const auto expected = palette_records(ColorTintFixture("palette.xlsb"));
  EXPECT_EQ(expected.size(), 68U);
  EXPECT_EQ(palette_records(written.value()), expected);
}

TEST(XlsbStylesFidelity, OutOfRangeStyleIndicesFallBackToRecordZero) {
  StylesTable source;
  source.fonts = {FontRecord{}, FontRecord{}};
  source.fills = {FillRecord{}};
  source.borders = {BorderRecord{}};
  source.cell_style_xfs = {CellXf{}};
  CellXf dangling;
  dangling.font_index = 7U;
  dangling.fill_index = 5U;
  dangling.border_index = 3U;
  dangling.xf_id = 4U;
  CellXf second_font;
  second_font.font_index = 1U;
  source.cell_xfs = {CellXf{}, dangling, second_font};
  CellStyleRecord normal;
  normal.name = "Normal";
  normal.builtin_id = 0U;
  normal.xf_id = 9U;
  source.cell_styles = {normal};

  auto back = read_styles_bin(SpanOf(write_styles_bin(source).value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const StylesTable& t = back.value();
  ASSERT_EQ(t.cell_xfs.size(), 3U);
  EXPECT_EQ(t.cell_xfs[1].font_index, 0U);
  EXPECT_EQ(t.cell_xfs[1].fill_index, 0U);
  EXPECT_EQ(t.cell_xfs[1].border_index, 0U);
  EXPECT_EQ(t.cell_xfs[1].xf_id, 0U);
  EXPECT_EQ(t.cell_xfs[2].font_index, 1U);
  ASSERT_EQ(t.cell_styles.size(), 1U);
  EXPECT_EQ(t.cell_styles[0].xf_id, 0U);
}

/// The six apply flags as "NFABPR" letters (number, font, alignment, border, fill, protection), '-' when clear.
std::string ApplyLetters(const CellXf& xf) {
  return std::string{xf.apply_number_format ? 'N' : '-', xf.apply_font ? 'F' : '-', xf.apply_alignment ? 'A' : '-',
                     xf.apply_border ? 'B' : '-',        xf.apply_fill ? 'P' : '-', xf.apply_protection ? 'R' : '-'};
}

// Included groups and BrtXF xfGrbitAtr (a set bit excludes) as Excel saves these named styles.
TEST(XlsbStylesFidelity, StyleXfGrbitAtrSetsTheExcludedGroups) {
  struct Row {
    const char* style;
    const char* included;
    std::uint16_t grbit;
  };
  const Row rows[] = {{"Normal", "NFABPR", 0x00}, {"Heading 1", "-F-B--", 0x35}, {"Good", "-F--P-", 0x2D},
                      {"Comma", "N-----", 0x3E},  {"Hyperlink", "-F----", 0x3D}, {"Custom", "NFA--R", 0x18}};
  StylesTable source;
  source.fonts.emplace_back();
  source.fills.emplace_back();
  source.borders.emplace_back();
  for (const Row& row : rows) {
    CellXf xf;
    xf.apply_number_format = row.included[0] != '-';
    xf.apply_font = row.included[1] != '-';
    xf.apply_alignment = row.included[2] != '-';
    xf.apply_border = row.included[3] != '-';
    xf.apply_fill = row.included[4] != '-';
    xf.apply_protection = row.included[5] != '-';
    source.cell_style_xfs.push_back(xf);
  }
  source.cell_xfs.emplace_back();

  const std::vector<std::uint8_t> bin = write_styles_bin(source).value();
  std::vector<std::uint16_t> grbits;
  for (const auto& payload : Payloads(bin, static_cast<std::uint16_t>(XlsbRecordType::BrtXF))) {
    ASSERT_GE(payload.size(), 16U);
    // A style xf names no parent.
    if (payload[0] == 0xFFU && payload[1] == 0xFFU) {
      grbits.push_back(static_cast<std::uint16_t>(payload[14] | (payload[15] << 8)));
    }
  }
  ASSERT_EQ(grbits.size(), std::size(rows));

  auto back = read_styles_bin(SpanOf(bin));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  ASSERT_EQ(back.value().cell_style_xfs.size(), std::size(rows));
  for (std::size_t i = 0; i < std::size(rows); ++i) {
    SCOPED_TRACE(rows[i].style);
    EXPECT_EQ(grbits[i], rows[i].grbit);
    EXPECT_EQ(ApplyLetters(back.value().cell_style_xfs[i]), rows[i].included);
  }
  ASSERT_EQ(back.value().cell_xfs.size(), 1U);
  EXPECT_EQ(ApplyLetters(back.value().cell_xfs[0]), "------");
}

/// The apply letters of the style xf the built-in `Title` style names; a save may reorder the style xfs.
std::string TitleStyleLetters(const StylesTable& styles) {
  for (const CellStyleRecord& style : styles.cell_styles) {
    if (style.builtin_id == 15U && style.xf_id < styles.cell_style_xfs.size()) {
      return ApplyLetters(styles.cell_style_xfs[style.xf_id]);
    }
  }
  return "missing";
}

// The Excel-saved twins hold `Title` at style xf 1, including its font alone.
TEST(XlsbStylesFidelity, ExcelStyleXfFlagsSurviveLoadAndResave) {
  const std::string stem = std::string(FORMULON_FIXTURES_DIR) + "/excel/extlink_cache_nodata_excel";
  for (const bool binary : {false, true}) {
    SCOPED_TRACE(binary ? "xlsb" : "xlsx");
    const std::vector<std::uint8_t> bytes = test::read_file_bytes(stem + (binary ? ".xlsb" : ".xlsx"));
    ASSERT_FALSE(bytes.empty());
    Workbook wb = Workbook::create_empty();
    if (binary) {
      auto loaded = read_xlsb(SpanOf(bytes));
      ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
      wb = std::move(loaded.value().workbook);
    } else {
      auto loaded = io::read_ooxml(SpanOf(bytes));
      ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
      wb = std::move(loaded.value().workbook);
    }
    ASSERT_GT(wb.styles().cell_style_xfs.size(), 1U);
    EXPECT_EQ(ApplyLetters(wb.styles().cell_style_xfs[0]), "NFABPR");
    EXPECT_EQ(ApplyLetters(wb.styles().cell_style_xfs[1]), "-F----");

    auto as_xlsx = write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsx)) << as_xlsx.error().message();
    auto from_xlsx = io::read_ooxml(SpanOf(as_xlsx.value()));
    ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
    EXPECT_EQ(TitleStyleLetters(from_xlsx.value().workbook.styles()), "-F----");

    auto as_xlsb = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsb)) << as_xlsb.error().message();
    auto from_xlsb = read_xlsb(SpanOf(as_xlsb.value()));
    ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
    EXPECT_EQ(TitleStyleLetters(from_xlsb.value().workbook.styles()), "-F----");
  }
}

// A package load in either format discards a custom table style named like a built-in one, as Excel does for xlsx;
// the reader of the styles part alone keeps it.
TEST(XlsbStylesFidelity, CustomTableStyleNamedLikeABuiltInIsDiscardedOnLoad) {
  Workbook wb = Workbook::create();
  StylesTable& styles = wb.mutable_styles();
  styles.dxfs.emplace_back();
  styles.table_styles.present = true;
  for (const char* name : {"TableStyleMedium2", "Corporate"}) {
    CustomTableStyle style;
    style.name = name;
    style.pivot = false;
    TableStyleElement element;
    element.type = "wholeTable";
    element.dxf_id = 0U;
    style.elements.push_back(element);
    styles.table_styles.styles.push_back(style);
  }
  const auto names = [](const StylesTable& loaded) {
    std::vector<std::string> out;
    for (const CustomTableStyle& style : loaded.table_styles.styles) {
      out.push_back(style.name);
    }
    return out;
  };
  const std::vector<std::string> kept = {"Corporate"};

  auto as_xlsb = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(as_xlsb)) << as_xlsb.error().message();
  auto from_xlsb = read_xlsb(SpanOf(as_xlsb.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  EXPECT_EQ(names(from_xlsb.value().workbook.styles()), kept);

  // The stored styles part an xlsb resave passes through holds only the kept style, and counts it.
  auto resaved = write_xlsb(from_xlsb.value().workbook);
  ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
  std::string resaved_styles;
  ASSERT_TRUE(test::extract_part(test::span_of(resaved.value()), "xl/styles.bin", &resaved_styles));
  const std::vector<std::uint8_t> resaved_bin(resaved_styles.begin(), resaved_styles.end());
  auto resaved_part = read_styles_bin(SpanOf(resaved_bin));
  ASSERT_TRUE(static_cast<bool>(resaved_part)) << resaved_part.error().message();
  EXPECT_EQ(names(resaved_part.value()), kept);
  std::size_t begin_styles = 0;
  for (const FramedRecord& rec : split_records(resaved_bin)) {
    if (rec.type == kBrtBeginTableStyles) {
      ++begin_styles;
      ByteSpan payload = rec.payload;
      EXPECT_EQ(read_u32(payload).value(), 1U);
    }
  }
  EXPECT_EQ(begin_styles, 1U);

  auto as_xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(as_xlsx)) << as_xlsx.error().message();
  auto from_xlsx = read_ooxml(SpanOf(as_xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  EXPECT_EQ(names(from_xlsx.value().workbook.styles()), kept);

  const std::vector<std::uint8_t> bin = write_styles_bin(styles).value();
  auto part = read_styles_bin(SpanOf(bin));
  ASSERT_TRUE(static_cast<bool>(part)) << part.error().message();
  EXPECT_EQ(names(part.value()), (std::vector<std::string>{"TableStyleMedium2", "Corporate"}));
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
