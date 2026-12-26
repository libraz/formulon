// A stored `<phoneticPr>` keeps the attributes it had on an xlsx save, from a
// shared string and from an inline string alike, while the values it reads as
// stay the schema defaults; a guide set in code, or one that went through
// xlsb, spells all three attributes out.

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "phonetic.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

constexpr std::string_view kNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
constexpr std::string_view kGuide = "<rPh sb=\"0\" eb=\"2\"><t>トウキョウ</t></rPh><phoneticPr fontId=\"1\"/>";
constexpr std::string_view kBareSaved = "</rPh><phoneticPr fontId=\"1\"/>";
constexpr std::string_view kFullSaved =
    "</rPh><phoneticPr fontId=\"1\" type=\"fullwidthKatakana\" alignment=\"left\"/>";

std::string SheetXml(std::string_view cell) {
  return std::string("<worksheet xmlns=\"")
      .append(kNs)
      .append("\"><sheetData><row r=\"1\">")
      .append(cell)
      .append("</row></sheetData></worksheet>");
}

// A1 holds 東京 read with a bare `<phoneticPr fontId="1"/>`, as a shared string or inline.
std::vector<std::uint8_t> BareGuideBook(bool shared) {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::text("x")).has_value());
  auto saved = wb.save();
  EXPECT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string sst = std::string("<sst xmlns=\"")
                              .append(kNs)
                              .append("\" count=\"1\" uniqueCount=\"1\"><si><t>東京</t>")
                              .append(kGuide)
                              .append("</si></sst>");
  const std::string cell =
      shared ? std::string("<c r=\"A1\" t=\"s\"><v>0</v></c>")
             : std::string("<c r=\"A1\" t=\"inlineStr\"><is><t>東京</t>").append(kGuide).append("</is></c>");
  return test::replace_parts(test::span_of(saved.value()),
                             {{"xl/sharedStrings.xml", sst}, {"xl/worksheets/sheet1.xml", SheetXml(cell)}});
}

// The shared-string and sheet parts of `pkg`, where a cell's guide can be written.
std::string GuideParts(const std::vector<std::uint8_t>& pkg) {
  std::string sst;
  std::string sheet;
  EXPECT_TRUE(test::extract_part(test::span_of(pkg), "xl/sharedStrings.xml", &sst));
  EXPECT_TRUE(test::extract_part(test::span_of(pkg), "xl/worksheets/sheet1.xml", &sheet));
  return sst + sheet;
}

void ExpectDefaultsOfBareGuide(const Workbook& wb, bool shared) {
  const Cell* a1 = wb.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(a1, nullptr) << shared;
  EXPECT_EQ(a1->phonetic_props.font_id, 1U) << shared;
  EXPECT_EQ(a1->phonetic_props.type, 1U) << shared;
  EXPECT_EQ(a1->phonetic_props.alignment, 1U) << shared;
}

TEST(PhoneticPrAttributes, BareElementSavesBareAndReadsTheDefaults) {
  for (const bool shared : {true, false}) {
    auto loaded = read_ooxml(test::span_of(BareGuideBook(shared)));
    ASSERT_TRUE(static_cast<bool>(loaded)) << shared << ": " << loaded.error().message;
    ExpectDefaultsOfBareGuide(loaded.value().workbook, shared);
    auto saved = loaded.value().workbook.save();
    ASSERT_TRUE(static_cast<bool>(saved)) << shared << ": " << saved.error().message;
    const std::string parts = GuideParts(saved.value());
    EXPECT_NE(parts.find(kBareSaved), std::string::npos) << shared << ": " << parts;
    EXPECT_EQ(parts.find("</rPh><phoneticPr fontId=\"1\" "), std::string::npos) << shared << ": " << parts;

    auto reloaded = read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(reloaded)) << shared << ": " << reloaded.error().message;
    ExpectDefaultsOfBareGuide(reloaded.value().workbook, shared);
  }
}

TEST(PhoneticPrAttributes, SettingTheGuideSpellsEveryAttribute) {
  auto loaded = read_ooxml(test::span_of(BareGuideBook(true)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook& wb = loaded.value().workbook;
  wb.sheet(0).set_cell_phonetic_props(0U, 0U, PhoneticProperties{1U, 1U, 1U});
  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string parts = GuideParts(saved.value());
  EXPECT_NE(parts.find(kFullSaved), std::string::npos) << parts;
}

// Two guides that differ only in spelling stay two shared-string entries, each reloading with its own spelling.
TEST(PhoneticPrAttributes, SharedStringsKeepEachSpellingApart) {
  auto loaded = read_ooxml(test::span_of(BareGuideBook(true)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook& wb = loaded.value().workbook;
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 0U, Value::text("東京")).has_value());
  wb.sheet(0).set_cell_phonetic_runs(1U, 0U, {PhoneticRun{0U, 2U, "トウキョウ"}});
  wb.sheet(0).set_cell_phonetic_props(1U, 0U, PhoneticProperties{1U, 1U, 1U});
  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  std::string sst;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/sharedStrings.xml", &sst));
  EXPECT_NE(sst.find(kBareSaved), std::string::npos) << sst;
  EXPECT_NE(sst.find(kFullSaved), std::string::npos) << sst;

  auto reloaded = read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
  auto resaved = reloaded.value().workbook.save();
  ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message;
  std::string again;
  ASSERT_TRUE(test::extract_part(test::span_of(resaved.value()), "xl/sharedStrings.xml", &again));
  EXPECT_NE(again.find(kBareSaved), std::string::npos) << again;
  EXPECT_NE(again.find(kFullSaved), std::string::npos) << again;
}

// xlsb stores the whole triple, so a bare guide that went through it comes back with every attribute.
TEST(PhoneticPrAttributes, BareElementThroughXlsbSpellsEveryAttribute) {
  auto loaded = read_ooxml(test::span_of(BareGuideBook(true)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  auto xlsb_bytes = xlsb::write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsb_bytes)) << xlsb_bytes.error().message;
  auto back = xlsb::read_xlsb(test::span_of(xlsb_bytes.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  ExpectDefaultsOfBareGuide(back.value().workbook, true);
  auto saved = back.value().workbook.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string parts = GuideParts(saved.value());
  EXPECT_NE(parts.find(kFullSaved), std::string::npos) << parts;
}

}  // namespace
}  // namespace io
}  // namespace formulon
