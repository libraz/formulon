//
// Characters Excel narrows in a number-format code, per locale: the table as entry reads it, the same set read on
// open, and a loaded code read and saved under the profile the load assigns.

#include "io/num_fmt_narrow.h"

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/read_options.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "pugixml.hpp"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon::io {
namespace {

constexpr ExcelLocale kEveryLocale[] = {
    ExcelLocale::kJaJP, ExcelLocale::kEnUS, ExcelLocale::kDeDE, ExcelLocale::kFrFR, ExcelLocale::kZhCN,
    ExcelLocale::kKoKR, ExcelLocale::kThTH, ExcelLocale::kEsES, ExcelLocale::kEsMX, ExcelLocale::kPtBR,
    ExcelLocale::kRuRU, ExcelLocale::kZhTW, ExcelLocale::kItIT, ExcelLocale::kNlNL,
};

bool EastAsian(ExcelLocale locale) {
  return locale == ExcelLocale::kJaJP || locale == ExcelLocale::kZhCN || locale == ExcelLocale::kKoKR ||
         locale == ExcelLocale::kZhTW;
}

std::string Entry(std::string_view code, ExcelLocale locale) {
  return narrow_num_fmt_literals(code, locale, NumFmtReading::kEntry);
}

std::string Load(std::string_view code, ExcelLocale locale) {
  return narrow_num_fmt_literals(code, locale, NumFmtReading::kLoad);
}

TEST(NumFmtNarrow, EveryLocaleNarrowsTheCommonCharactersOnEntry) {
  for (const ExcelLocale locale : kEveryLocale) {
    EXPECT_EQ(Entry("0\xCD\xBE", locale), "0;");      // U+037E
    EXPECT_EQ(Entry("0\xE2\x80\xA4", locale), "0.");  // U+2024
    EXPECT_EQ(Entry("0\xE3\x80\x87", locale), "00");  // U+3007
    EXPECT_EQ(Entry("0＃，．０；？", locale), "0#,.0;?");
  }
}

TEST(NumFmtNarrow, EastAsianLocalesNarrowFullWidthFormsOnEntry) {
  for (const ExcelLocale locale : kEveryLocale) {
    const std::string code = "0（）＋－１２３４５６７８９：］ｔ\xE3\x80\x80％";
    EXPECT_EQ(Entry(code, locale), EastAsian(locale) ? "0()+-123456789\\:\\]t %" : code);
  }
}

TEST(NumFmtNarrow, JaJpNarrowsItsOwnPunctuationOnEntry) {
  EXPECT_EQ(Entry("0、。―", ExcelLocale::kJaJP), "0,.\xEF\xBD\xB0");
  EXPECT_EQ(Entry("0‘’", ExcelLocale::kJaJP), "0`'");
  EXPECT_EQ(Entry("0‘’", ExcelLocale::kZhTW), "0`'");
  EXPECT_EQ(Entry("0‘’", ExcelLocale::kThTH), "0‘'");
  for (const ExcelLocale locale : {ExcelLocale::kZhCN, ExcelLocale::kKoKR, ExcelLocale::kEnUS}) {
    EXPECT_EQ(Entry("0、。―‘’", locale), "0、。―‘’");
  }
}

TEST(NumFmtNarrow, EveryLocaleEntersTheOpeningCornerQuoteAsDoubleQuote) {
  for (const ExcelLocale locale : kEveryLocale) {
    EXPECT_EQ(Entry("0〝a〝", locale), "0\"a\"");
    EXPECT_EQ(Entry("0\"〝\"\\〝", locale), "0\"〝\"\\〝");
  }
}

// Each measured locale, opening a book that holds every narrowable character after a `0`.
TEST(NumFmtNarrow, OpenNarrowsWhatEntryNarrows) {
  const std::string code =
      "0\xCD\xBE\xE2\x80\x95‘’\xE2\x80\xA4\xE3\x80\x80、。\xE3\x80\x87＃％（）＋，－．０１２３４５６７８９：？］ｔ";
  const struct {
    ExcelLocale locale;
    std::string_view read;
  } cases[] = {
      {ExcelLocale::kJaJP, "0;\xEF\xBD\xB0`'. ,.0#%()+,-.0123456789\\:?\\]t"},
      {ExcelLocale::kZhCN, "0;\xE2\x80\x95‘’. 、。0#%()+,-.0123456789\\:?\\]t"},
      {ExcelLocale::kKoKR, "0;\xE2\x80\x95‘’. 、。0#%()+,-.0123456789\\:?\\]t"},
      {ExcelLocale::kZhTW, "0;\xE2\x80\x95`'. 、。0#%()+,-.0123456789\\:?\\]t"},
      {ExcelLocale::kThTH, "0;\xE2\x80\x95‘'.\xE3\x80\x80、。0#％（）＋,－.0１２３４５６７８９：?］ｔ"},
      {ExcelLocale::kEnUS, "0;\xE2\x80\x95‘’.\xE3\x80\x80、。0#％（）＋,－.0１２３４５６７８９：?］ｔ"},
      {ExcelLocale::kDeDE, "0;\xE2\x80\x95‘’.\xE3\x80\x80、。0#％（）＋,－.0１２３４５６７８９：?］ｔ"},
  };
  for (const auto& c : cases) {
    EXPECT_EQ(Load(code, c.locale), c.read) << static_cast<int>(c.locale);
    EXPECT_EQ(Entry(code, c.locale), c.read) << static_cast<int>(c.locale);
  }
}

TEST(NumFmtNarrow, EntryNarrowsEverySectionAndLoadKeepsDateSections) {
  const auto entry = [](std::string_view code, ExcelLocale locale) {
    return narrow_num_fmt_literals(code, locale, NumFmtReading::kEntry);
  };
  const auto load = [](std::string_view code) {
    return narrow_num_fmt_literals(code, ExcelLocale::kJaJP, NumFmtReading::kLoad);
  };
  EXPECT_EQ(entry("yyyy、m", ExcelLocale::kJaJP), "yyyy,m");
  EXPECT_EQ(entry("m―d", ExcelLocale::kJaJP), "mｰd");
  EXPECT_EQ(entry("h\xE3\x80\x80mm", ExcelLocale::kZhCN), "h mm");
  EXPECT_EQ(entry("yyyy，m", ExcelLocale::kZhCN), "yyyy,m");
  EXPECT_EQ(load("0、;0％;0。"), "0,;0%;0.");
  EXPECT_EQ(load("yyyy、m。d;0％"), "yyyy、m。d;0%");
  EXPECT_EQ(load("0％;h\xE3\x80\x80mm"), "0%;h\xE3\x80\x80mm");
  EXPECT_EQ(load("\"y\"0％"), "\"y\"0%");
}

TEST(NumFmtNarrow, QuotedBracketedAndEscapedCharactersStay) {
  for (const NumFmtReading reading : {NumFmtReading::kEntry, NumFmtReading::kLoad}) {
    const auto narrow = [reading](std::string_view code) {
      return narrow_num_fmt_literals(code, ExcelLocale::kJaJP, reading);
    };
    EXPECT_EQ(narrow("0\"％、\""), "0\"％、\"");
    EXPECT_EQ(narrow("[$％-411]0"), "[$％-411]0");
    EXPECT_EQ(narrow("0\\％_％*％"), "0\\％_％*％");
    EXPECT_EQ(narrow("0\"、\"、"), "0\"、\",");
    EXPECT_EQ(narrow("0\\"), "0\\");
  }
}

// A book whose one custom code is `code`, as a file holds it, with cell A1 on it.
std::vector<std::uint8_t> BookHolding(std::string_view code) {
  constexpr std::string_view kPlaceholder = "0.00000";
  Workbook wb = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEnUS});
  StylesTable& styles = wb.mutable_styles();
  styles.num_fmt_strings.emplace_back(kPlaceholder);
  styles.num_fmts.push_back(NumFmtRecord{164U, static_cast<std::uint32_t>(styles.num_fmt_strings.size() - 1U)});
  CellXf xf;
  xf.num_fmt_id = 164U;
  xf.apply_number_format = true;
  const std::uint32_t index = intern_cell_xf(styles, xf);
  EXPECT_TRUE(wb.set_cell_value(0, 0, 0, Value::number(1.0)).has_value());
  EXPECT_TRUE(wb.set_cell_xf_index(0, 0, 0, index).has_value());
  auto written = write_ooxml(wb);
  EXPECT_TRUE(written.has_value());
  if (!written) {
    return {};
  }
  std::string part;
  EXPECT_TRUE(test::extract_part(test::span_of(written.value()), "xl/styles.xml", &part));
  const std::size_t at = part.find(kPlaceholder);
  EXPECT_NE(at, std::string::npos);
  if (at != std::string::npos) {
    part.replace(at, kPlaceholder.size(), code);
  }
  return test::replace_part(test::span_of(written.value()), "xl/styles.xml", part);
}

Workbook Open(const std::vector<std::uint8_t>& package, ExcelLocale locale) {
  ReadOptions options;
  options.profile = ExcelProfile{ExcelHost::kMac365, locale};
  auto loaded = read_ooxml(test::span_of(package), options);
  EXPECT_TRUE(loaded.has_value()) << (loaded ? "" : loaded.error().message);
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

// The loaded custom code, or nullopt when the book holds none.
std::optional<std::string> LoadedCode(const Workbook& wb) {
  const StylesTable& styles = wb.styles();
  for (const NumFmtRecord& record : styles.num_fmts) {
    if (record.loaded && record.format_string_index < styles.num_fmt_strings.size()) {
      return styles.num_fmt_strings[record.format_string_index];
    }
  }
  return std::nullopt;
}

// The `formatCode` of each `<numFmt>` and the `numFmtId` of the last `<cellXfs>` entry of a saved package.
struct SavedFormats {
  std::vector<std::string> codes;
  std::uint32_t cell_id = 0;
};

SavedFormats SavedFormatsOf(const std::vector<std::uint8_t>& package) {
  SavedFormats out;
  std::string part;
  EXPECT_TRUE(test::extract_part(test::span_of(package), "xl/styles.xml", &part));
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_buffer(part.data(), part.size()));
  for (const pugi::xml_node fmt : doc.child("styleSheet").child("numFmts").children("numFmt")) {
    out.codes.emplace_back(fmt.attribute("formatCode").value());
  }
  for (const pugi::xml_node xf : doc.child("styleSheet").child("cellXfs").children("xf")) {
    out.cell_id = xf.attribute("numFmtId").as_uint();
  }
  return out;
}

struct OpenCase {
  ExcelLocale locale;
  std::string_view file_code;
  std::string_view model_code;
  std::string_view saved_code;  // empty: saved as built-in 9
};

TEST(NumFmtNarrow, OpenReadsAndSavesTheCodesAsExcelDoes) {
  const OpenCase cases[] = {
      {ExcelLocale::kJaJP, "0、", "0,", "0,"},
      {ExcelLocale::kJaJP, "0。", "0.", "0."},
      {ExcelLocale::kJaJP, "0―", "0\xEF\xBD\xB0", "0\\\xEF\xBD\xB0"},
      {ExcelLocale::kJaJP, "0％", "0%", ""},
      {ExcelLocale::kJaJP, "0\xE3\x80\x80", "0 ", "0\\ "},
      {ExcelLocale::kZhCN, "0％", "0%", ""},
      {ExcelLocale::kZhCN, "0\xE3\x80\x80", "0 ", "0\\ "},
      {ExcelLocale::kZhCN, "0、", "0、", "0\"、\""},
      {ExcelLocale::kEnUS, "0％", "0％", "0％"},
      {ExcelLocale::kDeDE, "0、", "0、", "0\\、"},
  };
  for (const OpenCase& c : cases) {
    SCOPED_TRACE(std::string(c.file_code) + " under locale " + std::to_string(static_cast<int>(c.locale)));
    const Workbook wb = Open(BookHolding(c.file_code), c.locale);
    EXPECT_EQ(LoadedCode(wb), std::optional<std::string>(c.model_code));
    auto xlsx = write_ooxml(wb);
    ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message;
    const SavedFormats saved = SavedFormatsOf(xlsx.value());
    if (c.saved_code.empty()) {
      EXPECT_TRUE(saved.codes.empty());
      EXPECT_EQ(saved.cell_id, 9U);
    } else {
      EXPECT_EQ(saved.codes, std::vector<std::string>{std::string(c.saved_code)});
    }
    auto binary = xlsb::write_xlsb(wb);
    ASSERT_TRUE(binary.has_value()) << binary.error().message;
    ReadOptions options;
    options.profile = ExcelProfile{ExcelHost::kMac365, c.locale};
    auto reread = xlsb::read_xlsb(test::span_of(binary.value()), options);
    ASSERT_TRUE(reread.has_value()) << reread.error().message;
    EXPECT_EQ(LoadedCode(reread.value().workbook),
              c.saved_code.empty() ? std::nullopt : std::optional<std::string>(c.saved_code));
  }
}

}  // namespace
}  // namespace formulon::io
