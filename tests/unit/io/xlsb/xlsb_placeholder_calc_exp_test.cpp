// fCalcExp (BrtName 0x10) on the `_xlfn.` / `_xlpm.` / `_xleta.` placeholders an `.xlsb` save declares. One read
// from an `.xlsb` keeps the bit it was read with. Any other is set when it first occurs, in load order, inside an
// argument of a user-function call (LAMBDA, LET, a LAMBDA call, a `_xlfn.` function, an add-in or a name call) and
// clear at the top level or under only built-ins; the SINGLE of an implied `@` carries the bit when its operand is a
// value a defined name would carry it for. Expected words are Mac Excel 16.118 saves.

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
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "workbook.h"
#include "writer_test_helpers.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::uint16_t kBrtName = 39;
// grbit (4), chKey (1), itab (4), then cch and the UTF-16 name.
constexpr std::size_t kNameCchAt = 9;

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

std::uint32_t U32At(const std::uint8_t* p) {
  return static_cast<std::uint32_t>(p[0]) | static_cast<std::uint32_t>(p[1]) << 8U |
         static_cast<std::uint32_t>(p[2]) << 16U | static_cast<std::uint32_t>(p[3]) << 24U;
}

/// The flag word of every placeholder `BrtName` in `package`, keyed by its
/// ASCII-uppercased name.
std::map<std::string, std::uint32_t> PlaceholderFlags(const std::vector<std::uint8_t>& package) {
  std::map<std::string, std::uint32_t> out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/workbook.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  if (!part) {
    return out;
  }
  for (const FramedRecord& rec : split_records(part.value())) {
    if (rec.type != kBrtName || rec.payload.size < kNameCchAt + 4U) {
      continue;
    }
    const std::uint32_t cch = U32At(rec.payload.data + kNameCchAt);
    if (rec.payload.size < kNameCchAt + 4U + 2U * static_cast<std::size_t>(cch)) {
      continue;
    }
    std::string name;
    for (std::uint32_t i = 0; i < cch; ++i) {
      const std::uint8_t* unit = rec.payload.data + kNameCchAt + 4U + 2U * i;
      const char c = unit[1] == 0U && unit[0] < 0x80U ? static_cast<char>(unit[0]) : '?';
      name.push_back(c >= 'a' && c <= 'z' ? static_cast<char>(c - 'a' + 'A') : c);
    }
    if (name.rfind("_XLFN.", 0) == 0 || name.rfind("_XLPM.", 0) == 0 || name.rfind("_XLETA.", 0) == 0) {
      out[name] = U32At(rec.payload.data);
    }
  }
  return out;
}

TEST(XlsbPlaceholderCalcExp, ASavedPlaceholderKeepsTheBitItWasReadWith) {
  // e_calc2 marks _xlfn._xlws.FILTER, LAMBDA and SEQUENCE and leaves the other future functions unmarked;
  // provenance_reshape leaves its LAMBDA parameter unmarked.
  for (const char* stem : {"e_calc2", "provenance_reshape"}) {
    SCOPED_TRACE(stem);
    const std::vector<std::uint8_t> source =
        ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/rich_errors_xlsb/" + stem + ".xlsb");
    auto loaded = read_xlsb(SpanOf(source));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto written = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
    const std::map<std::string, std::uint32_t> before = PlaceholderFlags(source);
    const std::map<std::string, std::uint32_t> after = PlaceholderFlags(written.value().bytes);
    std::size_t compared = 0;
    for (const auto& [name, flags] : before) {
      const auto it = after.find(name);
      if (it == after.end()) {
        continue;
      }
      ++compared;
      EXPECT_EQ(it->second, flags) << name;
    }
    EXPECT_GT(compared, 0U);
  }
}

std::vector<std::uint8_t> SaveXlsb(const Workbook& wb) {
  auto bytes = write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(bytes)) << (bytes ? "" : bytes.error().message());
  return bytes ? std::move(bytes.value()) : std::vector<std::uint8_t>{};
}

/// A one-sheet `.xlsx` whose A1 holds `stored` as a plain (non-array) formula with cached value 1.
std::vector<std::uint8_t> LegacyFormulaXlsx(const std::string& stored) {
  Workbook wb = Workbook::create();
  auto base = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(base));
  const std::string sheet =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">"
      "<c r=\"A1\"><f>" +
      stored + "</f><v>1</v></c></row></sheetData></worksheet>";
  return RepackWithEntries(base.value(),
                           {{"xl/worksheets/sheet1.xml", std::vector<std::uint8_t>(sheet.begin(), sheet.end())}});
}

std::map<std::string, std::uint32_t> XlsxThenXlsb(const std::string& stored) {
  const std::vector<std::uint8_t> xlsx = LegacyFormulaXlsx(stored);
  auto loaded = read_ooxml(SpanOf(xlsx));
  EXPECT_TRUE(static_cast<bool>(loaded)) << stored;
  if (!loaded) {
    return {};
  }
  return PlaceholderFlags(SaveXlsb(loaded.value().workbook));
}

TEST(XlsbPlaceholderCalcExp, XlsxLoadMarksPlaceholdersInsideUserCalls) {
  using Flags = std::map<std::string, std::uint32_t>;
  EXPECT_EQ(XlsxThenXlsb("_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(_xlfn.SEQUENCE(1))"), (Flags{{"_XLFN.LAMBDA", 0x0002000bU},
                                                                                     {"_XLFN.SEQUENCE", 0x0002001bU},
                                                                                     {"_XLFN.SINGLE", 0x0002001bU},
                                                                                     {"_XLPM.X", 0x00020019U}}));
  EXPECT_EQ(XlsxThenXlsb("_xlfn.SEQUENCE(1)"), (Flags{{"_XLFN.SEQUENCE", 0x0002000bU}, {"_XLFN.SINGLE", 0x0002001bU}}));
  EXPECT_EQ(XlsxThenXlsb("_xlfn.LET(_xlpm.q,1,_xlpm.q)"),
            (Flags{{"_XLFN.LET", 0x0002000bU}, {"_XLPM.Q", 0x00020019U}}));
  EXPECT_EQ(XlsxThenXlsb("_xlfn.UNIQUE(_xlfn.SEQUENCE(1))"),
            (Flags{{"_XLFN.SEQUENCE", 0x0002001bU}, {"_XLFN.SINGLE", 0x0002001bU}, {"_XLFN.UNIQUE", 0x0002000bU}}));
}

TEST(XlsbPlaceholderCalcExp, EnteredFormulasMarkByContext) {
  using Flags = std::map<std::string, std::uint32_t>;
  struct Case {
    const char* formula;
    Flags want;
  };
  const Case cases[] = {
      {"=SEQUENCE(1)", {{"_XLFN.SEQUENCE", 0x0002000bU}}},
      {"=LAMBDA(x,x)(SEQUENCE(1))",
       {{"_XLFN.LAMBDA", 0x0002000bU}, {"_XLFN.SEQUENCE", 0x0002001bU}, {"_XLPM.X", 0x00020019U}}},
      {"=UNIQUE(SEQUENCE(1))", {{"_XLFN.SEQUENCE", 0x0002001bU}, {"_XLFN.UNIQUE", 0x0002000bU}}},
      {"=SUM(SEQUENCE(1))", {{"_XLFN.SEQUENCE", 0x0002000bU}}},
      {"=MAP({1;2},ABS)", {{"_XLETA.ABS", 0x00020019U}, {"_XLFN.MAP", 0x0002000bU}}},
      {"=LET(q,1,q)", {{"_XLFN.LET", 0x0002000bU}, {"_XLPM.Q", 0x00020019U}}},
  };
  for (const Case& c : cases) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, c.formula))) << c.formula;
    EXPECT_EQ(PlaceholderFlags(SaveXlsb(wb)), c.want) << c.formula;
  }
}

TEST(XlsbPlaceholderCalcExp, TheFirstOccurrenceInSaveOrderDecides) {
  using Flags = std::map<std::string, std::uint32_t>;
  Workbook top_first = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(top_first.set_cell_formula(0, 0, 0, "=SEQUENCE(1)")));
  ASSERT_TRUE(static_cast<bool>(top_first.set_cell_formula(0, 1, 0, "=UNIQUE(SEQUENCE(1))")));
  EXPECT_EQ(PlaceholderFlags(SaveXlsb(top_first)),
            (Flags{{"_XLFN.SEQUENCE", 0x0002000bU}, {"_XLFN.UNIQUE", 0x0002000bU}}));

  Workbook nested_first = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(nested_first.set_cell_formula(0, 0, 0, "=UNIQUE(SEQUENCE(1))")));
  ASSERT_TRUE(static_cast<bool>(nested_first.set_cell_formula(0, 1, 0, "=SEQUENCE(1)")));
  EXPECT_EQ(PlaceholderFlags(SaveXlsb(nested_first)),
            (Flags{{"_XLFN.SEQUENCE", 0x0002001bU}, {"_XLFN.UNIQUE", 0x0002000bU}}));
}

TEST(XlsbPlaceholderCalcExp, AStoredBitOutranksALaterUse) {
  using Flags = std::map<std::string, std::uint32_t>;
  Workbook entered = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(entered.set_cell_formula(0, 0, 0, "=SEQUENCE(1)")));
  const std::vector<std::uint8_t> saved = SaveXlsb(entered);
  auto loaded = read_xlsb(SpanOf(saved));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook wb = std::move(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=UNIQUE(SEQUENCE(1))")));
  EXPECT_EQ(PlaceholderFlags(SaveXlsb(wb)), (Flags{{"_XLFN.SEQUENCE", 0x0002000bU}, {"_XLFN.UNIQUE", 0x0002000bU}}));
}

TEST(XlsbPlaceholderCalcExp, NameBodiesMarkByContext) {
  using Flags = std::map<std::string, std::uint32_t>;
  Workbook lambda_book = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(lambda_book.set_defined_name("nb", "=LAMBDA(x,SEQUENCE(x))")));
  ASSERT_TRUE(static_cast<bool>(lambda_book.set_cell_formula(0, 0, 0, "=nb(1)")));
  EXPECT_EQ(PlaceholderFlags(SaveXlsb(lambda_book)),
            (Flags{{"_XLFN.LAMBDA", 0x0002000bU}, {"_XLFN.SEQUENCE", 0x0002001bU}, {"_XLPM.X", 0x00020019U}}));

  Workbook value_book = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(value_book.set_defined_name("ns", "=SEQUENCE(1)")));
  ASSERT_TRUE(static_cast<bool>(value_book.set_cell_formula(0, 0, 0, "=SUM(ns)")));
  EXPECT_EQ(PlaceholderFlags(SaveXlsb(value_book)), (Flags{{"_XLFN.SEQUENCE", 0x0002000bU}}));
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
