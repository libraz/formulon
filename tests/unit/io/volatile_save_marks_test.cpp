//
// The volatile half of the saved recalculate mark (`ca="1"`, fAlwaysCalc), as Mac Excel 16.118 saves it: a formula
// carries it when it is volatile or its evaluation reads the value of a cell in the volatile chain. Reference-returning
// functions count the cells they resolve to rather than their argument ranges, INDEX with an array index counts none,
// and ROWS / COLUMNS read no value. The Excel-saved books live in `tests/fixtures/excel/volatile_save_marks/`:
// carule (B4 = NOW() read through ranges, names, TAKE / DROP / XLOOKUP / FILTER / CHOOSE / OFFSET) and caread_v
// (B4 and H4 = NOW() read through INDEX array indices, nested aggregators and LET). The cycle half is caread_c: with
// iteration on, a formula reading a member of the J3:J4 cycle carries the mark by the same resolved-read rule.

#include <cstdint>
#include <map>
#include <string>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/sheet_record_flags.h"
#include "io/xlsb/writer.h"
#include "pugixml.hpp"
#include "utils/a1_ref.h"
#include "workbook.h"
#include "xlsb/ptg_codec_udf_call_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

namespace udf_wire = io::xlsb::ptg_codec_udf_call_test_support;

// The `ca` / `aca` pair of every formula cell on the first sheet, by A1 address.
using Marks = std::map<std::string, std::pair<bool, bool>>;

constexpr const char* kBooks[] = {"carule", "caread_v", "caread_c"};

std::vector<std::uint8_t> ReadFixture(const std::string& name) {
  const std::vector<std::uint8_t> bytes =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/volatile_save_marks/" + name);
  EXPECT_FALSE(bytes.empty()) << name;
  return bytes;
}

Workbook Load(const std::vector<std::uint8_t>& bytes, bool xlsb) {
  const io::ByteSpan span{bytes.data(), bytes.size()};
  if (xlsb) {
    auto loaded = io::xlsb::read_xlsb(span);
    EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
    return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
  }
  auto loaded = io::read_ooxml(span);
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

std::vector<std::uint8_t> Save(const Workbook& wb, bool xlsb) {
  if (xlsb) {
    auto saved = io::xlsb::write_xlsb(wb);
    EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
    return saved ? std::move(saved.value()) : std::vector<std::uint8_t>{};
  }
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? std::move(saved.value()) : std::vector<std::uint8_t>{};
}

Marks XlsxMarks(const std::vector<std::uint8_t>& package) {
  const std::vector<std::uint8_t> part = udf_wire::ReadPart(package, "xl/worksheets/sheet1.xml");
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_buffer(part.data(), part.size()));
  Marks out;
  for (pugi::xml_node row : doc.document_element().child("sheetData").children("row")) {
    for (pugi::xml_node cell : row.children("c")) {
      const pugi::xml_node formula = cell.child("f");
      if (formula) {
        out[cell.attribute("r").as_string()] = {std::string(formula.attribute("ca").as_string()) == "1",
                                                std::string(formula.attribute("aca").as_string()) == "1"};
      }
    }
  }
  return out;
}

// fAlwaysCalc only: the array half lives on BrtArrFmla, which this suite leaves to the xlsx side.
Marks XlsbMarks(const std::vector<std::uint8_t>& package) {
  Marks out;
  for (const auto& [key, wire] :
       udf_wire::FormulaCells(udf_wire::ReadPart(package, "xl/worksheets/sheet1.bin"), __LINE__)) {
    out[a1::encode_a1(key.first, key.second)] = {(wire.flags & io::xlsb::kFmlaAlwaysCalc) != 0U, false};
  }
  return out;
}

Marks MarksOf(const std::vector<std::uint8_t>& package, bool xlsb) {
  return xlsb ? XlsbMarks(package) : XlsxMarks(package);
}

// A book whose cached values are kept at open (calcId 191029), saved without a calculation, keeps the marks it was
// loaded with, as Excel does: castrip_v is Excel's save of such a book whose non-volatile readers were stored without
// `ca`, and they stay unmarked.
TEST(VolatileSaveMarks, LoadThenSaveKeepsLoadedMarks) {
  for (const bool xlsb : {false, true}) {
    SCOPED_TRACE(xlsb ? "castrip_v.xlsb" : "castrip_v.xlsx");
    const std::vector<std::uint8_t> excel = ReadFixture(xlsb ? "castrip_v.xlsb" : "castrip_v.xlsx");
    const Workbook wb = Load(excel, xlsb);
    EXPECT_EQ(MarksOf(Save(wb, xlsb), xlsb), MarksOf(excel, xlsb));
  }
}

// Every formula evaluated again: the marks follow what each evaluation read and match Excel's.
TEST(VolatileSaveMarks, RecalculatedBookSavesExcelsMarks) {
  for (const char* book : kBooks) {
    for (const bool xlsb : {false, true}) {
      SCOPED_TRACE(std::string(book) + (xlsb ? ".xlsb" : ".xlsx"));
      const std::vector<std::uint8_t> excel = ReadFixture(std::string(book) + (xlsb ? ".xlsb" : ".xlsx"));
      Workbook wb = Load(excel, xlsb);
      wb.mark_all_formulas_dirty();
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      EXPECT_EQ(MarksOf(Save(wb, xlsb), xlsb), MarksOf(excel, xlsb));
    }
  }
}

}  // namespace
}  // namespace formulon
