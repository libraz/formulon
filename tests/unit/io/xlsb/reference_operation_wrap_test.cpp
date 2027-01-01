//
// The memory token Mac Excel 365 stores in front of a reference list or intersection, in cells and in names: the
// token streams are those of one saved book, the unused field of PtgMemArea as zero.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "defined_name.h"
#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

namespace formulon::io::xlsb {
namespace {

namespace tc = test;

std::vector<std::uint8_t> FromHex(std::string_view hex) {
  std::vector<std::uint8_t> out;
  for (std::size_t i = 0; i + 1U < hex.size(); i += 2U) {
    out.push_back(static_cast<std::uint8_t>(std::stoul(std::string(hex.substr(i, 2U)), nullptr, 16)));
  }
  return out;
}

/// Whether `part` of `package` stores a formula of exactly `rgce`, its length in front, with `rgcb` behind it.
bool Stores(const tc::Bytes& package, const char* part, std::string_view rgce, std::string_view rgcb = "") {
  const std::vector<std::uint8_t> tokens = FromHex(rgce);
  const std::vector<std::uint8_t> extra = FromHex(rgcb);
  std::vector<std::uint8_t> wanted;
  for (const std::vector<std::uint8_t>* block : {&tokens, &extra}) {
    const std::size_t size = block->size();
    wanted.insert(wanted.end(),
                  {static_cast<std::uint8_t>(size & 0xFFU), static_cast<std::uint8_t>(size >> 8U), 0U, 0U});
    wanted.insert(wanted.end(), block->begin(), block->end());
  }
  const auto bytes = tc::ReadPart(package, part);
  return bytes && std::search(bytes->begin(), bytes->end(), wanted.begin(), wanted.end()) != bytes->end();
}

/// Sheet1 and Other, with the names `lst` and `nm`.
Workbook Book() {
  Workbook wb = Workbook::create();
  (void)wb.add_sheet("Other");
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "=Sheet1!$A$1:$A$3")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("lst", "=SUM((Sheet1!$A$1,INDEX(Sheet1!$A$1:$A$3,2)))")));
  return wb;
}

struct Row {
  const char* formula;
  const char* rgce;
  const char* rgcb = "";
};

constexpr Row kRows[] = {
    {"=(A1,INDEX(A1:A3,2))", "491c00240000000000c025000000000200000000c000c01e020022021d001015"},
    {"=A1:A3 INDEX(A1:A3,2)", "49220025000000000200000000c000c025000000000200000000c000c01e020022021d000f"},
    {"=SUM((Other!A1,INDEX(A1:A3,2)))", "291e003a01000000000000c025000000000200000000c000c01e020022021d00101519100000"},
    {"=SUM((nm,INDEX(A1:A3,2)))", "291a00230200000025000000000200000000c000c01e020022021d00101519100000"},
    {"=SUM((A:A,INDEX(A1:A3,2)))",
     "2922002500000000ffff0f000040004025000000000200000000c000c01e020022021d00101519100000"},
    {"=SUM(Other!A1:A3 INDEX(Other!A1:A3,2))",
     "2926003b0100000000000200000000c000c03b0100000000000200000000c000c01e020022021d000f19100000"},
    {"=SUM(nm INDEX(A1:A3,2))", "291a00230200000025000000000200000000c000c01e020022021d000f19100000"},
    {"=SUM(A:A INDEX(A1:A3,2))", "2922002500000000ffff0f000040004025000000000200000000c000c01e020022021d000f19100000"},
    {"=SUM((A1,INDEX(A1:A3,2)))", "291c00240000000000c025000000000200000000c000c01e020022021d00101519100000"},
    {"=SUM((A1,A2))", "26000000000f00240000000000c0240100000000c0101519100000",
     "020000000000000000000000000000000000000001000000010000000000000000000000"},
    {"=SUM((Other!A1,Other!A2))", "2913003a01000000000000c03a01000100000000c0101519100000"},
    {"=SUM((nm,A1))", "290d002302000000240000000000c0101519100000"},
    {"=SUM((A:A,C:C))", "26000000001b002500000000ffff0f00004000402500000000ffff0f0002400240101519100000",
     "0200000000000000ffff0f00000000000000000000000000ffff0f000200000002000000"},
    {"=SUM(Other!A1:A3 Other!A2:A3)", "291f003b0100000000000200000000c000c03b0100010000000200000000c000c00f19100000"},
    {"=SUM(nm A2:A3)", "291300230200000025010000000200000000c000c00f19100000"},
    {"=SUM(A:A A1:C1)", "26000000001b002500000000ffff0f000040004025000000000000000000c002c00f19100000",
     "0100000000000000000000000000000000000000"},
};

TEST(XlsbReferenceOperationWrap, CellsAndNamesStoreExcelsTokens) {
  Workbook wb = Book();
  std::uint32_t row = 4U;
  for (const Row& r : kRows) {
    wb.sheet(0).set_cell_formula(row++, 4U, r.formula);
  }
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  for (const Row& r : kRows) {
    EXPECT_TRUE(Stores(saved.value(), "xl/worksheets/sheet1.bin", r.rgce, r.rgcb)) << r.formula;
  }
  EXPECT_TRUE(Stores(saved.value(), "xl/workbook.bin",
                     "2920003a00000000000000003b00000000000002000000000000001e020022021d00101519100000"));
  auto loaded = read_xlsb(ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  row = 4U;
  for (const Row& r : kRows) {
    const Cell* cell = loaded.value().workbook.sheet(0).cell_at(row++, 4U);
    ASSERT_NE(cell, nullptr) << r.formula;
    EXPECT_EQ(cell->formula_text, r.formula);
  }
}

// Several columns in one operand are one rectangle, as one column is.
TEST(XlsbReferenceOperationWrap, SeveralWholeColumnsAreOneArea) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_formula(0U, 9U, "=SUM((A:B,D:E))");
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  EXPECT_TRUE(Stores(saved.value(), "xl/worksheets/sheet1.bin",
                     "26000000001b002500000000ffff0f00004001402500000000ffff0f0003400440101519100000",
                     "0200000000000000ffff0f00000000000100000000000000ffff0f000300000004000000"));
}

// A name body keeps its whitespace in the tokens and in the text read back.
TEST(XlsbReferenceOperationWrap, ANameBodyKeepsItsSpaces) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("spc", "=1+ SUM(1,2)")));
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  EXPECT_TRUE(Stores(saved.value(), "xl/workbook.bin", "1e01001e01001e0200194000016202040003"));
  auto loaded = read_xlsb(ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  std::string text;
  for (const DefinedName& name : loaded.value().workbook.defined_names()) {
    if (name.name == "spc") {
      text = name.formula;
    }
  }
  EXPECT_NE(text.find("1+ SUM(1,2)"), std::string::npos) << text;
}

}  // namespace
}  // namespace formulon::io::xlsb
