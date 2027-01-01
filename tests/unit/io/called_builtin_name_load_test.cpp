// A file whose formula calls a built-in's own bare name as a value, `(SUM)(1)`, which entry refuses: Mac Excel
// 16.118 shows it bare whether the file stores `(SUM)(` or the `(_xludf.SUM)(` it saves, keeps a stored cached
// value at open, and calculates it as #NAME?.

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "parser/formula_prefix.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

bool IsSumOrAbs(std::string_view name) {
  return name == "SUM" || name == "ABS";
}

TEST(SpellUdfCalleesAsBuiltin, AParenthesisedUdfCalleeOfABuiltInReadsBare) {
  struct Case {
    const char* stored;
    const char* read;
  };
  for (const Case& c : {Case{"(_xludf.SUM)(1)", "(SUM)(1)"}, Case{"1+((_xludf.SUM))(1)", "1+((SUM))(1)"},
                        Case{"(_XLUDF.ABS)(-1)", "(ABS)(-1)"}, Case{"((_xludf.SUM)(1))", "((SUM)(1))"}}) {
    EXPECT_EQ(parser::spell_udf_callees_as_builtin(c.stored, &IsSumOrAbs), c.read) << c.stored;
  }
}

TEST(SpellUdfCalleesAsBuiltin, EveryOtherSpellingIsCopied) {
  for (const char* stored : {"F(_xludf.SUM)(1)", "F((_xludf.SUM))(1)", "(_xludf.SUM(1))", "(_xludf.FOO)(1)",
                             "(_xludf.SUM)", "\"(_xludf.SUM)(1)\""}) {
    EXPECT_EQ(parser::spell_udf_callees_as_builtin(stored, &IsSumOrAbs), stored) << stored;
  }
}

// `cells` as row 1 of a one-sheet xlsx.
Workbook LoadRow(const std::string& cells) {
  const std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">" +
      cells + "</row></sheetData></worksheet>";
  const std::vector<std::uint8_t> bytes =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), sheet);
  auto loaded = io::read_ooxml(test::span_of(bytes));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

bool IsNameError(const Value& v) {
  return v.is_error() && v.as_error() == ErrorCode::Name;
}

TEST(CalledBuiltInNameLoad, ACachedCalleeShowsBareKeepsItsCacheAndCalculatesAsName) {
  Workbook wb = LoadRow(
      "<c r=\"A1\"><f>(_xludf.SUM)(1)</f><v>1</v></c>"
      "<c r=\"B1\"><f>(SUM)(1)</f><v>1</v></c>");
  ASSERT_EQ(wb.sheet_count(), 1U);
  for (std::uint32_t col = 0; col < 2U; ++col) {
    const Cell* cell = wb.sheet(0).cell_at(0U, col);
    ASSERT_NE(cell, nullptr) << col;
    EXPECT_EQ(cell->formula_text, "=@(SUM)(1)") << col;
    const Value at_open = wb.sheet(0).resolve_cell_value(0U, col);
    ASSERT_TRUE(at_open.is_number()) << col;
    EXPECT_EQ(at_open.as_number(), 1.0) << col;
  }
  auto recalc = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  for (std::uint32_t col = 0; col < 2U; ++col) {
    EXPECT_TRUE(IsNameError(wb.sheet(0).resolve_cell_value(0U, col))) << col;
  }
}

// Excel's own resaved form reads back as the built-in's bare name and saves unchanged, with no `ca`.
TEST(CalledBuiltInNameLoad, ExcelsResavedFormSavesUnchanged) {
  Workbook wb = LoadRow("<c r=\"A1\"><f>(_xludf.SUM)(1)</f><v>1</v></c>");
  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string sheet;
  const ::testing::AssertionResult got_sheet =
      test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &sheet);
  ASSERT_TRUE(static_cast<bool>(got_sheet)) << got_sheet.message();
  EXPECT_NE(sheet.find("<f>(_xludf.SUM)(1)</f>"), std::string::npos) << sheet;
}

TEST(CalledBuiltInNameLoad, AnUncachedCalleeIsName) {
  Workbook wb = LoadRow(
      "<c r=\"A1\"><f>(_xludf.SUM)(1)</f></c>"
      "<c r=\"B1\"><f>(SUM)(1)</f></c><c r=\"C1\"><f>1+((ABS))(-2)</f></c>");
  auto recalc = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  for (std::uint32_t col = 0; col < 3U; ++col) {
    EXPECT_TRUE(IsNameError(wb.sheet(0).resolve_cell_value(0U, col))) << col;
  }
}

// A callee bound by LET or a defined name, and a built-in passed as a value or returned by a call, still evaluate
// (stored in the prefixed form a file carries them in).
TEST(CalledBuiltInNameLoad, ABoundOrComputedCalleeStillEvaluates) {
  Workbook wb = LoadRow(
      "<c r=\"A1\"><f>_xlfn.LET(_xlpm.f,_xleta.ABS,(_xlpm.f)(-3))</f></c>"
      "<c r=\"B1\"><f>_xlfn.LET(_xlpm.ABS,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),(_xlpm.ABS)(1))</f></c>"
      "<c r=\"C1\"><f>CHOOSE(1,_xleta.ABS,_xleta.SUM)(-5)</f></c>"
      "<c r=\"D1\"><f>_xlfn.LET(_xlpm.f,_xleta.ABS,_xlpm.f(-4))</f></c>"
      "<c r=\"E1\"><f>(Fn)(1)</f></c>");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fn", "=LAMBDA(x,x+6)")));
  auto recalc = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  const double expected[] = {3.0, 2.0, 5.0, 4.0, 7.0};
  for (std::uint32_t col = 0; col < 5U; ++col) {
    const Value v = wb.sheet(0).resolve_cell_value(0U, col);
    EXPECT_TRUE(v.is_number() && v.as_number() == expected[col]) << col;
  }
}

}  // namespace
}  // namespace formulon
