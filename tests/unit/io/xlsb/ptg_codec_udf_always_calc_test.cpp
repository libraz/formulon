// The always-calculate flag (xlsx ca / aca, XLSB fAlwaysCalc and the BrtArrFmla flag) written for host-function calls.

#include <algorithm>
#include <array>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "ptg_codec_udf_call_test_helpers.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace ptg_codec_udf_call_test_support;

std::optional<bool> XlsxFormulaHasAca(const std::vector<std::uint8_t>& package, std::string_view cell_ref, int line) {
  return XlsxFormulaHasFlag(package, cell_ref, "aca", line);
}

std::optional<bool> XlsbArrayFormulaHasAlwaysCalc(const std::vector<std::uint8_t>& sheet_bin, CellKey anchor) {
  for (const FramedRecord& record : split_records(sheet_bin)) {
    if (record.type != static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla)) {
      continue;
    }
    ByteSpan payload = record.payload;
    auto row_first = read_u32(payload);
    auto row_last = read_u32(payload);
    auto col_first = read_u32(payload);
    auto col_last = read_u32(payload);
    auto flags = read_u8(payload);
    EXPECT_TRUE(row_first.has_value());
    EXPECT_TRUE(row_last.has_value());
    EXPECT_TRUE(col_first.has_value());
    EXPECT_TRUE(col_last.has_value());
    EXPECT_TRUE(flags.has_value());
    if (!row_first || !row_last || !col_first || !col_last || !flags) {
      return std::nullopt;
    }
    if (CellKey{row_first.value(), col_first.value()} == anchor) {
      EXPECT_GE(row_last.value(), row_first.value());
      EXPECT_GE(col_last.value(), col_first.value());
      return (flags.value() & 0x01U) != 0U;
    }
  }
  ADD_FAILURE() << "no BrtArrFmla at row " << anchor.first << ", col " << anchor.second;
  return std::nullopt;
}

bool HasPtgAttrSemi(const std::vector<std::uint8_t>& rgce) {
  constexpr std::array<std::uint8_t, 2> kAttrSemi = {0x19U, 0x01U};
  return std::search(rgce.begin(), rgce.end(), kAttrSemi.begin(), kAttrSemi.end()) != rgce.end();
}

TEST(PtgCodecUdfCall, AlwaysCalcCombinesRegisteredAndOtherCauses) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTALWAYS", true))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("VolatileName", "=NOW()")));

  const std::array<std::string_view, 19> formulas = {"=HOSTALWAYS(1)",
                                                     "=HOSTMANUAL(1)",
                                                     "=UNKNOWNUDF(1)",
                                                     "=SUM(1,2)",
                                                     "=HOSTMANUAL(1)+NOW()",
                                                     "=HOSTMANUAL(1)+HOSTALWAYS(1)",
                                                     "=NOW()",
                                                     "=HOSTMANUAL(1)+UNKNOWNUDF(1)",
                                                     "=HOSTMANUAL(1)+VolatileName",
                                                     "=HOSTMANUAL(1)+A1(1)",
                                                     "=HOSTMANUAL(1)+_xludf.HOSTALWAYS(1)",
                                                     "=HOSTMANUAL(1)+_xll.HOSTALWAYS(1)",
                                                     "=_xludf.HOSTMANUAL(1)",
                                                     "=_xll.HOSTMANUAL(1)",
                                                     "=LET(HostManual,LAMBDA(v,v),_xlfn.HostManual(1))",
                                                     "=Src.xlsx!HOSTALWAYS(1)",
                                                     "=Src.xlsx!HOSTMANUAL(1)",
                                                     "=Src.xlsx!UNKNOWNUDF(1)",
                                                     "=Src.xlsx!HOSTMANUAL(1)+NOW()"};
  const std::array<bool, 19> expected = {true, false, true,  false, true, true, true,  true, true, true,
                                         true, true,  false, false, true, true, false, true, true};
  for (std::uint32_t row = 0U; row < formulas.size(); ++row) {
    if (row >= 10U && row < 15U) {
      // Preserve storage prefixes so lexical and host lookup exercise them as written.
      wb.sheet(0U).set_cell_formula(row, 0U, std::string(formulas[row]));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, std::string(formulas[row])))) << formulas[row];
    }
  }

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  EXPECT_EQ(xlsx.value().diagnostics.downgraded_formula_count, 0U);
  for (std::uint32_t row = 0U; row < formulas.size(); ++row) {
    const std::string cell = "A" + std::to_string(row + 1U);
    const auto has_ca = XlsxFormulaHasCa(xlsx.value().bytes, cell, __LINE__);
    ASSERT_TRUE(has_ca.has_value()) << cell;
    EXPECT_EQ(*has_ca, expected[row]) << formulas[row];
  }

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(CheckNoFormulaDowngrades(xlsb, __LINE__));
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto cells = FormulaCells(sheet_bin, __LINE__);
  for (std::uint32_t row = 0U; row < formulas.size(); ++row) {
    const auto it = cells.find(CellKey{row, 0U});
    ASSERT_NE(it, cells.end()) << formulas[row];
    EXPECT_EQ((it->second.flags & kFormulaAlwaysCalc) != 0U, expected[row]) << formulas[row];
  }
  // A1, A2 and A5 are dynamic-array cells, whose tokens sit in BrtArrFmla; A7 is a legacy cell.
  const std::optional<FormulaWire> always = ArrayFormulaWire(sheet_bin, CellKey{0U, 0U});
  const std::optional<FormulaWire> manual = ArrayFormulaWire(sheet_bin, CellKey{1U, 0U});
  const std::optional<FormulaWire> manual_now = ArrayFormulaWire(sheet_bin, CellKey{4U, 0U});
  ASSERT_TRUE(always.has_value());
  ASSERT_TRUE(manual.has_value());
  ASSERT_TRUE(manual_now.has_value());
  EXPECT_TRUE(HasPtgAttrSemi(manual_now->rgce));
  EXPECT_TRUE(HasPtgAttrSemi(cells.at(CellKey{6U, 0U}).rgce));
  EXPECT_FALSE(HasPtgAttrSemi(always->rgce));
  EXPECT_FALSE(HasPtgAttrSemi(manual->rgce));
}

TEST(PtgCodecUdfCall, StaleRegisteredHostCellStaysUnmarkedUnderAutomaticCalculation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=HOSTMANUAL(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SUM(1,2)")));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  const auto host_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A1", __LINE__);
  const auto sum_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A2", __LINE__);
  ASSERT_TRUE(host_ca.has_value());
  ASSERT_TRUE(sum_ca.has_value());
  EXPECT_FALSE(*host_ca);
  EXPECT_TRUE(*sum_ca);

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  const auto formulas = FormulaCells(ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin"), __LINE__);
  ASSERT_NE(formulas.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(formulas.count(CellKey{1U, 0U}), 0U);
  EXPECT_EQ(formulas.at(CellKey{0U, 0U}).flags & kFormulaAlwaysCalc, 0U);
  EXPECT_EQ(formulas.at(CellKey{1U, 0U}).flags & kFormulaAlwaysCalc, kFormulaAlwaysCalc);
}

TEST(PtgCodecUdfCall, BlockedDynamicArrayKeepsAlwaysCalcWithRegisteredManualHost) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=HOSTMANUAL(1)")));
  wb.sheet(0U).set_cell_dynamic_array(0U, 0U, true);
  ASSERT_TRUE(static_cast<bool>(wb.restore_blocked_spill(0U, 0U, 0U, 2U, 1U, SpillCause::kOccupied)));
  ASSERT_TRUE(wb.sheet(0U).blocked_spill_footprint_at(0U, 0U).has_value());

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  const auto xlsx_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A1", __LINE__);
  ASSERT_TRUE(xlsx_ca.has_value());
  EXPECT_TRUE(*xlsx_ca);
  const auto xlsx_aca = XlsxFormulaHasAca(xlsx.value().bytes, "A1", __LINE__);
  ASSERT_TRUE(xlsx_aca.has_value());
  EXPECT_TRUE(*xlsx_aca);

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(CheckNoFormulaDowngrades(xlsb, __LINE__));
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto array_flag = XlsbArrayFormulaHasAlwaysCalc(sheet_bin, CellKey{0U, 0U});
  ASSERT_TRUE(array_flag.has_value());
  EXPECT_TRUE(*array_flag);
  const auto cells = FormulaCells(sheet_bin, __LINE__);
  const auto cell = cells.find(CellKey{0U, 0U});
  ASSERT_NE(cell, cells.end());
  EXPECT_EQ(cell->second.flags & kFormulaAlwaysCalc, kFormulaAlwaysCalc);
}

TEST(PtgCodecUdfCall, DynamicArrayAlwaysCalcMatchesBetweenContainers) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTALWAYS", true))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=HOSTALWAYS(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=HOSTMANUAL(1)")));
  wb.sheet(0U).set_cell_dynamic_array(0U, 0U, true);
  wb.sheet(0U).set_cell_dynamic_array(1U, 0U, true);
  wb.sheet(0U).set_cell_cached_value(0U, 0U, Value::number(1.0));
  wb.sheet(0U).set_cell_cached_value(1U, 0U, Value::number(1.0));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  for (const auto& [cell_ref, expected] : {std::pair{"A1", true}, std::pair{"A2", false}}) {
    const auto has_aca = XlsxFormulaHasAca(xlsx.value().bytes, cell_ref, __LINE__);
    ASSERT_TRUE(has_aca.has_value()) << cell_ref;
    EXPECT_EQ(*has_aca, expected) << cell_ref;
  }

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(CheckNoFormulaDowngrades(xlsb, __LINE__));
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto cells = FormulaCells(sheet_bin, __LINE__);
  ASSERT_NE(cells.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{1U, 0U}), 0U);
  for (const auto& [anchor, expected] : {std::pair{CellKey{0U, 0U}, true}, std::pair{CellKey{1U, 0U}, false}}) {
    const auto has_always = XlsbArrayFormulaHasAlwaysCalc(sheet_bin, anchor);
    ASSERT_TRUE(has_always.has_value()) << anchor.first;
    EXPECT_EQ(*has_always, expected) << anchor.first;
  }
  EXPECT_EQ(cells.at(CellKey{0U, 0U}).flags & kFormulaAlwaysCalc, kFormulaAlwaysCalc);
  EXPECT_EQ(cells.at(CellKey{1U, 0U}).flags & kFormulaAlwaysCalc, 0U);
}

TEST(PtgCodecUdfCall, RegisteredHostInDefinedNameBodySetsAlwaysCalcAndSuppressesManualStaleMark) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTALWAYS", true))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("AlwaysName", "=HOSTALWAYS(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("ManualName", "=HOSTMANUAL(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=AlwaysName")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=ManualName")));
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(wb.saves_stale_formulas());

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  const auto always_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A1", __LINE__);
  const auto manual_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A2", __LINE__);
  ASSERT_TRUE(always_ca.has_value());
  ASSERT_TRUE(manual_ca.has_value());
  EXPECT_TRUE(*always_ca);
  EXPECT_FALSE(*manual_ca);

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  const auto cells = FormulaCells(ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin"), __LINE__);
  ASSERT_NE(cells.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{1U, 0U}), 0U);
  EXPECT_EQ(cells.at(CellKey{0U, 0U}).flags & kFormulaAlwaysCalc, kFormulaAlwaysCalc);
  EXPECT_EQ(cells.at(CellKey{1U, 0U}).flags & kFormulaAlwaysCalc, 0U);
}

TEST(PtgCodecUdfCall, RegisteredManualFunctionOverridesLoadedAlwaysCalcMark) {
  for (const std::string_view extension : {std::string_view(".xlsx"), std::string_view(".xlsb")}) {
    SCOPED_TRACE(extension);
    Workbook wb = LoadFixture(extension);
    ASSERT_EQ(wb.sheet_count(), 1U);
    const Cell* original = wb.sheet(0U).cell_at(1U, 5U);  // F2 is saved with ca / fAlwaysCalc.
    ASSERT_NE(original, nullptr);
    ASSERT_EQ(original->formula_text, "=@MYUDF(1)");
    ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("MYUDF", false))));

    if (extension == ".xlsx") {
      auto saved = io::write_ooxml_with_result(wb);
      ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
      const auto has_ca = XlsxFormulaHasCa(saved.value().bytes, "F2", __LINE__);
      ASSERT_TRUE(has_ca.has_value());
      EXPECT_FALSE(*has_ca);
    } else {
      auto saved = WriteWithoutFormulaDowngradeLog(wb);
      ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
      const auto cells = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"), __LINE__);
      ASSERT_NE(cells.count(CellKey{1U, 5U}), 0U);
      EXPECT_EQ(cells.at(CellKey{1U, 5U}).flags & kFormulaAlwaysCalc, 0U);
    }
  }
}
}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
