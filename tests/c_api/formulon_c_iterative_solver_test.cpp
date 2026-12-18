// Iterative calculation through the C ABI, pinned to Mac Excel 16.118: with iteration on and a zero
// MaxIterations no pass runs, and nothing downstream of a cycle is calculated, at any depth.

#include <cstdint>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "support/roundtrip_symmetry.h"

namespace {

constexpr std::uint32_t kA = 0U;
constexpr std::uint32_t kC = 2U;
constexpr std::uint32_t kD = 3U;
constexpr std::uint32_t kE = 4U;

double NumberAt(fm_workbook_t* wb, std::uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0U, 0U, col, &v), FM_STATUS_OK);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER) << "column " << col;
  return v.kind == FM_VALUE_KIND_NUMBER ? v.u.number : -1.0;
}

int32_t KindAt(fm_workbook_t* wb, std::uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0U, 0U, col, &v), FM_STATUS_OK);
  return v.kind;
}

void LoadCyclePackage(const std::string& calc_pr, const std::string& cells, WorkbookGuard* out) {
  WorkbookGuard source;
  ASSERT_EQ(fm_workbook_create_default(&source.handle), FM_STATUS_OK);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK);
  const std::string workbook_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
      calc_pr + "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>";
  const std::string sheet_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">" +
      cells + "</row></sheetData></worksheet>";
  const std::vector<std::uint8_t> package =
      formulon::test::replace_parts(formulon::io::ByteSpan{saved.data, saved.len},
                                    {{"xl/workbook.xml", workbook_xml}, {"xl/worksheets/sheet1.xml", sheet_xml}});
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &out->handle), FM_STATUS_OK);
}

TEST(FormulonCApiIterativeSolver, ZeroCountLeavesAReaderOfTheHeldValueEmpty) {
  for (const char* calc_pr : {"<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\" iterate=\"1\" iterateCount=\"0\"/>",
                              "<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"0\"/>"}) {
    SCOPED_TRACE(calc_pr);
    WorkbookGuard wb;
    LoadCyclePackage(calc_pr,
                     "<c r=\"A1\"><f>A1+1</f><v>5</v></c><c r=\"C1\"><f>A1*2</f></c><c r=\"D1\"><f>1+1</f></c>", &wb);
    ASSERT_NE(wb.handle, nullptr);
    const char* const steps[] = {"open", "recalc", "full recalc"};
    for (int step = 0; step < 3; ++step) {
      SCOPED_TRACE(steps[step]);
      if (step == 1) {
        ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
      } else if (step == 2) {
        ASSERT_EQ(fm_workbook_recalc_full(wb.handle), FM_STATUS_OK);
      }
      EXPECT_EQ(NumberAt(wb.handle, kA), 5.0);
      EXPECT_EQ(KindAt(wb.handle, kC), FM_VALUE_KIND_BLANK);
      EXPECT_EQ(NumberAt(wb.handle, kD), 2.0);
    }
  }
}

// Follows from the closure rule rather than from a measured row.
TEST(FormulonCApiIterativeSolver, ZeroCountLeavesANewReaderOfAHeldReaderUncalculated) {
  WorkbookGuard wb;
  LoadCyclePackage("<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\" iterate=\"1\" iterateCount=\"0\"/>",
                   "<c r=\"A1\"><f>A1+1</f><v>5</v></c><c r=\"C1\"><f>A1*2</f></c>", &wb);
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, kE, "=C1+1"), FM_STATUS_OK);
  EXPECT_EQ(KindAt(wb.handle, kE), FM_VALUE_KIND_BLANK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_EQ(KindAt(wb.handle, kC), FM_VALUE_KIND_BLANK);
  EXPECT_EQ(KindAt(wb.handle, kE), FM_VALUE_KIND_BLANK);
}

TEST(FormulonCApiIterativeSolver, ZeroCountReadersCalculateOnceACountIsSet) {
  WorkbookGuard wb;
  LoadCyclePackage("<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\" iterate=\"1\" iterateCount=\"0\"/>",
                   "<c r=\"A1\"><f>A1+1</f><v>5</v></c><c r=\"C1\"><f>A1*2</f></c><c r=\"E1\"><f>C1+1</f></c>", &wb);
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_EQ(KindAt(wb.handle, kC), FM_VALUE_KIND_BLANK);
  EXPECT_EQ(KindAt(wb.handle, kE), FM_VALUE_KIND_BLANK);
  ASSERT_EQ(SetIterative(wb.handle, 1, 1, 0.001), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  const double a = NumberAt(wb.handle, kA);
  EXPECT_GT(a, 5.0);
  EXPECT_EQ(NumberAt(wb.handle, kC), a * 2.0);
  EXPECT_EQ(NumberAt(wb.handle, kE), a * 2.0 + 1.0);
}

}  // namespace
