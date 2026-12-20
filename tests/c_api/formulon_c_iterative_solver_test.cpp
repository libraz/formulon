// Iterative calculation through the C ABI, pinned to Mac Excel 16.118. Each calculation runs one solve over every
// cycle and everything downstream of one, starting from the held values and stopping at the first pass whose largest
// change is below MaxChange. With a zero MaxIterations no pass runs, and nothing downstream of a cycle is calculated.

#include <cstdint>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"

namespace {

constexpr std::uint32_t kA = 0U;
constexpr std::uint32_t kB = 1U;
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

// `excel_saved` adds the fileVersion and calc features an Excel save writes, so an automatic book keeps its cache.
void LoadCyclePackage(const std::string& calc_pr, const std::string& cells, WorkbookGuard* out,
                      bool excel_saved = false) {
  WorkbookGuard source;
  ASSERT_EQ(fm_workbook_create_default(&source.handle), FM_STATUS_OK);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK);
  const std::string workbook_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
      (excel_saved ? std::string(formulon::test::kExcelSavedFileVersionXml) +
                         "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" + calc_pr +
                         std::string(formulon::test::kExcelSavedCalcFeaturesXml)
                   : calc_pr + "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>") +
      "</workbook>";
  const std::string sheet_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">" +
      cells + "</row></sheetData></worksheet>";
  const std::vector<std::uint8_t> package =
      formulon::test::replace_parts(formulon::io::ByteSpan{saved.data, saved.len},
                                    {{"xl/workbook.xml", workbook_xml}, {"xl/worksheets/sheet1.xml", sheet_xml}});
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &out->handle), FM_STATUS_OK);
}

enum class Step { kRecalc, kFull };

void RunStep(fm_workbook_t* wb, Step step) {
  if (step == Step::kRecalc) {
    ASSERT_EQ(fm_workbook_recalc(wb), FM_STATUS_OK);
  } else {
    ASSERT_EQ(fm_workbook_recalc_full(wb), FM_STATUS_OK);
  }
}

constexpr Step kCalcCalcFull[] = {Step::kRecalc, Step::kRecalc, Step::kFull};

// An automatic entry solves from blank; each later calculation solves on from the held value, one pass when converged.
TEST(FormulonCApiIterativeSolver, AutomaticEntryThenEachCalculationSolvesFromTheHeldValue) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(SetIterative(wb.handle, 1, 100, 0.001), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, kA, "=A1/2+1"), FM_STATUS_OK);
  EXPECT_EQ(NumberAt(wb.handle, kA), 1.9990234375);
  const double expected[] = {1.99951171875, 1.999755859375, 1.9998779296875};
  for (int step = 0; step < 3; ++step) {
    SCOPED_TRACE(step);
    RunStep(wb.handle, kCalcCalcFull[step]);
    EXPECT_EQ(NumberAt(wb.handle, kA), expected[step]);
  }
}

struct HeldRow {
  const char* name;
  int max_iterations;
  const char* max_change;
  const char* cells;  // formulas with the values Excel showed after entering them in manual mode
  std::vector<std::uint32_t> observed;
  std::vector<std::vector<double>> expected;  // Calculate, Calculate, CalculateFull
};

std::vector<HeldRow> HeldRows() {
  return {
      {"halving",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c>",
       {kA},
       {{1.9990234375}, {1.99951171875}, {1.999755859375}}},
      {"smoothing",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1*0.9+1</f><v>1</v></c>",
       {kA},
       {{9.991404955442832}, {9.992264459898548}, {9.993038013908693}}},
      {"a small first change stops at once",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+0.0005</f><v>0.0005</v></c>",
       {kA},
       {{0.00075}, {0.000875}, {0.0009375}}},
      {"a change equal to MaxChange continues",
       100,
       "0.0009765625",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c>",
       {kA},
       {{1.99951171875}, {1.999755859375}, {1.9998779296875}}},
      {"MaxIterations caps each calculation",
       5,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c>",
       {kA},
       {{1.96875}, {1.9990234375}, {1.99951171875}}},
      {"two-cell cycle",
       100,
       "0.001",
       "<c r=\"A1\"><f>B1/2+1</f><v>1</v></c><c r=\"B1\"><f>A1</f><v>1</v></c>",
       {kA, kB},
       {{1.9990234375, 1.9990234375}, {1.99951171875, 1.99951171875}, {1.999755859375, 1.999755859375}}},
      {"a scaled reader joins the stop test",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"B1\"><f>A1*1000</f><v>0</v></c>",
       {kA, kB},
       {{1.9999990463256836, 1999.9990463256836},
        {1.9999995231628418, 1999.9995231628418},
        {1.999999761581421, 1999.999761581421}}},
      {"a volatile scaled reader joins the stop test",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"B1\"><f>A1*1000+0*RAND()</f><v>0</v></c>",
       {kA, kB},
       {{1.9999990463256836, 1999.9990463256836},
        {1.9999995231628418, 1999.9995231628418},
        {1.999999761581421, 1999.999761581421}}},
      {"a reader of a reader joins the stop test",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"B1\"><f>A1</f><v>0</v></c><c r=\"C1\"><f>B1*1000</f><v>0</v></c>",
       {kA, kB, kC},
       {{1.9999990463256836, 1.9999990463256836, 1999.9990463256836},
        {1.9999995231628418, 1.9999995231628418, 1999.9995231628418},
        {1.999999761581421, 1.999999761581421, 1999.999761581421}}},
      {"an unchanging reader does not delay",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"B1\"><f>A1*0</f><v>0</v></c>",
       {kA, kB},
       {{1.9990234375, 0.0}, {1.99951171875, 0.0}, {1.999755859375, 0.0}}},
      {"a volatile reading no cycle stays out",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"B1\"><f>RAND()</f><v>0.5</v></c>",
       {kA},
       {{1.9990234375}, {1.99951171875}, {1.999755859375}}},
      {"a cycle reading a cycle is solved with it",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"B1\"><f>A1+B1/2</f><v>0</v></c>",
       {kA, kB},
       {{1.99993896484375, 3.9989013671875},
        {1.999969482421875, 3.999420166015625},
        {1.9999847412109375, 3.99969482421875}}},
      {"an unrelated slow cycle holds the stop test",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"C1\"><f>C1*0.999+0.1</f><v>0.1</v></c>",
       {kA, kC},
       {{2.0, 9.61126450334045}, {2.0, 18.21698193508429}, {2.0, 26.00336748760581}}},
      {"unrelated fast cycles stop together",
       100,
       "0.001",
       "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c><c r=\"C1\"><f>C1/4+1</f><v>1</v></c>",
       {kA, kC},
       {{1.9990234375, 1.3333330154418945}, {1.99951171875, 1.3333332538604736}, {1.999755859375, 1.3333333134651184}}},
  };
}

// A manual book opens holding the values Excel showed after entering these formulas in manual mode. Calculate seeds
// every cycle and its dependents, which here is every formula but the RAND() cell, so it starts from the same values
// and the same cells needing calculation as after the entries.
TEST(FormulonCApiIterativeSolver, ManualCalculationSolvesEveryCycleAndItsReadersTogether) {
  for (const HeldRow& row : HeldRows()) {
    SCOPED_TRACE(row.name);
    WorkbookGuard wb;
    LoadCyclePackage(std::string("<calcPr calcId=\"191029\" calcMode=\"manual\" iterate=\"1\" iterateCount=\"") +
                         std::to_string(row.max_iterations) + "\" iterateDelta=\"" + row.max_change + "\"/>",
                     row.cells, &wb);
    ASSERT_NE(wb.handle, nullptr);
    for (std::size_t step = 0; step < 3U; ++step) {
      SCOPED_TRACE(step);
      RunStep(wb.handle, kCalcCalcFull[step]);
      for (std::size_t i = 0; i < row.observed.size(); ++i) {
        EXPECT_EQ(NumberAt(wb.handle, row.observed[i]), row.expected[step][i]) << "column " << row.observed[i];
      }
    }
  }
}

// Every spilled number of a reader joins the stop test: the 2000x element sets the count (21 passes from 1, against
// 20 for a single 1000x reader). The reader is entered into a manual book holding A1's entry value; its own held
// value only shapes the first pass, whose change is large either way.
TEST(FormulonCApiIterativeSolver, ArrayReaderJoinsElementByElement) {
  WorkbookGuard wb;
  LoadCyclePackage(
      "<calcPr calcId=\"191029\" calcMode=\"manual\" iterate=\"1\" iterateCount=\"100\" "
      "iterateDelta=\"0.001\"/>",
      "<c r=\"A1\"><f>A1/2+1</f><v>1</v></c>", &wb);
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, kB, "=SEQUENCE(2)*A1*1000"), FM_STATUS_OK);
  const double a1[] = {1.9999995231628418, 1.999999761581421, 1.9999998807907104};
  const double b2[] = {3999.9990463256836, 3999.999523162842, 3999.999761581421};
  for (std::size_t step = 0; step < 3U; ++step) {
    SCOPED_TRACE(step);
    RunStep(wb.handle, kCalcCalcFull[step]);
    EXPECT_EQ(NumberAt(wb.handle, kA), a1[step]);
    EXPECT_EQ(NumberAt(wb.handle, kB), a1[step] * 1000.0);
    fm_value_t v{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0U, 1U, kB, &v), FM_STATUS_OK);
    ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(v.u.number, b2[step]);
  }
}

struct FileRow {
  const char* name;
  const char* calc_pr;
  std::vector<double> expected;  // open, Calculate, Calculate, CalculateFull
};

// A book that fails the keep-cache test recalculates whole at open, solving the cycle from its cached value with the
// file's count and change; a manual book never calculates at open.
TEST(FormulonCApiIterativeSolver, OpenSolvesFromTheCachedValue) {
  const std::vector<FileRow> rows = {
      {"current calcId",
       "<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
       {1.9990234375, 1.99951171875, 1.999755859375, 1.9998779296875}},
      {"fullCalcOnLoad",
       "<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
       {1.9990234375, 1.99951171875, 1.999755859375, 1.9998779296875}},
      {"older calcId",
       "<calcPr calcId=\"124519\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
       {1.9990234375, 1.99951171875, 1.999755859375, 1.9998779296875}},
      {"file count 5",
       "<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"5\" iterateDelta=\"0.001\"/>",
       {1.9375, 1.998046875, 1.9990234375, 1.99951171875}},
      {"file change 0.1",
       "<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.1\"/>",
       {1.9375, 1.96875, 1.984375, 1.9921875}},
      {"manual file keeps the cache until Calculate",
       "<calcPr calcId=\"191029\" calcMode=\"manual\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
       {0.0, 1.9990234375, 1.99951171875, 1.999755859375}},
      {"manual file ignores fullCalcOnLoad",
       "<calcPr calcId=\"191029\" calcMode=\"manual\" fullCalcOnLoad=\"1\" iterate=\"1\" iterateCount=\"100\" "
       "iterateDelta=\"0.001\"/>",
       {0.0, 1.9990234375, 1.99951171875, 1.999755859375}},
  };
  for (const FileRow& row : rows) {
    SCOPED_TRACE(row.name);
    WorkbookGuard wb;
    LoadCyclePackage(row.calc_pr, "<c r=\"A1\"><f>A1/2+1</f><v>0</v></c>", &wb);
    ASSERT_NE(wb.handle, nullptr);
    EXPECT_EQ(NumberAt(wb.handle, kA), row.expected[0]) << "open";
    for (std::size_t step = 0; step < 3U; ++step) {
      SCOPED_TRACE(step);
      RunStep(wb.handle, kCalcCalcFull[step]);
      EXPECT_EQ(NumberAt(wb.handle, kA), row.expected[step + 1U]);
    }
  }
}

// The whole-book open recalculation takes the reader into the solve and a stale formula outside the cycle with it.
TEST(FormulonCApiIterativeSolver, OpenRecalculatesReadersAndStaleFormulasWithTheSolve) {
  WorkbookGuard wb;
  LoadCyclePackage("<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
                   "<c r=\"A1\"><f>A1/2+1</f><v>0</v></c><c r=\"B1\"><f>A1*2</f><v>7</v></c>"
                   "<c r=\"D1\"><f>1+1</f><v>5</v></c>",
                   &wb);
  ASSERT_NE(wb.handle, nullptr);
  const double a1[] = {1.99951171875, 1.999755859375, 1.9998779296875, 1.99993896484375};
  for (int step = 0; step < 4; ++step) {
    SCOPED_TRACE(step);
    if (step > 0) {
      RunStep(wb.handle, kCalcCalcFull[step - 1]);
    }
    EXPECT_EQ(NumberAt(wb.handle, kA), a1[step]);
    EXPECT_EQ(NumberAt(wb.handle, kB), a1[step] * 2.0);
    EXPECT_EQ(NumberAt(wb.handle, kD), 2.0);
  }
}

// A book Excel would trust keeps its cycle, readers included, through Calculate; CalculateFull solves from the cache.
TEST(FormulonCApiIterativeSolver, KeptCycleWaitsForAFullCalculation) {
  WorkbookGuard wb;
  LoadCyclePackage("<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
                   "<c r=\"A1\"><f>A1/2+1</f><v>0</v></c><c r=\"D1\"><f>1+1</f><v>5</v></c>", &wb,
                   /*excel_saved=*/true);
  ASSERT_NE(wb.handle, nullptr);
  for (int step = 0; step < 3; ++step) {
    SCOPED_TRACE(step);
    if (step > 0) {
      RunStep(wb.handle, Step::kRecalc);
    }
    EXPECT_EQ(NumberAt(wb.handle, kA), 0.0);
    EXPECT_EQ(NumberAt(wb.handle, kD), 5.0);
  }
  RunStep(wb.handle, Step::kFull);
  EXPECT_EQ(NumberAt(wb.handle, kA), 1.9990234375);
  EXPECT_EQ(NumberAt(wb.handle, kD), 2.0);
}

TEST(FormulonCApiIterativeSolver, KeptCycleReaderWaitsForAFullCalculation) {
  WorkbookGuard wb;
  LoadCyclePackage("<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"100\" iterateDelta=\"0.001\"/>",
                   "<c r=\"A1\"><f>A1/2+1</f><v>0</v></c><c r=\"B1\"><f>A1*2</f><v>7</v></c>", &wb,
                   /*excel_saved=*/true);
  ASSERT_NE(wb.handle, nullptr);
  for (int step = 0; step < 3; ++step) {
    SCOPED_TRACE(step);
    if (step > 0) {
      RunStep(wb.handle, Step::kRecalc);
    }
    EXPECT_EQ(NumberAt(wb.handle, kA), 0.0);
    EXPECT_EQ(NumberAt(wb.handle, kB), 7.0);
  }
  RunStep(wb.handle, Step::kFull);
  EXPECT_EQ(NumberAt(wb.handle, kA), 1.99951171875);
  EXPECT_EQ(NumberAt(wb.handle, kB), 3.9990234375);
}

// Follows from the keep-cache and count-0 rules together rather than from a measured row.
TEST(FormulonCApiIterativeSolver, KeptCycleWithZeroCountStaysHeld) {
  WorkbookGuard wb;
  LoadCyclePackage("<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"0\"/>",
                   "<c r=\"A1\"><f>A1/2+1</f><v>0</v></c><c r=\"B1\"><f>A1*2</f><v>7</v></c>", &wb,
                   /*excel_saved=*/true);
  ASSERT_NE(wb.handle, nullptr);
  for (int step = 0; step < 4; ++step) {
    SCOPED_TRACE(step);
    if (step > 0) {
      RunStep(wb.handle, kCalcCalcFull[step - 1]);
    }
    EXPECT_EQ(NumberAt(wb.handle, kA), 0.0);
    EXPECT_EQ(NumberAt(wb.handle, kB), 7.0);
  }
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

// A1 is a cycle cell held at 5; C1 reads it through INDIRECT or OFFSET, E1 reads C1, D1 reads nothing. Mac Excel
// calculates neither C1 nor E1: each keeps its cached value or stays blank, through open, recalc and full recalc.
TEST(FormulonCApiIterativeSolver, ZeroCountHoldsADynamicReaderOfACycleCellAndItsReaders) {
  struct Row {
    const char* name;
    const char* a1;
    const char* c1;
    const char* e1;
    double c_value;  // < 0: blank
    double e_value;  // < 0: blank
  };
  const char* const cycle = "<c r=\"A1\"><f>A1+1</f><v>5</v></c>";
  const Row rows[] = {
      {"indirect", cycle, "<c r=\"C1\"><f ca=\"1\">INDIRECT(\"A1\")*2</f></c>", "<c r=\"E1\"><f>C1+1</f></c>", -1.0,
       -1.0},
      {"offset", cycle, "<c r=\"C1\"><f ca=\"1\">OFFSET(A1,0,0)*2</f></c>", "<c r=\"E1\"><f>C1+1</f></c>", -1.0, -1.0},
      {"reader cached", cycle, "<c r=\"C1\"><f ca=\"1\">INDIRECT(\"A1\")*2</f><v>7</v></c>",
       "<c r=\"E1\"><f>C1+1</f></c>", 7.0, -1.0},
      {"both cached", cycle, "<c r=\"C1\"><f ca=\"1\">INDIRECT(\"A1\")*2</f><v>7</v></c>",
       "<c r=\"E1\"><f>C1+1</f><v>9</v></c>", 7.0, 9.0},
      {"no cycle", "<c r=\"A1\"><v>5</v></c>", "<c r=\"C1\"><f ca=\"1\">INDIRECT(\"A1\")*2</f></c>",
       "<c r=\"E1\"><f>C1+1</f></c>", 10.0, 11.0},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.name);
    WorkbookGuard wb;
    LoadCyclePackage("<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"0\"/>",
                     std::string(row.a1) + row.c1 + "<c r=\"D1\"><f>1+1</f></c>" + row.e1, &wb);
    ASSERT_NE(wb.handle, nullptr);
    for (int step = 0; step < 4; ++step) {
      SCOPED_TRACE(step);
      if (step > 0) {
        RunStep(wb.handle, kCalcCalcFull[step - 1]);
      }
      EXPECT_EQ(NumberAt(wb.handle, kA), 5.0);
      EXPECT_EQ(NumberAt(wb.handle, kD), 2.0);
      if (row.c_value < 0.0) {
        EXPECT_EQ(KindAt(wb.handle, kC), FM_VALUE_KIND_BLANK);
      } else {
        EXPECT_EQ(NumberAt(wb.handle, kC), row.c_value);
      }
      if (row.e_value < 0.0) {
        EXPECT_EQ(KindAt(wb.handle, kE), FM_VALUE_KIND_BLANK);
      } else {
        EXPECT_EQ(NumberAt(wb.handle, kE), row.e_value);
      }
    }
  }
}

}  // namespace
