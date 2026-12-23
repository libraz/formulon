//
// C ABI tests for the calculated-column fill a formula entered into a table's
// data cell triggers through `fm_sheet_set_formula`: when it fills, rewrites a
// marked column or leaves the entry alone, the shape of the filled cells, the
// number format they take, and their evaluation in manual calculation.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cell.h"
#include "formulon_c_out_index.h"
#include "formulon_c_pivot_test_helpers.h"
#include "formulon_c_record_arg.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "styles.h"
#include "table.h"
#include "value.h"
#include "workbook.h"

namespace {

/// Sheet1 with table Tbl over A1:C5 (a, b, c; a = 1..4, b = 5..8, c blank) when `header`, else over A1:C4 holding
/// the same data rows from row 1. With `totals` the table takes a totals row below the data rows.
void BuildTable(WorkbookGuard& wb, bool header = true, bool totals = false) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* columns[] = {"a", "b", "c"};
  const std::uint32_t first = header ? 1U : 0U;
  if (header) {
    for (std::uint32_t c = 0; c < 3U; ++c) {
      ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, columns[c]), 0);
    }
  }
  for (std::uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, first + i, 0, static_cast<double>(i + 1U)), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, first + i, 1, static_cast<double>(i + 5U)), 0);
  }
  const fm_cell_rect_t rect{0, 0, first + 3U + (totals ? 1U : 0U), 2};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, &rect, "Tbl", columns, 3, "", header ? 1 : 0, totals ? 1 : 0, &index), 0)
      << fm_get_last_error_message();
}

const formulon::Cell* CellAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  return wb.handle->workbook().sheet(0).cell_at(row, col);
}

std::string FormulaAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Cell* cell = CellAt(wb, row, col);
  return cell != nullptr ? cell->formula_text : "";
}

/// Column c's formulas over rows `first`..`last`, joined with `|`.
std::string ColumnC(const WorkbookGuard& wb, std::uint32_t first = 1U, std::uint32_t last = 4U) {
  std::string out;
  for (std::uint32_t row = first; row <= last; ++row) {
    out += (row == first ? "" : "|") + FormulaAt(wb, row, 2);
  }
  return out;
}

std::string Mark(const WorkbookGuard& wb) {
  return wb.handle->workbook().tables()[0].columns[2].calculated_column_formula;
}

double NumberAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  fm_value_t value{};
  EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, row, col, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  return value.u.number;
}

std::uint16_t NumFmtAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Workbook& book = wb.handle->workbook();
  const formulon::Cell* cell = CellAt(wb, row, col);
  const std::uint32_t xf = cell != nullptr ? cell->xf_index : 0U;
  return xf < book.styles().cell_xfs.size() ? book.styles().cell_xfs[xf].num_fmt_id : 0U;
}

std::vector<formulon::SharedFormulaGroup> Groups(const WorkbookGuard& wb) {
  return wb.handle->workbook().sheet(0).shared_formula_groups();
}

TEST(FormulonCApiTableEntryFill, AFormulaInAnEmptyColumnFillsEveryDataRowFromAnyRow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 3, 2, "=A4*10"), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
  EXPECT_EQ(Mark(wb), "A2*10");
  ASSERT_EQ(Groups(wb).size(), 1U);
  EXPECT_EQ(Groups(wb)[0].ref, (formulon::MergeRange{1, 2, 4, 2}));
  EXPECT_EQ(NumberAt(wb, 1, 2), 10.0);
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
}

TEST(FormulonCApiTableEntryFill, AConstantOrAnotherFormulaInTheColumnLeavesTheEntryAlone) {
  for (const bool formula : {false, true}) {
    WorkbookGuard wb;
    BuildTable(wb);
    // Written beside the entry path, so the column holds it unmarked.
    if (formula) {
      ASSERT_TRUE(wb.handle->workbook().set_cell_formula(0, 2, 2, "=B3"));
    } else {
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 2, 7.0), 0);
    }
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0) << formula;
    EXPECT_EQ(FormulaAt(wb, 3, 2), "") << formula;
    EXPECT_EQ(Mark(wb), "") << formula;
  }
}

TEST(FormulonCApiTableEntryFill, ADifferentFormulaRewritesAMarkedColumnWithoutExceptions) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=B3*20"), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnC(wb), "=B2*20|=B3*20|=B4*20|=B5*20");
  EXPECT_EQ(Mark(wb), "B2*20");
  EXPECT_EQ(NumberAt(wb, 4, 2), 160.0);
}

TEST(FormulonCApiTableEntryFill, AnExceptionInAMarkedColumnKeepsTheMarkAndTheOtherCells) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 2, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=B3*20"), 0);
  EXPECT_EQ(ColumnC(wb), "=A2*10|=B3*20|=A4*10|");
  EXPECT_EQ(Mark(wb), "A2*10");
}

TEST(FormulonCApiTableEntryFill, TheMarksOwnFormulaChangesOnlyTheEnteredCell) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 2, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 2, "=A5*10"), 0);
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
  EXPECT_EQ(Mark(wb), "A2*10");
}

TEST(FormulonCApiTableEntryFill, AHeaderlessTableFillsAndATotalsCellNeverDoes) {
  WorkbookGuard headerless;
  BuildTable(headerless, /*header=*/false);
  ASSERT_EQ(fm_sheet_set_formula(headerless.handle, 0, 2, 2, "=A3*10"), 0);
  EXPECT_EQ(ColumnC(headerless, 0U, 3U), "=A1*10|=A2*10|=A3*10|=A4*10");

  WorkbookGuard totals;
  BuildTable(totals, /*header=*/true, /*totals=*/true);
  ASSERT_EQ(fm_sheet_set_formula(totals.handle, 0, 5, 2, "=A6*10"), 0);
  EXPECT_EQ(ColumnC(totals), "|||");
  EXPECT_EQ(Mark(totals), "");
}

TEST(FormulonCApiTableEntryFill, AStructuredReferenceFillsCellsOutsideAnySharedGroup) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=[@a]*10"), 0) << fm_get_last_error_message();
  EXPECT_EQ(FormulaAt(wb, 4, 2), FormulaAt(wb, 1, 2));
  EXPECT_FALSE(FormulaAt(wb, 4, 2).empty());
  EXPECT_TRUE(Groups(wb).empty());
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
}

TEST(FormulonCApiTableEntryFill, ADynamicArrayFormulaFillsOneArrayFormulaPerCell) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=SEQUENCE(1)"), 0) << fm_get_last_error_message();
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    const formulon::Cell* cell = CellAt(wb, row, 2);
    ASSERT_NE(cell, nullptr) << row;
    EXPECT_EQ(cell->formula_text, "=SEQUENCE(1)") << row;
    EXPECT_TRUE(cell->dynamic_array) << row;
  }
  EXPECT_EQ(Mark(wb), "SEQUENCE(1)");
  EXPECT_TRUE(wb.handle->workbook().tables()[0].columns[2].calculated_column_formula_array);
  EXPECT_TRUE(Groups(wb).empty());
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string table_xml =
      ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len), "xl/tables/table1.xml");
  EXPECT_NE(table_xml.find("<calculatedColumnFormula array=\"1\">"), std::string::npos) << table_xml;
}

TEST(FormulonCApiTableEntryFill, ArrayAndPlainFormulasRewriteEachOthersMarkedColumn) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=SEQUENCE(1)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(Mark(wb), "SEQUENCE(1)");
  EXPECT_TRUE(wb.handle->workbook().tables()[0].columns[2].calculated_column_formula_array);
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    const formulon::Cell* cell = CellAt(wb, row, 2);
    ASSERT_NE(cell, nullptr) << row;
    EXPECT_EQ(cell->formula_text, "=SEQUENCE(1)") << row;
    EXPECT_TRUE(cell->dynamic_array) << row;
  }
  EXPECT_TRUE(Groups(wb).empty());

  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=A3*10"), 0) << fm_get_last_error_message();
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_FALSE(wb.handle->workbook().tables()[0].columns[2].calculated_column_formula_array);
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    EXPECT_FALSE(CellAt(wb, row, 2)->dynamic_array) << row;
  }
  ASSERT_EQ(Groups(wb).size(), 1U);
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
}

TEST(FormulonCApiTableEntryFill, AnAlwaysCalculatingFillIsSavedAsOneSharedGroup) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=TODAY()"), 0) << fm_get_last_error_message();
  ASSERT_EQ(Groups(wb).size(), 1U);
  EXPECT_EQ(Groups(wb)[0].ref, (formulon::MergeRange{1, 2, 4, 2}));
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string sheet_xml =
      ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len), "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_xml.find("<f t=\"shared\" ref=\"C2:C5\" ca=\"1\" si=\"0\">TODAY()</f>"), std::string::npos)
      << sheet_xml;
}

std::vector<formulon::SharedFormulaGroup> GroupsAfterReload(const BufferGuard& saved) {
  WorkbookGuard loaded;
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
  return loaded.handle != nullptr ? Groups(loaded) : std::vector<formulon::SharedFormulaGroup>{};
}

// Over six data rows, as measured: an intersection and a lone constant fill every data row and are saved cell by cell
// in both containers; =A2*10 is the grouped control.
TEST(FormulonCApiTableEntryFill, IntersectionAndLoneConstantFillsAreSavedCellByCell) {
  for (const char* text : {"=SUM(A3:B4 B3:B4)", "=5", "=TRUE", "=A2*10"}) {
    SCOPED_TRACE(text);
    const bool grouped = std::string(text) == "=A2*10";
    WorkbookGuard wb;
    BuildTable(wb);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5, 0, 5.0), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 6, 0, 6.0), 0);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, text), 0) << fm_get_last_error_message();
    EXPECT_FALSE(FormulaAt(wb, 6, 2).empty());
    EXPECT_EQ(Groups(wb).size(), grouped ? 1U : 0U);
    BufferGuard xlsx;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &xlsx.data, &xlsx.len), 0);
    const std::string sheet_xml =
        ExtractZipEntry(std::vector<std::uint8_t>(xlsx.data, xlsx.data + xlsx.len), "xl/worksheets/sheet1.xml");
    EXPECT_EQ(sheet_xml.find("t=\"shared\"") != std::string::npos, grouped) << sheet_xml;
    BufferGuard xlsb;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &xlsb.data, &xlsb.len), 0);
    EXPECT_EQ(GroupsAfterReload(xlsb).size(), grouped ? 1U : 0U);
  }
}

/// The BrtShrFmla records in an xlsb package's first sheet part.
std::size_t SharedRecords(const BufferGuard& xlsb) {
  const std::string part =
      ExtractZipEntry(std::vector<std::uint8_t>(xlsb.data, xlsb.data + xlsb.len), "xl/worksheets/sheet1.bin");
  const auto varint = [&part](std::size_t& at, std::size_t width) {
    std::uint32_t value = 0;
    for (std::size_t i = 0; i < width && at < part.size(); ++i) {
      const auto byte = static_cast<std::uint8_t>(part[at++]);
      value |= static_cast<std::uint32_t>(byte & 0x7FU) << (7U * i);
      if ((byte & 0x80U) == 0U) {
        break;
      }
    }
    return value;
  };
  std::size_t records = 0;
  for (std::size_t at = 0; at < part.size();) {
    const std::uint32_t type = varint(at, 2U);
    at += varint(at, 4U);
    records += type == 427U ? 1U : 0U;
  }
  return records;
}

// =A2*10 entered into the first data cell of a blank column over one to six data rows, as measured: one row is a plain
// formula; two rows and more are one xlsx shared group; the xlsb save writes one BrtShrFmla only at six cells.
TEST(FormulonCApiTableEntryFill, AFillIsGroupedFromTwoRowsAndIsOneXlsbRecordFromSix) {
  const char* columns[] = {"a", "b", "c", "d"};
  for (std::uint32_t rows = 1; rows <= 6U; ++rows) {
    SCOPED_TRACE(rows);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    for (std::uint32_t c = 0; c < 4U; ++c) {
      ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, columns[c]), 0);
    }
    for (std::uint32_t i = 1; i <= rows; ++i) {
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, i, 0, static_cast<double>(i)), 0);
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, i, 1, static_cast<double>(10U * i)), 0);
    }
    const fm_cell_rect_t rect{0, 0, rows, 3};
    std::size_t index = 0;
    ASSERT_EQ(AddTable(wb.handle, 0, &rect, "Tbl", columns, 4, "", 1, 0, &index), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 3, "=A2*10"), 0) << fm_get_last_error_message();
    EXPECT_EQ(FormulaAt(wb, rows, 3), "=A" + std::to_string(rows + 1U) + "*10");
    if (rows == 1U) {
      EXPECT_TRUE(Groups(wb).empty());
    } else {
      ASSERT_EQ(Groups(wb).size(), 1U);
      EXPECT_EQ(Groups(wb)[0].ref, (formulon::MergeRange{1, 3, rows, 3}));
    }
    BufferGuard xlsx;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &xlsx.data, &xlsx.len), 0);
    const std::string sheet_xml =
        ExtractZipEntry(std::vector<std::uint8_t>(xlsx.data, xlsx.data + xlsx.len), "xl/worksheets/sheet1.xml");
    const std::string head =
        rows == 1U ? "<f>" : "<f t=\"shared\" ref=\"D2:D" + std::to_string(rows + 1U) + "\" si=\"0\">";
    EXPECT_NE(sheet_xml.find(head + "A2*10</f>"), std::string::npos) << sheet_xml;
    EXPECT_EQ(sheet_xml.find("t=\"shared\"") != std::string::npos, rows > 1U) << sheet_xml;
    BufferGuard xlsb;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &xlsb.data, &xlsb.len), 0);
    EXPECT_EQ(SharedRecords(xlsb), rows == 6U ? 1U : 0U);
  }
}

// A fill naming another sheet keeps its mark and is saved cell by cell; Excel opens the file clean (measured).
TEST(FormulonCApiTableEntryFill, ACrossSheetFillIsSavedCellByCellUnderItsMark) {
  WorkbookGuard wb;
  BuildTable(wb);
  std::size_t dat = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "dat", append_position(wb.handle), &dat), 0);
  for (std::uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, dat, 1U + i, 0, static_cast<double>(i + 1U)), 0);
  }
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=dat!A2*10"), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnC(wb), "=dat!A2*10|=dat!A3*10|=dat!A4*10|=dat!A5*10");
  EXPECT_EQ(Mark(wb), "dat!A2*10");
  EXPECT_TRUE(Groups(wb).empty());
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::vector<std::uint8_t> bytes(saved.data, saved.data + saved.len);
  const std::string sheet_xml = ExtractZipEntry(bytes, "xl/worksheets/sheet1.xml");
  EXPECT_EQ(sheet_xml.find("t=\"shared\""), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("<f>dat!A5*10</f>"), std::string::npos) << sheet_xml;
  const std::string table_xml = ExtractZipEntry(bytes, "xl/tables/table1.xml");
  EXPECT_NE(table_xml.find("<calculatedColumnFormula>dat!A2*10</calculatedColumnFormula>"), std::string::npos)
      << table_xml;
}

bool IsMember(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Cell* cell = CellAt(wb, row, col);
  return cell != nullptr && cell->shared_formula_member;
}

// Every cell of a fill is a member of its group, and any later write through any route ends the membership of the
// cell it writes, as Excel saves such a cell outside the group; the group keeps its ref.
TEST(FormulonCApiTableEntryFill, AnyWriteToAFilledCellEndsItsGroupMembership) {
  const auto filled = [](WorkbookGuard& wb) {
    BuildTable(wb);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0) << fm_get_last_error_message();
    for (std::uint32_t row = 1; row <= 4U; ++row) {
      ASSERT_TRUE(IsMember(wb, row, 2)) << row;
    }
  };
  WorkbookGuard value;
  filled(value);
  ASSERT_EQ(fm_sheet_set_number(value.handle, 0, 3, 2, 7.0), 0);
  EXPECT_FALSE(IsMember(value, 3, 2));

  WorkbookGuard formula;
  filled(formula);
  ASSERT_EQ(fm_sheet_set_formula(formula.handle, 0, 3, 2, "=A4*10"), 0);
  EXPECT_FALSE(IsMember(formula, 3, 2));
  EXPECT_TRUE(IsMember(formula, 2, 2));

  WorkbookGuard array;
  filled(array);
  ASSERT_EQ(fm_sheet_set_array_formula(array.handle, 0, record_arg(fm_cell_rect_t{3, 2, 3, 2}), "=A4*10"), 0)
      << fm_get_last_error_message();
  EXPECT_FALSE(IsMember(array, 3, 2));

  WorkbookGuard cleared;
  filled(cleared);
  ASSERT_EQ(fm_sheet_set_blank(cleared.handle, 0, 3, 2), 0);
  EXPECT_FALSE(IsMember(cleared, 3, 2));
  ASSERT_EQ(fm_sheet_set_formula(cleared.handle, 0, 3, 2, "=A4*10"), 0);
  EXPECT_FALSE(IsMember(cleared, 3, 2));

  WorkbookGuard batch;
  filled(batch);
  ASSERT_EQ(fm_workbook_begin_edit_batch(batch.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(batch.handle, 0, 3, 2, "=A4*10"), 0);
  ASSERT_EQ(fm_workbook_end_edit_batch(batch.handle), 0);
  EXPECT_FALSE(IsMember(batch, 3, 2));
  ASSERT_EQ(Groups(batch).size(), 1U);
  EXPECT_EQ(Groups(batch)[0].ref, (formulon::MergeRange{1, 2, 4, 2}));

  // A loaded book keeps the group the save wrote, with every filled cell a member.
  WorkbookGuard saved_from;
  filled(saved_from);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(saved_from.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
  ASSERT_EQ(Groups(loaded).size(), 1U);
  EXPECT_EQ(Groups(loaded)[0].ref, (formulon::MergeRange{1, 2, 4, 2}));
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    EXPECT_TRUE(IsMember(loaded, row, 2)) << row;
  }
}

// A re-entered member is saved on its own and the master moves to the first remaining member; the ref is kept.
TEST(FormulonCApiTableEntryFill, AReenteredMemberIsSavedOutsideTheGroup) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 2, "=A5*10"), 0);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string sheet_xml =
      ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len), "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_xml.find("<c r=\"C2\"><f>A2*10</f>"), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"C3\"><f t=\"shared\" ref=\"C2:C5\" si=\"0\">A3*10</f>"), std::string::npos)
      << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"C4\"><f t=\"shared\" si=\"0\"/>"), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"C5\"><f>A5*10</f>"), std::string::npos) << sheet_xml;
}

// The column's formula reads as entered in the first data row: deleting that row rebases it onto the new first data
// row, as Excel saves it, and deleting any other data row leaves its text alone.
TEST(FormulonCApiTableEntryFill, DeletingDataRowsKeepsTheColumnFormulaOnTheFirstDataRow) {
  for (const auto& [first, last] : {std::pair<std::uint32_t, std::uint32_t>{1U, 1U}, {1U, 2U}, {3U, 3U}, {4U, 4U}}) {
    WorkbookGuard wb;
    BuildTable(wb);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_delete_rows(wb.handle, 0, first, last), 0) << fm_get_last_error_message();
    EXPECT_EQ(Mark(wb), "A2*10") << first << ".." << last;
    const std::uint32_t kept = 4U - (last - first + 1U);
    EXPECT_EQ(ColumnC(wb, 1U, kept), kept == 3U ? "=A2*10|=A3*10|=A4*10" : "=A2*10|=A3*10") << first << ".." << last;
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
    const std::vector<std::uint8_t> bytes(saved.data, saved.data + saved.len);
    const std::string table_xml = ExtractZipEntry(bytes, "xl/tables/table1.xml");
    EXPECT_NE(table_xml.find("<calculatedColumnFormula>A2*10</calculatedColumnFormula>"), std::string::npos)
        << first << ".." << last << table_xml;
    const std::string sheet_xml = ExtractZipEntry(bytes, "xl/worksheets/sheet1.xml");
    const std::string master =
        "<c r=\"C2\"><f t=\"shared\" ref=\"C2:C" + std::to_string(kept + 1U) + "\" si=\"0\">A2*10</f>";
    EXPECT_NE(sheet_xml.find(master), std::string::npos) << first << ".." << last << sheet_xml;
  }
}

TEST(FormulonCApiTableEntryFill, DeletingTheFirstDataRowsCellsUpKeepsTheColumnFormulaOnTheFirstDataRow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0) << fm_get_last_error_message();
  const fm_cell_rect_t first_data_row{1, 0, 1, 2};
  ASSERT_EQ(fm_sheet_delete_cells(wb.handle, 0, &first_data_row, FM_CELL_SHIFT_UP), 0) << fm_get_last_error_message();
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_EQ(ColumnC(wb, 1U, 3U), "=A2*10|=A3*10|=A4*10");
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::vector<std::uint8_t> bytes(saved.data, saved.data + saved.len);
  const std::string table_xml = ExtractZipEntry(bytes, "xl/tables/table1.xml");
  EXPECT_NE(table_xml.find("<calculatedColumnFormula>A2*10</calculatedColumnFormula>"), std::string::npos) << table_xml;
  const std::string sheet_xml = ExtractZipEntry(bytes, "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_xml.find("<c r=\"C2\"><f t=\"shared\" ref=\"C2:C4\" si=\"0\">A2*10</f>"), std::string::npos)
      << sheet_xml;
}

TEST(FormulonCApiTableEntryFill, FilledCellsShowTheEnteredCellsNumberFormatEvenOverText) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = "@";
  const fm_cell_rect_t text_cell{3, 2, 3, 2};
  ASSERT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &text_cell, &patch), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=TODAY()"), 0);
  const std::uint16_t entered = NumFmtAt(wb, 1, 2);
  EXPECT_NE(entered, 0U);
  for (std::uint32_t row = 2; row <= 4U; ++row) {
    EXPECT_EQ(FormulaAt(wb, row, 2), "=TODAY()") << row;
    EXPECT_EQ(NumFmtAt(wb, row, 2), entered) << row;
  }

  WorkbookGuard general;
  BuildTable(general);
  ASSERT_EQ(fm_sheet_update_cell_format(general.handle, 0, &text_cell, &patch), 0);
  ASSERT_EQ(fm_sheet_set_formula(general.handle, 0, 1, 2, "=A2*10"), 0);
  EXPECT_EQ(FormulaAt(general, 3, 2), "=A4*10");
  EXPECT_EQ(NumFmtAt(general, 3, 2), 0U);
  EXPECT_EQ(NumberAt(general, 3, 2), 30.0);
}

TEST(FormulonCApiTableEntryFill, AFillGivesTheColumnADifferentialFormatOfTheEnteredNumberFormat) {
  WorkbookGuard wb;
  BuildTable(wb);
  const auto& column = [&]() -> const formulon::TableColumn& { return wb.handle->workbook().tables()[0].columns[2]; };
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=TODAY()"), 0) << fm_get_last_error_message();
  ASSERT_TRUE(column().data_dxf_id.has_value());
  const formulon::StylesTable& styles = wb.handle->workbook().styles();
  const std::uint32_t date_dxf = *column().data_dxf_id;
  ASSERT_LT(date_dxf, styles.dxfs.size());
  const std::uint16_t entered = NumFmtAt(wb, 2, 2);
  EXPECT_NE(entered, 0U);
  EXPECT_TRUE(styles.dxfs[date_dxf].has_num_fmt);
  EXPECT_EQ(styles.dxfs[date_dxf].num_fmt_id, entered);
  EXPECT_EQ(
      styles.dxfs[date_dxf].num_fmt_code,
      std::string(formulon::effective_num_fmt(styles, entered, wb.handle->workbook().excel_profile()).value_or("")));

  // A General fill takes one too, and a rewrite to an equal format keeps the same record.
  WorkbookGuard general;
  BuildTable(general);
  const auto& general_column = [&]() -> const formulon::TableColumn& {
    return general.handle->workbook().tables()[0].columns[2];
  };
  ASSERT_EQ(fm_sheet_set_formula(general.handle, 0, 2, 2, "=A3*10"), 0);
  ASSERT_TRUE(general_column().data_dxf_id.has_value());
  const formulon::StylesTable& general_styles = general.handle->workbook().styles();
  const std::uint32_t general_dxf = *general_column().data_dxf_id;
  ASSERT_LT(general_dxf, general_styles.dxfs.size());
  EXPECT_EQ(general_styles.dxfs[general_dxf].num_fmt_id, 0U);
  EXPECT_EQ(general_styles.dxfs[general_dxf].num_fmt_code, "General");
  const std::size_t dxf_count = general_styles.dxfs.size();
  ASSERT_EQ(fm_sheet_set_formula(general.handle, 0, 2, 2, "=B3*10"), 0);
  EXPECT_EQ(general_column().calculated_column_formula, "B2*10");
  EXPECT_EQ(*general_column().data_dxf_id, general_dxf);
  EXPECT_EQ(general_styles.dxfs.size(), dxf_count);

  WorkbookGuard alone;
  BuildTable(alone);
  ASSERT_EQ(fm_sheet_set_number(alone.handle, 0, 1, 2, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(alone.handle, 0, 2, 2, "=A3*10"), 0);
  EXPECT_FALSE(alone.handle->workbook().tables()[0].columns[2].data_dxf_id.has_value());
}

TEST(FormulonCApiTableEntryFill, ManualCalculationEvaluatesEveryFilledCellOnce) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=A3*10"), 0);
  EXPECT_EQ(NumberAt(wb, 1, 2), 10.0);
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
}

TEST(FormulonCApiTableEntryFill, AnEditBatchFillsPerEntryInOrder) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 3, 2, "=B4*20"), 0);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(ColumnC(wb), "=B2*20|=B3*20|=B4*20|=B5*20");
  EXPECT_EQ(NumberAt(wb, 1, 2), 100.0);
}

// Excel does not store a formula naming a column its table lacks; the entry is refused and nothing is written.
void ExpectAbsentColumnRefused(const WorkbookGuard& wb, fm_status_t rc, std::uint32_t row, std::uint32_t col) {
  EXPECT_EQ(rc, FM_STATUS_PARSER_INVALID_STRUCT_REF);
  EXPECT_EQ(std::string(fm_get_last_error_context()), "row=" + std::to_string(row) + " col=" + std::to_string(col));
  EXPECT_EQ(CellAt(wb, row, col), nullptr);
  EXPECT_EQ(ColumnC(wb), "|||");
  EXPECT_EQ(Mark(wb), "");
}

TEST(FormulonCApiTableEntryFill, AThisRowFormulaNamingAnAbsentColumnInsideTheTableIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  ExpectAbsentColumnRefused(wb, fm_sheet_set_formula(wb.handle, 0, 1, 2, "=[@zzz]*2"), 1, 2);
}

TEST(FormulonCApiTableEntryFill, AQualifiedThisRowFormulaNamingAnAbsentColumnOutsideTheTableIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  ExpectAbsentColumnRefused(wb, fm_sheet_set_formula(wb.handle, 0, 1, 4, "=Tbl[@zzz]*2"), 1, 4);
}

TEST(FormulonCApiTableEntryFill, AColumnFormulaNamingAnAbsentColumnOutsideTheTableIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  ExpectAbsentColumnRefused(wb, fm_sheet_set_formula(wb.handle, 0, 1, 4, "=Tbl[zzz]"), 1, 4);
}

TEST(FormulonCApiTableEntryFill, AOneCellBlockNamingAnAbsentColumnIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_cell_entry_t entry{};
  entry.formula = "=[@zzz]*2";
  const fm_cell_rect_t rect{1, 2, 1, 2};
  ExpectAbsentColumnRefused(wb, fm_sheet_set_cell_block(wb.handle, 0, &rect, &entry, 1), 1, 2);
}

TEST(FormulonCApiTableEntryFill, AColumnNamedOnlyByAHeaderRenameInTheSameBlockIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_cell_entry_t cells[2] = {};
  cells[0].value.kind = FM_VALUE_KIND_TEXT;
  cells[0].value.u.text = "zzz";
  cells[1].formula = "=[@zzz]*2";
  const fm_cell_rect_t rect{0, 2, 1, 2};
  ExpectAbsentColumnRefused(wb, fm_sheet_set_cell_block(wb.handle, 0, &rect, cells, 2), 1, 2);
  EXPECT_EQ(wb.handle->workbook().tables()[0].columns[2].name, "c");
}

// A one-row block over blank columns fills each column, one shared group per column over the data rows, as Excel
// groups a one-row range write inside a table.
TEST(FormulonCApiTableEntryFill, AOneRowBlockFillsEachColumnAsItsOwnGroup) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* columns[] = {"a", "b", "c", "d"};
  for (std::uint32_t c = 0; c < 4U; ++c) {
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, columns[c]), 0);
  }
  for (std::uint32_t row = 1; row <= 3U; ++row) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, row, 0, static_cast<double>(row)), 0);
  }
  const fm_cell_rect_t table{0, 0, 3, 3};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, &table, "Tbl", columns, 4, "", 1, 0, &index), 0) << fm_get_last_error_message();
  fm_cell_entry_t cells[3] = {};
  cells[0].formula = "=A3*10";
  cells[1].formula = "=B3*10";
  cells[2].formula = "=C3*10";
  const fm_cell_rect_t rect{2, 1, 2, 3};
  ASSERT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &rect, cells, 3), 0) << fm_get_last_error_message();
  EXPECT_EQ(FormulaAt(wb, 1, 1), "=A2*10");
  EXPECT_EQ(FormulaAt(wb, 3, 3), "=C4*10");
  ASSERT_EQ(Groups(wb).size(), 3U);
  for (std::uint32_t col = 1; col <= 3U; ++col) {
    EXPECT_EQ(Groups(wb)[col - 1U].ref, (formulon::MergeRange{1, col, 3, col})) << col;
  }
}

}  // namespace
