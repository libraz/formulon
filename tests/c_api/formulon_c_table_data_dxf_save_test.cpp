//
// C ABI tests for saving the data differential format a calculated-column
// fill gives a table column: the saved `.xlsx` and `.xlsb` name, on each
// filled column, the dxf holding the entered cell's number format, after the
// save renumbers and reorders the dxfs; a file's value survives a save, and a
// later fill replaces it.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cell.h"
#include "formulon_c_pivot_test_helpers.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "miniz.h"
#include "sheet.h"
#include "styles.h"
#include "table.h"
#include "workbook.h"

namespace {

/// Sheet1 with table Tbl over A1:D5 (a, b, c, d; a = 1..4, b = 5..8, c and d blank).
void BuildTable(WorkbookGuard& wb) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* columns[] = {"a", "b", "c", "d"};
  for (std::uint32_t c = 0; c < 4U; ++c) {
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, columns[c]), 0);
  }
  for (std::uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1U + i, 0, static_cast<double>(i + 1U)), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1U + i, 1, static_cast<double>(i + 5U)), 0);
  }
  const fm_cell_rect_t rect{0, 0, 4, 3};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, &rect, "Tbl", columns, 4, "", 1, 0, &index), 0) << fm_get_last_error_message();
}

void SetNumberFormat(WorkbookGuard& wb, std::uint32_t row, std::uint32_t col, const char* code) {
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = code;
  const fm_cell_rect_t cell{row, col, row, col};
  ASSERT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &cell, &patch), 0) << fm_get_last_error_message();
}

/// The code of the number format cell (`row`, `col`) shows.
std::string CellCode(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Workbook& book = wb.handle->workbook();
  const formulon::Cell* cell = book.sheet(0).cell_at(row, col);
  const std::uint32_t xf = cell != nullptr ? cell->xf_index : 0U;
  const std::uint16_t id = xf < book.styles().cell_xfs.size() ? book.styles().cell_xfs[xf].num_fmt_id : 0U;
  return std::string(formulon::effective_num_fmt(book.styles(), id, book.excel_profile()).value_or(""));
}

/// The number format code of table column `col`'s data dxf, or "<none>".
std::string ColumnDxfCode(const WorkbookGuard& wb, std::size_t col) {
  const formulon::Workbook& book = wb.handle->workbook();
  const formulon::TableColumn& column = book.tables()[0].columns[col];
  if (!column.data_dxf_id || *column.data_dxf_id >= book.styles().dxfs.size()) {
    return "<none>";
  }
  const formulon::DifferentialFormat& dxf = book.styles().dxfs[*column.data_dxf_id];
  return dxf.has_num_fmt ? dxf.num_fmt_code : "<no numFmt>";
}

void SaveAndLoad(WorkbookGuard& wb, std::int32_t format, WorkbookGuard& loaded, std::string* table_xml = nullptr) {
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0) << fm_get_last_error_message();
  if (table_xml != nullptr) {
    *table_xml = ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len), "xl/tables/table1.xml");
  }
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
}

/// `archive` with entry `name` replaced by `body`, every other entry kept.
std::vector<std::uint8_t> ReplaceEntry(const std::vector<std::uint8_t>& archive, const std::string& name,
                                       const std::string& body) {
  mz_zip_archive reader{};
  EXPECT_NE(mz_zip_reader_init_mem(&reader, archive.data(), archive.size(), 0), MZ_FALSE);
  std::vector<std::pair<std::string, std::string>> entries;
  for (mz_uint i = 0; i < mz_zip_reader_get_num_files(&reader); ++i) {
    char path[512] = {};
    mz_zip_reader_get_filename(&reader, i, path, sizeof(path));
    std::size_t size = 0;
    void* data = mz_zip_reader_extract_to_heap(&reader, i, &size, 0);
    entries.emplace_back(path, name == path ? body : std::string(static_cast<const char*>(data), size));
    mz_free(data);
  }
  mz_zip_reader_end(&reader);
  std::vector<PartFile> parts;
  for (const auto& entry : entries) {
    parts.push_back(PartFile{entry.first.c_str(), entry.second});
  }
  return BuildZip(parts);
}

/// Column c filled with TODAY() (a date format) and column d with a General product.
void FillTwoColumns(WorkbookGuard& wb) {
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=TODAY()"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 3, "=A2*10"), 0) << fm_get_last_error_message();
  ASSERT_NE(CellCode(wb, 1, 2), "General");
}

TEST(FormulonCApiTableDataDxfSave, AFilledColumnIsSavedWithItsDataDxf) {
  for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format == FM_WORKBOOK_FORMAT_XLSX ? "xlsx" : "xlsb");
    WorkbookGuard wb;
    FillTwoColumns(wb);
    const std::string date_code = CellCode(wb, 1, 2);
    EXPECT_EQ(ColumnDxfCode(wb, 2), date_code);
    EXPECT_EQ(ColumnDxfCode(wb, 3), "General");
    WorkbookGuard loaded;
    SaveAndLoad(wb, format, loaded);
    EXPECT_EQ(ColumnDxfCode(loaded, 0), "<none>");
    EXPECT_EQ(ColumnDxfCode(loaded, 2), CellCode(loaded, 1, 2));
    EXPECT_EQ(ColumnDxfCode(loaded, 2), date_code);
    EXPECT_EQ(ColumnDxfCode(loaded, 3), "General");
  }
}

TEST(FormulonCApiTableDataDxfSave, AFileDataDxfIsWrittenOnceAndSurvivesTheOtherFormat) {
  WorkbookGuard wb;
  FillTwoColumns(wb);
  const std::string date_code = CellCode(wb, 1, 2);
  WorkbookGuard from_xlsx;
  std::string table_xml;
  SaveAndLoad(wb, FM_WORKBOOK_FORMAT_XLSX, from_xlsx, &table_xml);
  EXPECT_EQ(CountOccurrences(table_xml, "dataDxfId="), 2U) << table_xml;
  for (const formulon::TableColumn& column : from_xlsx.handle->workbook().tables()[0].columns) {
    EXPECT_EQ(column.extra_attrs.find("dataDxfId"), std::string::npos) << column.extra_attrs;
  }

  WorkbookGuard from_xlsb;
  SaveAndLoad(from_xlsx, FM_WORKBOOK_FORMAT_XLSB, from_xlsb);
  EXPECT_EQ(ColumnDxfCode(from_xlsb, 2), date_code);
  EXPECT_EQ(ColumnDxfCode(from_xlsb, 3), "General");
  WorkbookGuard again;
  SaveAndLoad(from_xlsb, FM_WORKBOOK_FORMAT_XLSX, again, &table_xml);
  EXPECT_EQ(CountOccurrences(table_xml, "dataDxfId="), 2U) << table_xml;
  EXPECT_EQ(ColumnDxfCode(again, 2), date_code);
  EXPECT_EQ(ColumnDxfCode(again, 3), "General");
}

TEST(FormulonCApiTableDataDxfSave, AFillOverAFileDataDxfReplacesIt) {
  WorkbookGuard wb;
  FillTwoColumns(wb);
  WorkbookGuard loaded;
  SaveAndLoad(wb, FM_WORKBOOK_FORMAT_XLSX, loaded);
  SetNumberFormat(loaded, 1, 3, "0.00");
  ASSERT_EQ(fm_sheet_set_formula(loaded.handle, 0, 1, 3, "=B2*2"), 0) << fm_get_last_error_message();
  ASSERT_EQ(loaded.handle->workbook().tables()[0].columns[3].calculated_column_formula, "B2*2");
  EXPECT_EQ(ColumnDxfCode(loaded, 3), "0.00");

  for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format == FM_WORKBOOK_FORMAT_XLSX ? "xlsx" : "xlsb");
    WorkbookGuard saved;
    std::string table_xml;
    SaveAndLoad(loaded, format, saved, format == FM_WORKBOOK_FORMAT_XLSX ? &table_xml : nullptr);
    if (format == FM_WORKBOOK_FORMAT_XLSX) {
      EXPECT_EQ(CountOccurrences(table_xml, "dataDxfId="), 2U) << table_xml;
    }
    EXPECT_EQ(ColumnDxfCode(saved, 3), "0.00");
    EXPECT_NE(ColumnDxfCode(saved, 2), "<none>");
  }
}

TEST(FormulonCApiTableDataDxfSave, AFileDataDxfThatIsNotAnIndexIsKeptUntilAFillReplacesIt) {
  WorkbookGuard wb;
  FillTwoColumns(wb);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::vector<std::uint8_t> bytes(saved.data, saved.data + saved.len);
  std::string table_xml = ExtractZipEntry(bytes, "xl/tables/table1.xml");
  const std::size_t column_d = table_xml.find("name=\"d\"");
  ASSERT_NE(column_d, std::string::npos) << table_xml;
  const std::size_t value = table_xml.find("dataDxfId=\"", column_d);
  ASSERT_NE(value, std::string::npos) << table_xml;
  const std::size_t from = value + std::string("dataDxfId=\"").size();
  table_xml.replace(from, table_xml.find('"', from) - from, "x");
  const std::vector<std::uint8_t> edited = ReplaceEntry(bytes, "xl/tables/table1.xml", table_xml);

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(edited.data(), edited.size(), nullptr, &loaded.handle), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnDxfCode(loaded, 3), "<none>");
  WorkbookGuard kept;
  std::string kept_xml;
  SaveAndLoad(loaded, FM_WORKBOOK_FORMAT_XLSX, kept, &kept_xml);
  EXPECT_EQ(CountOccurrences(kept_xml, "dataDxfId="), 2U) << kept_xml;
  EXPECT_EQ(CountOccurrences(kept_xml, "dataDxfId=\"x\""), 1U) << kept_xml;

  SetNumberFormat(loaded, 1, 3, "0.00");
  ASSERT_EQ(fm_sheet_set_formula(loaded.handle, 0, 1, 3, "=B2*2"), 0) << fm_get_last_error_message();
  WorkbookGuard refilled;
  std::string refilled_xml;
  SaveAndLoad(loaded, FM_WORKBOOK_FORMAT_XLSX, refilled, &refilled_xml);
  EXPECT_EQ(CountOccurrences(refilled_xml, "dataDxfId="), 2U) << refilled_xml;
  EXPECT_EQ(refilled_xml.find("dataDxfId=\"x\""), std::string::npos) << refilled_xml;
  EXPECT_EQ(ColumnDxfCode(refilled, 3), "0.00");
}

}  // namespace
