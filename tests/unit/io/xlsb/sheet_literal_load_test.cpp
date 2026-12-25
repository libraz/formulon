// The XLSB sheet reader's literal cells: a value record keeps every outcome of the general writes whether it lands
// on an absent coordinate, a stored cell, or a style run, and whatever order its rows and cells come in.

#include <cstddef>
#include <cstdint>
#include <deque>
#include <optional>
#include <string>
#include <tuple>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/xlsb/sheet_reader.h"
#include "reader_test_helpers.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using reader_test_support::AppendDouble;
using reader_test_support::AppendRecord;
using reader_test_support::AppendU32;
using reader_test_support::AppendU8;

void Row(std::vector<std::uint8_t>& body, std::uint32_t row) {
  std::vector<std::uint8_t> p;
  AppendU32(p, row);
  AppendRecord(body, 0, p);  // BrtRowHdr
}

void CellHeader(std::vector<std::uint8_t>& p, std::uint32_t col, std::uint32_t xf) {
  AppendU32(p, col);
  AppendU8(p, static_cast<std::uint8_t>(xf));
  AppendU8(p, 0);
  AppendU8(p, 0);
  AppendU8(p, 0);  // fPhShow
}

void Real(std::vector<std::uint8_t>& body, std::uint32_t col, std::uint32_t xf, double value) {
  std::vector<std::uint8_t> p;
  CellHeader(p, col, xf);
  AppendDouble(p, value);
  AppendRecord(body, 5, p);  // BrtCellReal
}

void Blank(std::vector<std::uint8_t>& body, std::uint32_t col, std::uint32_t xf) {
  std::vector<std::uint8_t> p;
  CellHeader(p, col, xf);
  AppendRecord(body, 1, p);  // BrtCellBlank
}

// A formula cell `=1` (PtgInt) with a numeric cached value.
void FormulaOne(std::vector<std::uint8_t>& body, std::uint32_t col) {
  std::vector<std::uint8_t> p;
  CellHeader(p, col, 0);
  AppendDouble(p, 1);
  AppendU8(p, 0);
  AppendU8(p, 0);   // grbitFlags
  AppendU32(p, 3);  // cce
  AppendU8(p, 0x1E);
  AppendU8(p, 1);
  AppendU8(p, 0);            // PtgInt 1
  AppendU32(p, 0);           // cb
  AppendRecord(body, 9, p);  // BrtFmlaNum
}

void CellMeta(std::vector<std::uint8_t>& body, std::uint32_t ifmd) {
  std::vector<std::uint8_t> p;
  AppendU32(p, ifmd);
  AppendRecord(body, 49, p);  // BrtCellMeta
}

std::vector<std::uint32_t> StoredColumns(const Sheet& sheet, std::uint32_t row) {
  std::vector<std::uint32_t> cols;
  if (const auto it = sheet.rows().find(row); it != sheet.rows().end()) {
    for (const auto& [col, cell] : it->second) {
      (void)cell;
      cols.push_back(col);
    }
  }
  return cols;
}

TEST(XlsbSheetLiteralLoad, LiteralCellsKeepColumnOrderStylesAndDuplicates) {
  std::vector<std::uint8_t> body;
  AppendRecord(body, 129, {});  // BrtBeginSheet
  AppendRecord(body, 145, {});  // BrtBeginSheetData
  Row(body, 0);
  Real(body, 2, 1, 3);
  Real(body, 0, 0, 1);
  Real(body, 1, 2, 2);
  Real(body, 0, 3, 9);  // a duplicate taking another xf
  Real(body, 1, 0, 8);  // a duplicate with the default xf keeps the earlier one
  Blank(body, 2, 2);    // a blank record over a literal leaves a run of its xf
  Blank(body, 4, 3);
  Real(body, 4, 0, 5);  // a literal over a run takes the run's xf
  Blank(body, 5, 1);
  Real(body, 5, 2, 6);
  Row(body, 2);
  Real(body, 1, 0, 30);
  Real(body, 0, 0, 31);
  Row(body, 1);
  Real(body, 0, 1, 20);
  AppendRecord(body, 146, {});  // BrtEndSheetData
  AppendRecord(body, 130, {});  // BrtEndSheet

  Workbook wb = Workbook::create();
  wb.mutable_styles().cell_xfs.resize(4U);
  std::deque<std::string> text_storage;
  std::uint32_t undecoded = 0;
  auto decoded = DecodeSheetBin(body, 0, wb, {}, {}, {}, text_storage, {wb.sheet(0).name()}, {}, {}, {}, &undecoded,
                                /*rich_errors=*/nullptr, /*deferred=*/nullptr,
                                /*verbatim_value_entries=*/std::nullopt);
  ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message;
  EXPECT_EQ(decoded.value().cells_decoded, 13U);

  const Sheet& sheet = wb.sheet(0);
  EXPECT_EQ(StoredColumns(sheet, 0U), (std::vector<std::uint32_t>{0, 1, 4, 5}));
  EXPECT_EQ(StoredColumns(sheet, 1U), (std::vector<std::uint32_t>{0}));
  EXPECT_EQ(StoredColumns(sheet, 2U), (std::vector<std::uint32_t>{0, 1}));
  struct Expect {
    std::uint32_t row;
    std::uint32_t col;
    double value;
    std::uint32_t xf;
    bool explicit_xf;
  };
  const Expect cells[] = {{0, 0, 9, 3, true},   {0, 1, 8, 2, true},   {0, 4, 5, 3, true}, {0, 5, 6, 2, true},
                          {2, 0, 31, 0, false}, {2, 1, 30, 0, false}, {1, 0, 20, 1, true}};
  for (const Expect& e : cells) {
    const Cell* cell = sheet.cell_at(e.row, e.col);
    ASSERT_NE(cell, nullptr) << e.row << "," << e.col;
    EXPECT_EQ(cell->cached_value, Value::number(e.value)) << e.row << "," << e.col;
    EXPECT_EQ(cell->xf_index, e.xf) << e.row << "," << e.col;
    EXPECT_EQ(cell->has_explicit_xf, e.explicit_xf) << e.row << "," << e.col;
  }
  const std::optional<StyleSlot> blank = sheet.cell_style_at(0U, 2U);
  ASSERT_TRUE(blank.has_value());
  EXPECT_EQ(blank->xf, 2U);
  EXPECT_TRUE(blank->explicit_xf);
}

// A `BrtCellMeta` names the cell record that follows it: ahead of a literal cell, or of a cell dropped
// before any row header, it marks nothing, and the next formula cell stays unmarked.
TEST(XlsbSheetLiteralLoad, CellMetaAheadOfALiteralMarksNoLaterFormula) {
  std::vector<std::uint8_t> body;
  AppendRecord(body, 129, {});  // BrtBeginSheet
  AppendRecord(body, 145, {});  // BrtBeginSheetData
  CellMeta(body, 1);
  Real(body, 3, 0, 4);  // before any row: dropped
  Row(body, 0);
  FormulaOne(body, 0);
  CellMeta(body, 1);
  Real(body, 1, 0, 2);
  FormulaOne(body, 2);
  CellMeta(body, 1);
  FormulaOne(body, 3);          // the one cell its BrtCellMeta names
  AppendRecord(body, 146, {});  // BrtEndSheetData
  AppendRecord(body, 130, {});  // BrtEndSheet

  Workbook wb = Workbook::create();
  std::deque<std::string> text_storage;
  std::uint32_t undecoded = 0;
  auto decoded = DecodeSheetBin(body, 0, wb, {}, {}, {}, text_storage, {wb.sheet(0).name()}, {}, {}, {}, &undecoded,
                                /*rich_errors=*/nullptr, /*deferred=*/nullptr,
                                /*verbatim_value_entries=*/std::nullopt);
  ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message;
  using Marked = std::tuple<std::uint32_t, std::uint32_t, std::uint32_t>;
  EXPECT_EQ(decoded.value().cell_metadata, (std::vector<Marked>{Marked{0U, 3U, 1U}}));
}

// A formula cell dropped before any row header takes its pending `BrtCellMeta` with it.
TEST(XlsbSheetLiteralLoad, CellMetaAheadOfADroppedFormulaMarksNoLaterFormula) {
  std::vector<std::uint8_t> body;
  AppendRecord(body, 129, {});  // BrtBeginSheet
  AppendRecord(body, 145, {});  // BrtBeginSheetData
  CellMeta(body, 1);
  FormulaOne(body, 4);  // before any row: dropped
  Row(body, 0);
  FormulaOne(body, 0);
  AppendRecord(body, 146, {});  // BrtEndSheetData
  AppendRecord(body, 130, {});  // BrtEndSheet

  Workbook wb = Workbook::create();
  std::deque<std::string> text_storage;
  std::uint32_t undecoded = 0;
  auto decoded = DecodeSheetBin(body, 0, wb, {}, {}, {}, text_storage, {wb.sheet(0).name()}, {}, {}, {}, &undecoded,
                                /*rich_errors=*/nullptr, /*deferred=*/nullptr,
                                /*verbatim_value_entries=*/std::nullopt);
  ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message;
  EXPECT_TRUE(decoded.value().cell_metadata.empty());
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
