// What a save writes for `<cellXfs>`, against Excel 365 (Mac, ja-JP UI)
// re-saving the same files: which entries survive, in which order, and the
// index every cell, customFormat row and column style names.
// Every expectation is transcribed from Excel's re-save of the same input.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/ooxml_writer_cell.h"
#include "io/styles_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "merge_range.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_layout.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io {
namespace {

using Bytes = std::vector<std::uint8_t>;
using Lines = std::vector<std::string>;

/// A case's authored file `<dir>/<id>.xlsx` and Excel's `<dir>/<id>_resaved.xlsx`.
struct Case {
  const char* dir;
  const char* id;
};

std::string CaseName(const ::testing::TestParamInfo<Case>& info) {
  std::string out;
  for (const char ch : std::string(info.param.id)) {
    out.push_back((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') ? ch : '_');
  }
  return out;
}

/// Cases where Formulon matches Excel.
const std::vector<Case>& MatchingCases() {
  static const std::vector<Case> cases = {
      {"cellxfs_compaction", "cx1_D1_dup_both_used"},
      {"cellxfs_compaction", "cx1_D3_order"},
      {"cellxfs_compaction", "cx1_D4_row_no_custom"},
      {"cellxfs_compaction", "cx1_D5_second_sheet"},
      {"cellxfs_compaction", "cx1_D6_hidden_sheet"},
      {"cellxfs_compaction", "cx1_D7_dup_of_xf0"},
      {"cellxfs_compaction", "cx1_D8_dup_later_used_only"},
      {"cellxfs_compaction", "cx1_D9_col_and_row"},
      {"cellxfs_compaction", "cx1_D11_dup_position"},
      {"cellxfs_compaction", "cx1_D12_lone_lacks_apply"},
      {"cellxfs_compaction", "cx1_D13_dup_position_late_first_use"},
      {"cellxfs_compaction", "mg1_M2_merge_on_xf0"},
      {"cellxfs_compaction", "mg1_M3_in_and_out"},
      {"cellxfs_compaction", "mg1_M5_two_merge_dups"},
      {"cellxfs_compaction", "mg1_M6_merge_dup_of_plain"},
      {"cellxfs_compaction", "mg1_M7_merge_first"},
      {"cellxfs_compaction", "mg1_M8_merge_dup_of_xf0"},
      {"cellxfs_compaction", "mg1_M9_two_merge_variants_order"},
      {"cellxfs_compaction", "mg2_s_merge"},
      {"cell_style_save", "cs1_C0_none"},
      {"cell_style_save", "cs1_C1_all_blank"},
      {"cell_style_save", "cs1_C2_all_valued"},
      {"cell_style_save", "cs1_C3_partial"},
      {"cell_style_save", "cs1_C4_row_only"},
      {"cell_style_save", "cs1_C5_col_only"},
  };
  return cases;
}

std::string FixturePath(const Case& c, const std::string& suffix) {
  return std::string(FORMULON_FIXTURES_DIR) + "/" + c.dir + "/" + c.id + suffix;
}

std::unique_ptr<Workbook> LoadXlsxBytes(const Bytes& bytes, const std::string& what) {
  auto read = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  if (!read) {
    ADD_FAILURE() << "read_ooxml " << what << ": " << read.error().message();
    return nullptr;
  }
  auto wb = std::make_unique<Workbook>(std::move(read.value().workbook));
  wb->set_excel_profile(mac_365_ja_jp_profile());
  return wb;
}

std::unique_ptr<Workbook> LoadAuthored(const Case& c) {
  return LoadXlsxBytes(test::read_file_bytes(FixturePath(c, ".xlsx")), c.id);
}

bool SaveXlsx(const Workbook& wb, Bytes* out) {
  auto saved = write_ooxml(wb);
  if (!saved) {
    ADD_FAILURE() << "write_ooxml: " << saved.error().message();
    return false;
  }
  *out = std::move(saved.value());
  return true;
}

/// Part `name` of the package as text; empty when absent.
std::string PartText(const Bytes& pkg, const std::string& name) {
  std::string text;
  (void)test::extract_part(test::span_of(pkg), name, &text);
  return text;
}

pugi::xml_node LoadRoot(pugi::xml_document& doc, const std::string& xml, const char* root) {
  if (!doc.load_buffer(xml.data(), xml.size())) {
    ADD_FAILURE() << root << " does not parse";
  }
  return doc.child(root);
}

/// Each `<cellXfs>` entry as "numFmtId=N style=<name of its parent cellStyle>".
Lines CellXfLines(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node root = LoadRoot(doc, PartText(pkg, "xl/styles.xml"), "styleSheet");
  Lines out;
  for (const pugi::xml_node xf : root.child("cellXfs").children("xf")) {
    std::string style = "(none)";
    for (const pugi::xml_node cs : root.child("cellStyles").children("cellStyle")) {
      if (cs.attribute("xfId").as_uint() == xf.attribute("xfId").as_uint()) {
        style = cs.attribute("name").value();
        break;
      }
    }
    out.push_back("numFmtId=" + std::string(xf.attribute("numFmtId").value()) + " style=" + style);
  }
  return out;
}

/// Every `s` / `style` the worksheets write, as "<part> cell A1 s=N", "<part> row 5 s=N customFormat=1",
/// "<part> col 3-4 style=N".
Lines SheetRefLines(const Bytes& pkg) {
  Lines out;
  for (const char* part : {"xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"}) {
    const std::string xml = PartText(pkg, part);
    if (xml.empty()) {
      continue;
    }
    pugi::xml_document doc;
    const pugi::xml_node ws = LoadRoot(doc, xml, "worksheet");
    const std::string p = std::string(part).substr(14);
    for (const pugi::xml_node col : ws.child("cols").children("col")) {
      out.push_back(p + " col " + col.attribute("min").value() + "-" + col.attribute("max").value() +
                    " style=" + col.attribute("style").value());
    }
    for (const pugi::xml_node row : ws.child("sheetData").children("row")) {
      if (!row.attribute("s").empty() || row.attribute("customFormat").as_bool()) {
        out.push_back(p + " row " + row.attribute("r").value() + " s=" + row.attribute("s").value() +
                      " customFormat=" + row.attribute("customFormat").value());
      }
      for (const pugi::xml_node c : row.children("c")) {
        out.push_back(p + " cell " + c.attribute("r").value() + " s=" + c.attribute("s").value());
      }
    }
  }
  return out;
}

// Record types read from styles.bin and the sheet parts.
constexpr std::uint16_t kRowHdr = 0;
constexpr std::uint16_t kXf = 47;
constexpr std::uint16_t kColInfo = 60;
constexpr std::uint16_t kCellRString = 62;
constexpr std::uint16_t kBeginCellXfs = 617;
constexpr std::uint16_t kEndCellXfs = 618;

template <typename Fn>
void ForEachRecord(const std::string& part, Fn&& fn) {
  ByteSpan cursor{reinterpret_cast<const std::uint8_t*>(part.data()), part.size()};
  while (cursor.size > 0U) {
    auto rec = xlsb::read_record(cursor);
    if (!rec) {
      ADD_FAILURE() << "record: " << rec.error().message();
      return;
    }
    fn(rec.value().type, rec.value().payload);
  }
}

/// Each BrtXF of the cell table as "numFmt=N parent=P".
Lines XlsbCellXfLines(const Bytes& pkg) {
  Lines out;
  bool in_cell_xfs = false;
  ForEachRecord(PartText(pkg, "xl/styles.bin"), [&](std::uint16_t type, ByteSpan payload) {
    if (type == kBeginCellXfs || type == kEndCellXfs) {
      in_cell_xfs = type == kBeginCellXfs;
    } else if (type == kXf && in_cell_xfs && payload.size >= 4U) {
      out.push_back("numFmt=" + std::to_string(payload.data[2] | (payload.data[3] << 8)) +
                    " parent=" + std::to_string(payload.data[0] | (payload.data[1] << 8)));
    }
  });
  return out;
}

/// Every ixfe the sheet parts write: custom-format rows, cells and column infos.
Lines XlsbSheetRefLines(const Bytes& pkg) {
  Lines out;
  for (const char* part : {"xl/worksheets/sheet1.bin", "xl/worksheets/sheet2.bin"}) {
    const std::string p = std::string(part).substr(14);
    std::uint32_t row = 0;
    ForEachRecord(PartText(pkg, part), [&](std::uint16_t type, ByteSpan payload) {
      if (type == kRowHdr && payload.size >= 12U) {
        row = xlsb::load_u32(payload.data);
        if ((payload.data[11] & 0x40U) != 0U) {
          out.push_back(p + " row " + std::to_string(row + 1U) +
                        " ixfe=" + std::to_string(xlsb::load_u32(payload.data + 4)));
        }
      } else if (((type >= 1U && type <= 11U) || type == kCellRString) && payload.size >= 8U) {
        out.push_back(p + " cell r" + std::to_string(row + 1U) + " c" + std::to_string(xlsb::load_u32(payload.data)) +
                      " ixfe=" + std::to_string(xlsb::load_u32(payload.data + 4) & 0xFFFFFFU));
      } else if (type == kColInfo && payload.size >= 16U) {
        out.push_back(p + " col " + std::to_string(xlsb::load_u32(payload.data)) + "-" +
                      std::to_string(xlsb::load_u32(payload.data + 4)) +
                      " ixfe=" + std::to_string(xlsb::load_u32(payload.data + 12)));
      }
    });
  }
  return out;
}

bool SaveXlsb(const Workbook& wb, Bytes* out) {
  auto saved = xlsb::write_xlsb(wb);
  if (!saved) {
    ADD_FAILURE() << "write_xlsb: " << saved.error().message();
    return false;
  }
  *out = std::move(saved.value());
  return true;
}

std::unique_ptr<Workbook> LoadXlsbBytes(const Bytes& bytes, const std::string& what) {
  auto read = xlsb::read_xlsb(ByteSpan{bytes.data(), bytes.size()});
  if (!read) {
    ADD_FAILURE() << "read_xlsb " << what << ": " << read.error().message();
    return nullptr;
  }
  auto wb = std::make_unique<Workbook>(std::move(read.value().workbook));
  wb->set_excel_profile(mac_365_ja_jp_profile());
  return wb;
}

class CellXfsCompactionGolden : public ::testing::TestWithParam<Case> {
 protected:
  std::string Msg() const { return std::string("case ") + GetParam().id + " (left: Excel, right: Formulon)"; }
};

TEST_P(CellXfsCompactionGolden, CellXfsMatchExcel) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(CellXfLines(excel), CellXfLines(ours)) << Msg();
}

TEST_P(CellXfsCompactionGolden, SheetStyleIndicesMatchExcel) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(SheetRefLines(excel), SheetRefLines(ours)) << Msg();
}

TEST_P(CellXfsCompactionGolden, XlsxSaveIsIdempotent) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes first;
  ASSERT_TRUE(SaveXlsx(*wb, &first));
  const auto reloaded = LoadXlsxBytes(first, "first save");
  ASSERT_TRUE(reloaded);
  Bytes second;
  ASSERT_TRUE(SaveXlsx(*reloaded, &second));
  EXPECT_EQ(PartText(first, "xl/styles.xml"), PartText(second, "xl/styles.xml")) << Msg();
  EXPECT_EQ(SheetRefLines(first), SheetRefLines(second)) << Msg();
}

TEST_P(CellXfsCompactionGolden, SaveLeavesTheModelUnchanged) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  const std::string before = write_styles(wb->styles());
  Bytes before_sheets;
  ASSERT_TRUE(SaveXlsx(*wb, &before_sheets));
  Bytes saved;
  ASSERT_TRUE(SaveXlsx(*wb, &saved));
  EXPECT_EQ(write_styles(wb->styles()), before) << Msg();
  EXPECT_EQ(SheetRefLines(before_sheets), SheetRefLines(saved)) << Msg();
  auto xlsb = xlsb::write_xlsb(*wb);
  ASSERT_TRUE(xlsb) << xlsb.error().message();
  EXPECT_EQ(write_styles(wb->styles()), before) << Msg() << " after xlsb save";
}

// An .xlsx book saved as .xlsb writes styles.bin from the model, so its cell
// formats compact as in the .xlsx save; Excel's .xlsb of the same book is the
// expectation.
TEST_P(CellXfsCompactionGolden, XlsbFromXlsxMatchesExcel) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsb"));
  EXPECT_EQ(XlsbCellXfLines(excel), XlsbCellXfLines(ours)) << Msg();
  EXPECT_EQ(XlsbSheetRefLines(excel), XlsbSheetRefLines(ours)) << Msg();
}

// Excel's own .xlsb saved unedited keeps its styles.bin and every ixfe as loaded.
TEST_P(CellXfsCompactionGolden, UneditedXlsbKeepsItsStylesPart) {
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsb"));
  const auto wb = LoadXlsbBytes(excel, GetParam().id);
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  EXPECT_EQ(PartText(excel, "xl/styles.bin"), PartText(ours, "xl/styles.bin")) << Msg();
  EXPECT_EQ(XlsbSheetRefLines(excel), XlsbSheetRefLines(ours)) << Msg();
}

INSTANTIATE_TEST_SUITE_P(Cases, CellXfsCompactionGolden, ::testing::ValuesIn(MatchingCases()), CaseName);

// A cell xf equal to xf 0 counts as xf 0 in an .xlsx save: a blank cell or a customFormat row carrying only it is not
// written and leaves the used range, and a column keeps its width without the style. B4, B5 (a bare and an `s="0"`
// blank) and B7 (a blank on a distinct xf, kept) are the controls.
const std::vector<Case>& XfCollapseCases() {
  static const std::vector<Case> cases = {
      {"xfcollapse", "xc_B1_blank_cell_dup_xf0"},      {"xfcollapse", "xc_B2_row_custom_dup_xf0"},
      {"xfcollapse", "xc_B3_col_style_dup_xf0"},       {"xfcollapse", "xc_B4_bare_blank_cell"},
      {"xfcollapse", "xc_B5_blank_cell_s0"},           {"xfcollapse", "xc_B6_col_style_dup_xf0_nowidth"},
      {"xfcollapse", "xc_B7_blank_cell_styled_kept"},  {"xfcollapse", "xc_H1_row_run_blank_dup_xf0"},
      {"xfcollapse", "xc_H1b_row_run_values_dup_xf0"}, {"xfcollapse", "xc_H1c_row_run_values_s0"},
      {"xfcollapse", "xc_H2_col_run_blank_dup_xf0"},   {"xfcollapse", "xc_H2b_col_run_values_dup_xf0"},
  };
  return cases;
}

std::string DimensionRef(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node ws = LoadRoot(doc, PartText(pkg, "xl/worksheets/sheet1.xml"), "worksheet");
  return ws.child("dimension").attribute("ref").value();
}

/// Each `<col>` as "min-max width=W" (the style is in SheetRefLines).
Lines ColWidthLines(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node ws = LoadRoot(doc, PartText(pkg, "xl/worksheets/sheet1.xml"), "worksheet");
  Lines out;
  for (const pugi::xml_node col : ws.child("cols").children("col")) {
    out.push_back(std::string(col.attribute("min").value()) + "-" + col.attribute("max").value() +
                  " width=" + col.attribute("width").value());
  }
  return out;
}

/// Sheet 1's used range and written cells, as "dim A1:D20" followed by "A1", "B1", ... in sheet order.
Lines XlsxUsedCells(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node ws = LoadRoot(doc, PartText(pkg, "xl/worksheets/sheet1.xml"), "worksheet");
  Lines out{"dim " + std::string(ws.child("dimension").attribute("ref").value())};
  for (const pugi::xml_node row : ws.child("sheetData").children("row")) {
    for (const pugi::xml_node c : row.children("c")) {
      out.emplace_back(c.attribute("r").value());
    }
  }
  return out;
}

/// `XlsxUsedCells` read from BrtWsDim and the cell records of sheet1.bin; a one-cell box is written as one ref.
Lines XlsbUsedCells(const Bytes& pkg) {
  Lines out;
  std::uint32_t row = 0;
  ForEachRecord(PartText(pkg, "xl/worksheets/sheet1.bin"), [&](std::uint16_t type, ByteSpan payload) {
    if (type == static_cast<std::uint16_t>(xlsb::XlsbRecordType::BrtWsDim) && payload.size >= 16U) {
      const std::string first = a1::encode_a1(xlsb::load_u32(payload.data), xlsb::load_u32(payload.data + 8));
      const std::string last = a1::encode_a1(xlsb::load_u32(payload.data + 4), xlsb::load_u32(payload.data + 12));
      out.push_back("dim " + (first == last ? first : first + ":" + last));
    } else if (type == kRowHdr && payload.size >= 4U) {
      row = xlsb::load_u32(payload.data);
    } else if (((type >= 1U && type <= 11U) || type == kCellRString) && payload.size >= 4U) {
      out.push_back(a1::encode_a1(row, xlsb::load_u32(payload.data)));
    }
  });
  return out;
}

/// Sheet 1's written rows, as "row 8" or, with a row style, "row 8 style=N" (`customFormat`, with `s` or 0).
Lines XlsxRowLines(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node ws = LoadRoot(doc, PartText(pkg, "xl/worksheets/sheet1.xml"), "worksheet");
  Lines out;
  for (const pugi::xml_node row : ws.child("sheetData").children("row")) {
    std::string line = std::string("row ") + row.attribute("r").value();
    if (row.attribute("customFormat").as_bool()) {
      line += " style=" + std::to_string(row.attribute("s").as_uint());
    }
    out.push_back(line);
  }
  return out;
}

/// `XlsxRowLines` read from sheet1.bin's BrtRowHdr: the style is iStyleRef where fGhostDirty is set.
Lines XlsbRowLines(const Bytes& pkg) {
  Lines out;
  ForEachRecord(PartText(pkg, "xl/worksheets/sheet1.bin"), [&](std::uint16_t type, ByteSpan payload) {
    if (type == kRowHdr && payload.size >= 12U) {
      std::string line = "row " + std::to_string(xlsb::load_u32(payload.data) + 1U);
      if ((payload.data[11] & 0x40U) != 0U) {
        line += " style=" + std::to_string(xlsb::load_u32(payload.data + 4));
      }
      out.push_back(line);
    }
  });
  return out;
}

class XfCollapseGolden : public ::testing::TestWithParam<Case> {
 protected:
  std::string Msg() const { return std::string("case ") + GetParam().id + " (left: Excel, right: Formulon)"; }
};

TEST_P(XfCollapseGolden, XlsxMatchesExcel) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(CellXfLines(excel), CellXfLines(ours)) << Msg();
  EXPECT_EQ(SheetRefLines(excel), SheetRefLines(ours)) << Msg();
  EXPECT_EQ(DimensionRef(excel), DimensionRef(ours)) << Msg();
  EXPECT_EQ(ColWidthLines(excel), ColWidthLines(ours)) << Msg();
}

TEST_P(XfCollapseGolden, XlsxSaveIsIdempotent) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes first;
  ASSERT_TRUE(SaveXlsx(*wb, &first));
  const auto reloaded = LoadXlsxBytes(first, "first save");
  ASSERT_TRUE(reloaded);
  Bytes second;
  ASSERT_TRUE(SaveXlsx(*reloaded, &second));
  EXPECT_EQ(PartText(first, "xl/styles.xml"), PartText(second, "xl/styles.xml")) << Msg();
  EXPECT_EQ(SheetRefLines(first), SheetRefLines(second)) << Msg();
  EXPECT_EQ(DimensionRef(first), DimensionRef(second)) << Msg();
}

// Excel writes the same cells and used range to both containers, so its .xlsx is the expectation for the .xlsb save
// too: a blank cell or run whose xf equals xf 0 is not written and leaves BrtWsDim.
TEST_P(XfCollapseGolden, XlsbWritesTheCellsOfExcelsXlsx) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(XlsxUsedCells(excel), XlsbUsedCells(ours)) << Msg();
}

// The row headers follow the .xlsx rows: a row whose only override is a style equal to xf 0 is not written.
TEST_P(XfCollapseGolden, XlsbWritesTheRowsOfExcelsXlsx) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(XlsxRowLines(excel), XlsbRowLines(ours)) << Msg();
}

INSTANTIATE_TEST_SUITE_P(Cases, XfCollapseGolden, ::testing::ValuesIn(XfCollapseCases()), CaseName);

// A style equal to xf 0 on one axis crossing a real style on the other: a row keeps customFormat without `s` (R1,
// R2), a column drops its style (C1, C2), and an `s="0"` or equal-to-xf-0 blank cell stays as a bare `<c>` (X1-X3).
const std::vector<Case>& XfCrossCases() {
  static const std::vector<Case> cases = {
      {"xfcollapse", "xc_R1_row_dup_xf0_col_styled"}, {"xfcollapse", "xc_R2_row_s0_col_styled"},
      {"xfcollapse", "xc_C1_col_dup_xf0_row_styled"}, {"xfcollapse", "xc_C2_col_s0_row_styled"},
      {"xfcollapse", "xc_X1_blank_s0_col_styled"},    {"xfcollapse", "xc_X2_blank_dup_xf0_col_styled"},
      {"xfcollapse", "xc_X3_blank_s0_row_styled"},
  };
  return cases;
}

class XfCrossGolden : public XfCollapseGolden {};

TEST_P(XfCrossGolden, XlsxMatchesExcel) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(CellXfLines(excel), CellXfLines(ours)) << Msg();
  EXPECT_EQ(SheetRefLines(excel), SheetRefLines(ours)) << Msg();
  EXPECT_EQ(DimensionRef(excel), DimensionRef(ours)) << Msg();
}

TEST_P(XfCrossGolden, XlsbMatchesExcel) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  const Bytes excel = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsb"));
  EXPECT_EQ(XlsbCellXfLines(excel), XlsbCellXfLines(ours)) << Msg();
  EXPECT_EQ(XlsbSheetRefLines(excel), XlsbSheetRefLines(ours)) << Msg();
}

// Excel's own .xlsb row headers and cells, which state the same rows as its .xlsx: a style equal to xf 0 under a
// crossing style keeps fGhostDirty with iStyleRef 0.
TEST_P(XfCrossGolden, XlsbRowsAndCellsMatchExcelsXlsb) {
  const auto wb = LoadAuthored(GetParam());
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  const Bytes excel_xlsb = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsb"));
  const Bytes excel_xlsx = test::read_file_bytes(FixturePath(GetParam(), "_resaved.xlsx"));
  EXPECT_EQ(XlsxRowLines(excel_xlsx), XlsbRowLines(excel_xlsb)) << Msg();
  EXPECT_EQ(XlsbRowLines(excel_xlsb), XlsbRowLines(ours)) << Msg();
  EXPECT_EQ(XlsbUsedCells(excel_xlsb), XlsbUsedCells(ours)) << Msg();
}

INSTANTIATE_TEST_SUITE_P(Cases, XfCrossGolden, ::testing::ValuesIn(XfCrossCases()), CaseName);

// Excel recomputes the apply flags on save, so two cell xfs that differ only in
// applyNumberFormat collapse there, and Formulon collapses them the same way.
TEST(CellXfsCompactionGoldenApplyFlags, CellXfsDifferingOnlyInApplyFlagsCollapse) {
  for (const char* id : {"cx1_D2_dup_apply_differs", "cx1_D10_dup_first_lacks_apply"}) {
    const Case c{"cellxfs_compaction", id};
    const auto wb = LoadAuthored(c);
    ASSERT_TRUE(wb);
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours));
    const Bytes excel = test::read_file_bytes(FixturePath(c, "_resaved.xlsx"));
    EXPECT_EQ(CellXfLines(excel), (Lines{"numFmtId=0 style=標準", "numFmtId=3 style=標準"})) << id;
    EXPECT_EQ(CellXfLines(excel), CellXfLines(ours)) << id;
    EXPECT_EQ(SheetRefLines(excel), SheetRefLines(ours)) << id;
  }
}

// Excel's .xlsb of a pivot table with merged item labels, renumbered by Excel
// itself on resave, still passes through unedited: its styles.bin is kept.
TEST(CellXfsCompactionGoldenXlsb, UneditedExcelXlsbWithMergedEntriesKeepsItsStylesPart) {
  const Bytes excel = test::read_file_bytes(FixturePath({"cellxfs_compaction", "mg2_B14_merge_items_b"}, ".xlsb"));
  const auto wb = LoadXlsbBytes(excel, "B14");
  ASSERT_TRUE(wb);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  EXPECT_EQ(PartText(excel, "xl/styles.bin"), PartText(ours, "xl/styles.bin"));
  EXPECT_EQ(XlsbSheetRefLines(excel), XlsbSheetRefLines(ours));
}

// A loaded .xlsb whose styles changed writes styles.bin from the model and
// compacts: a cell xf added and never used is dropped again.
TEST(CellXfsCompactionGoldenXlsb, EditedXlsbStylesCompact) {
  const Case c{"cellxfs_compaction", "cx1_D3_order"};
  const Bytes excel = test::read_file_bytes(FixturePath(c, "_resaved.xlsb"));
  const auto wb = LoadXlsbBytes(excel, c.id);
  ASSERT_TRUE(wb);
  CellXf unused;
  unused.num_fmt_id = 10U;
  unused.apply_number_format = true;
  wb->mutable_styles().cell_xfs.push_back(unused);
  Bytes ours;
  ASSERT_TRUE(SaveXlsb(*wb, &ours));
  EXPECT_EQ(XlsbCellXfLines(excel), XlsbCellXfLines(ours));
  EXPECT_EQ(XlsbSheetRefLines(excel), XlsbSheetRefLines(ours));
}

// Every member of a merged range is written, whether the model stores it or not, with the merged entry of the xf
// it shows; a stored member keeps its own xf. Each case is a sheet Excel re-saved: the source's row 20/22 cells and
// merge list go into the M2 book (its styles give xf k number format k), and the expectation is Excel's saved
// used range, row 20+ cells with each one's number format, and `<cellXfs>` number formats in order.
struct MergeMemberCase {
  const char* id;
  const char* rows;
  const char* merges;
  const char* dim;
  Lines cells;
  std::vector<unsigned> cell_xfs;
};

const std::vector<MergeMemberCase>& MergeMemberCases() {
  static const std::vector<MergeMemberCase> cases = {
      {"no_cells",
       R"(<row r="20"><c r="D20" s="3"><v>1</v></c></row>)",
       R"(<mergeCell ref="A22:B22"/>)",
       "A1:D22",
       {"D20 numFmt=3", "A22 numFmt=0", "B22 numFmt=0"},
       {0, 3, 0}},
      {"anchor_only",
       R"(<row r="20"><c r="A20" s="5"><v>1</v></c><c r="D20" s="3"><v>1</v></c></row>)",
       R"(<mergeCell ref="A20:B20"/>)",
       "A1:D20",
       {"A20 numFmt=5", "B20 numFmt=0", "D20 numFmt=3"},
       {0, 3, 5, 0}},
      {"second_only",
       R"(<row r="20"><c r="B20" s="5"/><c r="D20" s="3"><v>1</v></c></row>)",
       R"(<mergeCell ref="A20:B20"/>)",
       "A1:D20",
       {"A20 numFmt=0", "B20 numFmt=5", "D20 numFmt=3"},
       {0, 3, 0, 5}},
      {"list_order_reversed",
       R"(<row r="20"><c r="A20" s="5"><v>1</v></c><c r="B20" s="5"/><c r="D20" s="3"><v>1</v></c><c r="E20" s="3"/></row>)",
       R"(<mergeCell ref="D20:E20"/><mergeCell ref="A20:B20"/>)",
       "A1:E20",
       {"A20 numFmt=5", "B20 numFmt=5", "D20 numFmt=3", "E20 numFmt=3"},
       {0, 3, 5}},
      {"list_order_rows",
       R"(<row r="20"><c r="D20" s="3"><v>1</v></c><c r="E20" s="3"/></row><row r="22"><c r="A22" s="5"><v>1</v></c><c r="B22" s="5"/></row>)",
       R"(<mergeCell ref="A22:B22"/><mergeCell ref="D20:E20"/>)",
       "A1:E22",
       {"D20 numFmt=3", "E20 numFmt=3", "A22 numFmt=5", "B22 numFmt=5"},
       {0, 5, 3}},
      {"list_order_reversed_absent",
       R"(<row r="20"><c r="A20" s="5"><v>1</v></c><c r="D20" s="3"><v>1</v></c></row>)",
       R"(<mergeCell ref="D20:E20"/><mergeCell ref="A20:B20"/>)",
       "A1:E20",
       {"A20 numFmt=5", "B20 numFmt=0", "D20 numFmt=3", "E20 numFmt=0"},
       {0, 3, 0, 5}},
  };
  return cases;
}

/// The M2 book with its row 20 and merge list replaced by `c`'s.
std::unique_ptr<Workbook> LoadMergeMemberCase(const MergeMemberCase& c) {
  const Bytes base = test::read_file_bytes(FixturePath({"cellxfs_compaction", "mg1_M2_merge_on_xf0"}, ".xlsx"));
  std::string sheet = PartText(base, "xl/worksheets/sheet1.xml");
  const std::size_t row_at = sheet.find("<row r=\"20\">");
  const std::size_t row_end = sheet.find("</sheetData>");
  const std::size_t merges_at = sheet.find("<mergeCell ");
  const std::size_t merges_end = sheet.find("</mergeCells>");
  if (row_at == std::string::npos || row_end == std::string::npos || merges_at == std::string::npos ||
      merges_end == std::string::npos) {
    ADD_FAILURE() << "M2 sheet1.xml lacks row 20 or its merge list";
    return nullptr;
  }
  sheet = sheet.substr(0, row_at) + c.rows + sheet.substr(row_end, merges_at - row_end) + c.merges +
          sheet.substr(merges_end);
  return LoadXlsxBytes(test::replace_part(test::span_of(base), "xl/worksheets/sheet1.xml", sheet), c.id);
}

std::vector<unsigned> XlsxCellXfNumFmts(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node root = LoadRoot(doc, PartText(pkg, "xl/styles.xml"), "styleSheet");
  std::vector<unsigned> out;
  for (const pugi::xml_node xf : root.child("cellXfs").children("xf")) {
    out.push_back(xf.attribute("numFmtId").as_uint());
  }
  return out;
}

std::vector<unsigned> XlsbCellXfNumFmts(const Bytes& pkg) {
  std::vector<unsigned> out;
  bool in_cell_xfs = false;
  ForEachRecord(PartText(pkg, "xl/styles.bin"), [&](std::uint16_t type, ByteSpan payload) {
    if (type == kBeginCellXfs || type == kEndCellXfs) {
      in_cell_xfs = type == kBeginCellXfs;
    } else if (type == kXf && in_cell_xfs && payload.size >= 4U) {
      out.push_back(static_cast<unsigned>(payload.data[2] | (payload.data[3] << 8)));
    }
  });
  return out;
}

std::string NumFmtLine(const std::string& ref, std::uint32_t xf, const std::vector<unsigned>& num_fmts) {
  return ref + " numFmt=" + (xf < num_fmts.size() ? std::to_string(num_fmts[xf]) : "out-of-range");
}

/// The cells of rows 20 and below as "A20 numFmt=N", in sheet order.
Lines XlsxMemberCells(const Bytes& pkg) {
  const std::vector<unsigned> num_fmts = XlsxCellXfNumFmts(pkg);
  pugi::xml_document doc;
  const pugi::xml_node ws = LoadRoot(doc, PartText(pkg, "xl/worksheets/sheet1.xml"), "worksheet");
  Lines out;
  for (const pugi::xml_node row : ws.child("sheetData").children("row")) {
    if (row.attribute("r").as_uint() < 20U) {
      continue;
    }
    for (const pugi::xml_node c : row.children("c")) {
      out.push_back(NumFmtLine(c.attribute("r").value(), c.attribute("s").as_uint(), num_fmts));
    }
  }
  return out;
}

/// `XlsxMemberCells` read from sheet1.bin.
Lines XlsbMemberCells(const Bytes& pkg) {
  const std::vector<unsigned> num_fmts = XlsbCellXfNumFmts(pkg);
  Lines out;
  std::uint32_t row = 0;
  ForEachRecord(PartText(pkg, "xl/worksheets/sheet1.bin"), [&](std::uint16_t type, ByteSpan payload) {
    if (type == kRowHdr && payload.size >= 4U) {
      row = xlsb::load_u32(payload.data);
    } else if (((type >= 1U && type <= 11U) || type == kCellRString) && payload.size >= 8U && row >= 19U) {
      out.push_back(NumFmtLine(a1::encode_a1(row, xlsb::load_u32(payload.data)),
                               xlsb::load_u32(payload.data + 4) & 0xFFFFFFU, num_fmts));
    }
  });
  return out;
}

TEST(CellXfsCompactionGoldenMergeMembers, XlsxWritesEveryMemberOfEveryMerge) {
  for (const MergeMemberCase& c : MergeMemberCases()) {
    const auto wb = LoadMergeMemberCase(c);
    ASSERT_TRUE(wb) << c.id;
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << c.id;
    EXPECT_EQ(c.dim, DimensionRef(ours)) << c.id;
    EXPECT_EQ(c.cells, XlsxMemberCells(ours)) << c.id;
    EXPECT_EQ(c.cell_xfs, XlsxCellXfNumFmts(ours)) << c.id;
  }
}

TEST(CellXfsCompactionGoldenMergeMembers, XlsbWritesEveryMemberOfEveryMerge) {
  for (const MergeMemberCase& c : MergeMemberCases()) {
    const auto wb = LoadMergeMemberCase(c);
    ASSERT_TRUE(wb) << c.id;
    Bytes ours;
    ASSERT_TRUE(SaveXlsb(*wb, &ours)) << c.id;
    const Lines used = XlsbUsedCells(ours);
    ASSERT_FALSE(used.empty()) << c.id;
    EXPECT_EQ("dim " + std::string(c.dim), used.front()) << c.id;
    EXPECT_EQ(c.cells, XlsbMemberCells(ours)) << c.id;
    EXPECT_EQ(c.cell_xfs, XlsbCellXfNumFmts(ours)) << c.id;
  }
}

/// A new book whose first sheet holds 1 at D20 and the single merge `merge`.
std::unique_ptr<Workbook> BookWithMerge(const MergeRange& merge) {
  auto wb = std::make_unique<Workbook>(Workbook::create());
  wb->set_excel_profile(mac_365_ja_jp_profile());
  Sheet& sheet = wb->sheet(0);
  sheet.set_cell_value(19, 3, Value::number(1.0));
  sheet.mutable_merges() = {merge};
  return wb;
}

/// `<dimension ref>` read from the sheet XML text, without parsing the document.
std::string DimensionRefText(const std::string& sheet_xml) {
  const std::string open = "<dimension ref=\"";
  const std::size_t at = sheet_xml.find(open);
  if (at == std::string::npos) {
    return "";
  }
  const std::size_t first = at + open.size();
  return sheet_xml.substr(first, sheet_xml.find('"', first) - first);
}

/// Records of `type` in sheet1.bin, and of those that are cells, the ones in column `col`.
struct XlsbRecordCount {
  std::size_t records = 0;
  std::size_t cells_in_col = 0;
};

XlsbRecordCount XlsbCount(const Bytes& pkg, std::uint16_t type, std::uint32_t col) {
  XlsbRecordCount out;
  ForEachRecord(PartText(pkg, "xl/worksheets/sheet1.bin"), [&](std::uint16_t t, ByteSpan payload) {
    out.records += t == type ? 1U : 0U;
    if (((t >= 1U && t <= 11U) || t == kCellRString) && payload.size >= 4U && xlsb::load_u32(payload.data) == col) {
      ++out.cells_in_col;
    }
  });
  return out;
}

std::size_t CountOf(const std::string& text, const std::string& needle) {
  std::size_t count = 0;
  for (std::size_t at = text.find(needle); at != std::string::npos; at = text.find(needle, at + needle.size())) {
    ++count;
  }
  return count;
}

// A merge one row short of a whole column writes all 1,048,575 members and widens the used range over them.
TEST(CellXfsCompactionGoldenMergeMembers, ColumnMergeOneShortOfTheAxisWritesEveryMember) {
  const auto wb = BookWithMerge(MergeRange{0, 0, Sheet::kMaxRows - 2U, 0});
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  const std::string sheet = PartText(ours, "xl/worksheets/sheet1.xml");
  EXPECT_EQ("A1:D1048575", DimensionRefText(sheet));
  EXPECT_NE(std::string::npos, sheet.find("<c r=\"A1048575\" s=\""));
  EXPECT_EQ(1048575U, CountOf(sheet, "<c r=\"A"));
  Bytes xlsb;
  ASSERT_TRUE(SaveXlsb(*wb, &xlsb));
  const Lines used = XlsbUsedCells(xlsb);
  ASSERT_FALSE(used.empty());
  EXPECT_EQ("dim A1:D1048575", used.front());
  const XlsbRecordCount count = XlsbCount(xlsb, static_cast<std::uint16_t>(xlsb::XlsbRecordType::BrtMergeCell), 0U);
  EXPECT_EQ(1U, count.records);
  EXPECT_EQ(1048575U, count.cells_in_col);
}

// A merge one column short of a whole row widens the used range over it.
TEST(CellXfsCompactionGoldenMergeMembers, RowMergeOneShortOfTheAxisWidensTheUsedRange) {
  const auto wb = BookWithMerge(MergeRange{0, 0, 0, Sheet::kMaxCols - 2U});
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  EXPECT_EQ("A1:XFC20", DimensionRefText(PartText(ours, "xl/worksheets/sheet1.xml")));
  Bytes xlsb;
  ASSERT_TRUE(SaveXlsb(*wb, &xlsb));
  const Lines used = XlsbUsedCells(xlsb);
  ASSERT_FALSE(used.empty());
  EXPECT_EQ("dim A1:XFC20", used.front());
}

// A sheet whose merges hold more members together than the measured extent writes its merges without members and
// without widening the used range over them, in both containers; the merge list itself is kept.
TEST(CellXfsCompactionGoldenMergeMembers, MergesPastTheMemberCapWriteNoMembers) {
  const std::vector<MergeRange> cases[] = {
      {MergeRange{0, 0, Sheet::kMaxRows - 2U, Sheet::kMaxCols - 2U}},
      {MergeRange{0, 0, Sheet::kMaxRows - 2U, 15}, MergeRange{0, 17, 1, 17}},
  };
  for (const std::vector<MergeRange>& merges : cases) {
    const std::string what = a1::encode_a1(merges.front().last_row, merges.front().last_col);
    auto wb = BookWithMerge(merges.front());
    wb->sheet(0).mutable_merges() = merges;
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << what;
    const std::string sheet = PartText(ours, "xl/worksheets/sheet1.xml");
    EXPECT_EQ((Lines{"dim D20", "D20"}), XlsxUsedCells(ours)) << what;
    EXPECT_EQ(merges.size(), CountOf(sheet, "<mergeCell ref=")) << what;
    Bytes xlsb;
    ASSERT_TRUE(SaveXlsb(*wb, &xlsb)) << what;
    EXPECT_EQ((Lines{"dim D20", "D20"}), XlsbUsedCells(xlsb)) << what;
    EXPECT_EQ(merges.size(),
              XlsbCount(xlsb, static_cast<std::uint16_t>(xlsb::XlsbRecordType::BrtMergeCell), 0U).records)
        << what;
  }
}

// Column formats covering every column between them leave the used range where the cells put it, however many spans
// the columns are written as; with one column unformatted every formatted span widens it.
TEST(CellXfsCompactionGoldenColumnFormats, ColumnFormatsCoveringEveryColumnTogetherDoNotWidenTheUsedRange) {
  for (const bool gap : {false, true}) {
    auto wb = std::make_unique<Workbook>(Workbook::create_for_profile(mac_365_ja_jp_profile()));
    StylesTable& styles = wb->mutable_styles();
    CellXf xf = styles.cell_xfs.front();
    xf.num_fmt_id = 4U;
    xf.apply_number_format = true;
    styles.cell_xfs.resize(1U);
    styles.cell_xfs.push_back(xf);
    Sheet& sheet = wb->sheet(0);
    sheet.set_cell_value(19, 3, Value::number(1.0));
    std::vector<ColumnLayout>& columns = sheet.mutable_layout().columns;
    for (const auto& [first, last] :
         {std::make_pair(0U, 1U), std::make_pair(2U, 2U), std::make_pair(3U, Sheet::kMaxCols - 1U)}) {
      if (gap && first == 2U) {
        continue;
      }
      ColumnLayout column;
      column.first = first;
      column.last = last;
      column.has_style = true;
      column.style_xf = 1U;
      if (first == 2U) {
        column.width = 20.0;
        column.has_width = true;
        column.custom_width = true;
      }
      columns.push_back(column);
    }
    // Without C, the unformatted column differs from XFD's format.
    const Lines used = gap ? Lines{"dim C20:D20", "D20"} : Lines{"dim D20", "D20"};
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << gap;
    EXPECT_EQ(used, XlsxUsedCells(ours)) << gap;
    Bytes xlsb;
    ASSERT_TRUE(SaveXlsb(*wb, &xlsb)) << gap;
    EXPECT_EQ(used, XlsbUsedCells(xlsb)) << gap;
  }
}

// A column widens the used range when its format differs from column XFD's, an unformatted one included, as Mac Excel
// saves A:M and N:XFD in two formats (A20:M20) and A:M and O:XFD with N unformatted (A20:N20).
TEST(CellXfsCompactionGoldenColumnFormats, ColumnsFormattedUnlikeColumnXfdWidenTheUsedRange) {
  for (const bool gap : {false, true}) {
    auto wb = std::make_unique<Workbook>(Workbook::create_for_profile(mac_365_ja_jp_profile()));
    StylesTable& styles = wb->mutable_styles();
    CellXf xf = styles.cell_xfs.front();
    styles.cell_xfs.resize(1U);
    for (const std::uint16_t num_fmt : {std::uint16_t{4}, std::uint16_t{5}}) {
      xf.num_fmt_id = num_fmt;
      xf.apply_number_format = true;
      styles.cell_xfs.push_back(xf);
    }
    Sheet& sheet = wb->sheet(0);
    sheet.set_cell_value(19, 3, Value::number(1.0));
    std::vector<ColumnLayout>& columns = sheet.mutable_layout().columns;
    ColumnLayout left;
    left.first = 0U;
    left.last = 12U;
    left.has_style = true;
    left.style_xf = 1U;
    columns.push_back(left);
    ColumnLayout right = left;
    right.first = gap ? 14U : 13U;
    right.last = Sheet::kMaxCols - 1U;
    right.style_xf = 2U;
    columns.push_back(right);
    const Lines used = gap ? Lines{"dim A20:N20", "D20"} : Lines{"dim A20:M20", "D20"};
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << gap;
    EXPECT_EQ(used, XlsxUsedCells(ours)) << gap;
    Bytes xlsb;
    ASSERT_TRUE(SaveXlsb(*wb, &xlsb)) << gap;
    EXPECT_EQ(used, XlsbUsedCells(xlsb)) << gap;
  }
}

// A merge spanning whole columns, whole rows or the whole sheet writes no members. Its axis format widens the used
// range over its columns or rows, except a column format spanning every column.
TEST(CellXfsCompactionGoldenMergeMembers, WholeAxisMergeWritesNoMembers) {
  const std::pair<MergeRange, Lines> cases[] = {
      {MergeRange{0, 0, Sheet::kMaxRows - 1U, 0}, Lines{"dim A20:D20", "D20"}},
      {MergeRange{0, 0, 0, Sheet::kMaxCols - 1U}, Lines{"dim D1:D20", "D20"}},
      {MergeRange{0, 0, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U}, Lines{"dim D20", "D20"}},
  };
  for (const auto& [merge, used] : cases) {
    const std::string what =
        a1::encode_a1(merge.first_row, merge.first_col) + ":" + a1::encode_a1(merge.last_row, merge.last_col);
    const auto wb = BookWithMerge(merge);
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << what;
    EXPECT_EQ(used, XlsxUsedCells(ours)) << what;
    Bytes xlsb;
    ASSERT_TRUE(SaveXlsb(*wb, &xlsb)) << what;
    EXPECT_EQ(used, XlsbUsedCells(xlsb)) << what;
  }
}

// A merge spanning a whole axis formats that axis with the merged entry of xf 0: every column of a whole-column merge
// (the whole sheet included) without a style of its own, at the sheet default width, and every row of a whole-row
// merge without one, as a customFormat row. An axis with a style keeps it. Each case is a sheet Excel re-saved: a
// ja-JP book whose xf k has number format k and xf 13 a fill, holding D20 of xf 3, the merge and the case's setup.
struct AxisMergeCase {
  const char* id;
  MergeRange merge;
  void (*setup)(Sheet&);
  const char* dim;
  Lines xlsx_refs;
  Lines xlsb_refs;
  Lines cell_xfs;
};

constexpr MergeRange kColumnA{0, 0, Sheet::kMaxRows - 1U, 0};
constexpr MergeRange kRow1{0, 0, 0, Sheet::kMaxCols - 1U};
constexpr MergeRange kWholeSheet{0, 0, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U};

const std::vector<AxisMergeCase>& AxisMergeCases() {
  static const std::vector<AxisMergeCase> cases = {
      {"K1",
       kColumnA,
       [](Sheet&) {},
       "A20:D20",
       {"sheet1.xml col 1-1 style=2", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin col 0-0 ixfe=2", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=0 fill=none"}},
      {"AC3",
       kColumnA,
       [](Sheet& sheet) { sheet.set_cell_xf_index(0, 0, 3U); },
       "A1:D20",
       {"sheet1.xml col 1-1 style=3", "sheet1.xml cell A1 s=2", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin col 0-0 ixfe=3", "sheet1.bin cell r1 c0 ixfe=2", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=3 fill=none", "numFmt=0 fill=none"}},
      {"AR3",
       kRow1,
       [](Sheet& sheet) { sheet.set_cell_xf_index(0, 0, 3U); },
       "A1:D20",
       {"sheet1.xml row 1 s=3 customFormat=1", "sheet1.xml cell A1 s=2", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin row 1 ixfe=3", "sheet1.bin cell r1 c0 ixfe=2", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=3 fill=none", "numFmt=0 fill=none"}},
      {"M2",
       kRow1,
       [](Sheet&) {},
       "D1:D20",
       {"sheet1.xml row 1 s=2 customFormat=1", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin row 1 ixfe=2", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=0 fill=none"}},
      {"ASF",
       kWholeSheet,
       [](Sheet& sheet) { sheet.set_cell_xf_index(0, 0, 13U); },
       "A1:D20",
       {"sheet1.xml col 1-16384 style=2", "sheet1.xml cell A1 s=1", "sheet1.xml cell D20 s=3"},
       {"sheet1.bin col 0-16383 ixfe=2", "sheet1.bin cell r1 c0 ixfe=1", "sheet1.bin cell r20 c3 ixfe=3"},
       {"numFmt=0 fill=none", "numFmt=0 fill=set", "numFmt=0 fill=none", "numFmt=3 fill=none"}},
      {"CC",
       kColumnA,
       [](Sheet& sheet) {
         ColumnLayout column;
         column.has_style = true;
         column.style_xf = 4U;
         sheet.mutable_layout().columns = {column};
       },
       "A20:D20",
       {"sheet1.xml col 1-1 style=2", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin col 0-0 ixfe=2", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=4 fill=none"}},
      {"CR",
       kRow1,
       [](Sheet& sheet) {
         RowLayout row;
         row.has_style = true;
         row.style_xf = 4U;
         sheet.mutable_layout().row_overrides = {row};
       },
       "D1:D20",
       {"sheet1.xml row 1 s=2 customFormat=1", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin row 1 ixfe=2", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=4 fill=none"}},
      {"WV",
       kColumnA,
       [](Sheet& sheet) { sheet.set_cell_value(4, 6, Value::number(1.0)); },
       "A5:G20",
       {"sheet1.xml col 1-1 style=2", "sheet1.xml cell G5 s=", "sheet1.xml cell D20 s=1"},
       {"sheet1.bin col 0-0 ixfe=2", "sheet1.bin cell r5 c6 ixfe=0", "sheet1.bin cell r20 c3 ixfe=1"},
       {"numFmt=0 fill=none", "numFmt=3 fill=none", "numFmt=0 fill=none"}},
  };
  return cases;
}

/// The book `c` describes.
std::unique_ptr<Workbook> AxisMergeBook(const AxisMergeCase& c) {
  auto wb = std::make_unique<Workbook>(Workbook::create_for_profile(mac_365_ja_jp_profile()));
  StylesTable& styles = wb->mutable_styles();
  const CellXf base = styles.cell_xfs.front();
  styles.cell_xfs.resize(1U);
  for (std::uint16_t k = 1; k <= 12U; ++k) {
    CellXf xf = base;
    xf.num_fmt_id = k;
    xf.apply_number_format = true;
    styles.cell_xfs.push_back(xf);
  }
  FillRecord solid;
  solid.pattern = 1U;
  solid.fg_argb = 0xFFFFFF00U;
  styles.fills.push_back(solid);
  CellXf filled = base;
  filled.fill_index = static_cast<std::uint32_t>(styles.fills.size() - 1U);
  filled.apply_fill = true;
  styles.cell_xfs.push_back(filled);
  Sheet& sheet = wb->sheet(0);
  sheet.set_cell_value(19, 3, Value::number(1.0));
  sheet.set_cell_xf_index(19, 3, 3U);
  c.setup(sheet);
  sheet.mutable_merges() = {c.merge};
  return wb;
}

/// Each `<cellXfs>` entry as "numFmt=N fill=none|set".
Lines XlsxCellXfForms(const Bytes& pkg) {
  pugi::xml_document doc;
  const pugi::xml_node root = LoadRoot(doc, PartText(pkg, "xl/styles.xml"), "styleSheet");
  Lines out;
  for (const pugi::xml_node xf : root.child("cellXfs").children("xf")) {
    out.push_back("numFmt=" + std::string(xf.attribute("numFmtId").value()) +
                  (xf.attribute("fillId").as_uint() == 0U ? " fill=none" : " fill=set"));
  }
  return out;
}

/// `XlsxCellXfForms` read from styles.bin's BrtXF (iFmt, iFill).
Lines XlsbCellXfForms(const Bytes& pkg) {
  Lines out;
  bool in_cell_xfs = false;
  ForEachRecord(PartText(pkg, "xl/styles.bin"), [&](std::uint16_t type, ByteSpan payload) {
    if (type == kBeginCellXfs || type == kEndCellXfs) {
      in_cell_xfs = type == kBeginCellXfs;
    } else if (type == kXf && in_cell_xfs && payload.size >= 8U) {
      out.push_back("numFmt=" + std::to_string(payload.data[2] | (payload.data[3] << 8)) +
                    ((payload.data[6] | (payload.data[7] << 8)) == 0 ? " fill=none" : " fill=set"));
    }
  });
  return out;
}

TEST(CellXfsCompactionGoldenAxisMerge, XlsxFormatsTheAxisOfAWholeAxisMerge) {
  for (const AxisMergeCase& c : AxisMergeCases()) {
    const auto wb = AxisMergeBook(c);
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << c.id;
    EXPECT_EQ(c.dim, DimensionRef(ours)) << c.id;
    EXPECT_EQ(c.xlsx_refs, SheetRefLines(ours)) << c.id;
    EXPECT_EQ(c.cell_xfs, XlsxCellXfForms(ours)) << c.id;
  }
}

TEST(CellXfsCompactionGoldenAxisMerge, XlsbFormatsTheAxisOfAWholeAxisMerge) {
  for (const AxisMergeCase& c : AxisMergeCases()) {
    const auto wb = AxisMergeBook(c);
    Bytes ours;
    ASSERT_TRUE(SaveXlsb(*wb, &ours)) << c.id;
    const Lines used = XlsbUsedCells(ours);
    ASSERT_FALSE(used.empty()) << c.id;
    EXPECT_EQ("dim " + std::string(c.dim), used.front()) << c.id;
    EXPECT_EQ(c.xlsb_refs, XlsbSheetRefLines(ours)) << c.id;
    EXPECT_EQ(c.cell_xfs, XlsbCellXfForms(ours)) << c.id;
  }
}

// The axis format's column carries the sheet default width without customWidth, the column Excel writes for K1 and
// ASF.
TEST(CellXfsCompactionGoldenAxisMerge, AxisFormatColumnsTakeTheSheetDefaultWidth) {
  for (const AxisMergeCase& c : AxisMergeCases()) {
    const std::string id = c.id;
    if (id != "K1" && id != "ASF") {
      continue;
    }
    const auto wb = AxisMergeBook(c);
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours)) << c.id;
    const Lines expected{id == "K1" ? "1-1 width=10.7109375" : "1-16384 width=10.7109375"};
    EXPECT_EQ(expected, ColWidthLines(ours)) << c.id;
    EXPECT_EQ(std::string::npos, PartText(ours, "xl/worksheets/sheet1.xml").find("customWidth")) << c.id;
  }
}

// A whole-row merge's rows are written one by one without holding anything per row.
TEST(CellXfsCompactionGoldenAxisMerge, RowMergeOverMostOfTheSheetWritesEveryRow) {
  const auto wb = BookWithMerge(MergeRange{1, 0, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U});
  Bytes ours;
  ASSERT_TRUE(SaveXlsx(*wb, &ours));
  const std::string sheet = PartText(ours, "xl/worksheets/sheet1.xml");
  EXPECT_EQ("D2:D1048576", DimensionRefText(sheet));
  EXPECT_EQ(Sheet::kMaxRows - 1U, CountOf(sheet, " customFormat=\"1\""));
  Bytes xlsb;
  EXPECT_TRUE(SaveXlsb(*wb, &xlsb));
}

TEST(SavedRowSweep, YieldsTheAscendingUnionOfPointsAndIntervals) {
  SavedRowSweep sweep({5, 3, 3, 900}, {{10, 12}, {11, 14}, {2, 4}});
  std::vector<std::uint32_t> rows;
  for (std::optional<std::uint32_t> row = sweep.next(); row; row = sweep.next()) {
    rows.push_back(*row);
  }
  EXPECT_EQ((std::vector<std::uint32_t>{2, 3, 4, 5, 10, 11, 12, 13, 14, 900}), rows);
  EXPECT_FALSE(sweep.next());
}

TEST(SavedRowSweep, HoldsOnlyItsInputsWhateverTheIntervalsCover) {
  std::vector<std::uint32_t> points{7};
  std::vector<std::pair<std::uint32_t, std::uint32_t>> intervals{{0, 1000000}};
  const std::size_t input = points.capacity() + intervals.capacity();
  SavedRowSweep sweep(std::move(points), std::move(intervals));
  std::uint32_t count = 0;
  std::uint32_t last = 0;
  for (std::optional<std::uint32_t> row = sweep.next(); row; row = sweep.next()) {
    ++count;
    last = *row;
  }
  EXPECT_EQ(1000001U, count);
  EXPECT_EQ(1000000U, last);
  EXPECT_EQ(input, sweep.retained_capacity());
}

// Pivot tables Excel wrote with merged item labels: the entries, and the index
// each cell names, are Excel's.
TEST(CellXfsCompactionGoldenMergedPivotLabels, MergedCellsTakeTheirOwnEntriesAfterTheOthers) {
  for (const char* id : {"mg2_B14_merge_items", "mg2_op_merge_tabular"}) {
    const Case c{"cellxfs_compaction", id};
    const auto wb = LoadAuthored(c);
    ASSERT_TRUE(wb);
    Bytes ours;
    ASSERT_TRUE(SaveXlsx(*wb, &ours));
    const Bytes excel = test::read_file_bytes(FixturePath(c, "_resaved.xlsx"));
    EXPECT_EQ(CellXfLines(excel), CellXfLines(ours)) << id;
    EXPECT_EQ(SheetRefLines(excel), SheetRefLines(ours)) << id;
  }
}

}  // namespace
}  // namespace formulon::io
