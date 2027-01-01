//
// Tracks two places where the engine's conditional-format sqref output is
// known to differ from Excel's, against Excel-saved packages
// (`tests/fixtures/excel/cf_mixed_part_split/`,
// `tests/fixtures/excel/cf_far_edge_keep_whole/`), and pins one where they
// agree (`tests/fixtures/excel/whole_axis_edit/`).
//
// Mixed part: Excel splits one `<conditionalFormatting>` holding a merging
// rule (expression / cellIs) and another kind into two blocks on save; the
// engine keeps one block. The `_one_part` inputs are the authored books, as
// Excel never writes such a part.
//
// Far edge: a delete whose cells lie on a rectangle's far line, short of the
// whole line, keeps the rectangle whole unless a rule ranks the range or has a
// min, max or percent threshold, in Excel and in the engine. Where Excel
// splits, it writes the full-width bands before the shortened band, which the
// engine places in row order. The `_before`
// packages are Excel's save of the authored books, `_after` its save after
// the edit.
//
// Whole axis: a whole column or row in a conditional format or validation
// stays whole through a row or column edit across it.
//
// Data-bar lengths (`tests/fixtures/excel/data_bar_lengths/`): authored bars
// whose legacy and x14 lengths disagree save with the lengths Excel keeps, in
// the .xlsx attributes and the .xlsb records alike.
//
// Each differing case pins the engine's current text and fails once the
// engine produces Excel's; rows where the two already agree must keep
// agreeing.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <iterator>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "io/cf_overlay.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "miniz.h"
#include "parser/ast_shift.h"
#include "parser/ref_transforms.h"
#include "sheet.h"
#include "utils/error.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + name;
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

std::string ZipEntry(const std::vector<std::uint8_t>& zip, const std::string& name) {
  mz_zip_archive archive{};
  if (mz_zip_reader_init_mem(&archive, zip.data(), zip.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "not a zip package";
    return {};
  }
  std::size_t size = 0;
  void* data = mz_zip_reader_extract_file_to_heap(&archive, name.c_str(), &size, 0);
  std::string out;
  if (data != nullptr) {
    out.assign(static_cast<const char*>(data), size);
    mz_free(data);
  } else {
    ADD_FAILURE() << "missing part " << name;
  }
  mz_zip_reader_end(&archive);
  return out;
}

// Every block's sqref in file order, legacy blocks first, then x14 blocks,
// joined by " || ".
std::string BlockText(const std::string& xml) {
  std::string out;
  const auto append = [&out](std::string_view piece) {
    out += out.empty() ? std::string(piece) : " || " + std::string(piece);
  };
  for (std::size_t at = xml.find("<conditionalFormatting "); at != std::string::npos;
       at = xml.find("<conditionalFormatting ", at + 1U)) {
    const std::size_t end = xml.find('>', at);
    const std::size_t attr = xml.find("sqref=\"", at);
    if (attr == std::string::npos || attr > end) {
      continue;
    }
    const std::size_t first = attr + 7U;
    append(std::string_view(xml).substr(first, xml.find('"', first) - first));
  }
  for (std::size_t at = xml.find("<xm:sqref>"); at != std::string::npos; at = xml.find("<xm:sqref>", at + 1U)) {
    const std::size_t first = at + 10U;
    append(std::string_view(xml).substr(first, xml.find('<', first) - first));
  }
  return out;
}

std::string SheetPart(std::size_t index) {
  return "xl/worksheets/sheet" + std::to_string(index + 1U) + ".xml";
}

Workbook Load(const std::vector<std::uint8_t>& bytes) {
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

std::vector<std::uint8_t> Save(const Workbook& wb) {
  auto bytes = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  return bytes ? std::move(bytes.value()) : std::vector<std::uint8_t>{};
}

struct MixedCase {
  const char* stem;
  const char* excel;   // Excel's saved blocks
  const char* engine;  // the engine's current save
};

// Excel's order: the merging rules form one block (joined, sorted), the other
// rules a second block; the engine writes the authored part unchanged.
constexpr MixedCase kMixed[] = {
    {"cellis_colorscale3", "B5:C6 H2 E3 || H2 E3 B5:C6", "H2 B5:C6 E3"},
    {"expression_iconset", "H2 B5:C6 E3 || H2 E3 B5:C6", "H2 B5:C6 E3"},
    {"expression_top10", "B2:B3 C4:D4 || C4:D4 B2 B3", "C4:D4 B2 B3"},
    {"expression_aboveaverage", "B2 C2 D2 || B2:D2", "B2 C2 D2"},
};

TEST(CfSqrefExcelGapFixture, AMixedPartStaysOneBlockWhereExcelWritesTwo) {
  for (const MixedCase& c : kMixed) {
    SCOPED_TRACE(c.stem);
    const std::string dir = "cf_mixed_part_split/";
    const std::string excel = BlockText(ZipEntry(ReadFixture(dir + c.stem + "_excel_saved.xlsx"), SheetPart(0)));
    ASSERT_EQ(excel, c.excel);
    const std::string engine =
        BlockText(ZipEntry(Save(Load(ReadFixture(dir + c.stem + "_one_part.xlsx"))), SheetPart(0)));
    EXPECT_EQ(engine, c.engine);
    EXPECT_NE(engine, excel) << "the engine now matches Excel: replace this case with an equality pin";
  }
}

struct FarEdgeBook {
  const char* stem;
  const char* edit;  // the deleted cells on the content sheets
  CellShift shift;
};

struct FarEdgeRow {
  const char* sheet;
  const char* excel;   // Excel's saved blocks after the edit
  const char* engine;  // the engine's current save after the same edit
};

MergeRange Rect(std::string_view a1) {
  const auto cell = [](std::string_view s) {
    std::uint32_t col = 0;
    std::size_t i = 0;
    for (; i < s.size() && s[i] >= 'A' && s[i] <= 'Z'; ++i) {
      col = col * 26U + static_cast<std::uint32_t>(s[i] - 'A' + 1);
    }
    std::uint32_t row = 0;
    for (; i < s.size(); ++i) {
      row = row * 10U + static_cast<std::uint32_t>(s[i] - '0');
    }
    return std::pair<std::uint32_t, std::uint32_t>{row - 1U, col - 1U};
  };
  const std::size_t colon = a1.find(':');
  const auto first = cell(a1.substr(0, colon));
  const auto last = colon == std::string_view::npos ? first : cell(a1.substr(colon + 1U));
  return MergeRange{first.first, first.second, last.first, last.second};
}

void CheckFarEdge(const FarEdgeBook& book, const std::vector<FarEdgeRow>& rows) {
  const std::string dir = "cf_far_edge_keep_whole/";
  const std::vector<std::uint8_t> after = ReadFixture(dir + book.stem + "_after.xlsx");
  Workbook wb = Load(ReadFixture(dir + book.stem + "_before.xlsx"));
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).name().size() == 3U && wb.sheet(i).name()[0] != 'K' && wb.sheet(i).name() != "Src") {
      ASSERT_TRUE(static_cast<bool>(wb.delete_cells(i, Rect(book.edit), book.shift))) << wb.sheet(i).name();
    }
  }
  const std::vector<std::uint8_t> saved = Save(wb);
  for (const FarEdgeRow& row : rows) {
    SCOPED_TRACE(row.sheet);
    std::size_t index = wb.sheet_count();
    for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
      if (wb.sheet(i).name() == row.sheet) {
        index = i;
      }
    }
    ASSERT_LT(index, wb.sheet_count());
    const std::string excel = BlockText(ZipEntry(after, SheetPart(index)));
    ASSERT_EQ(excel, row.excel);
    const std::string engine = BlockText(ZipEntry(saved, SheetPart(index)));
    EXPECT_EQ(engine, row.engine);
    if (std::string_view(row.engine) != row.excel) {
      EXPECT_NE(engine, excel) << "the engine now matches Excel: make this row an equality pin";
    }
  }
}

// F6:H9 with G9 deleted upward.
TEST(CfSqrefExcelGapFixture, BottomLineCellDeletedUpward) {
  CheckFarEdge({"bottom_line_cell_up", "G9", CellShift::kUp}, {
                                                                  {"A01", "F6:H9", "F6:H9"},
                                                                  {"A02", "F6:H9", "F6:H9"},
                                                                  {"A03", "F6:H9", "F6:H9"},
                                                                  {"A04", "F6:H9", "F6:H9"},
                                                                  {"A05", "F6:H8 F9 H9", "F6:H8 F9 H9"},
                                                                  {"A06", "F6:H9", "F6:H9"},
                                                                  {"A07", "F6:H8 F9 H9", "F6:H8 F9 H9"},
                                                                  {"A08", "F6:H9", "F6:H9"},
                                                                  {"A09", "F6:H8 F9 H9", "F6:H8 F9 H9"},
                                                                  {"A10", "F6:H8 F9 H9", "F6:H8 F9 H9"},
                                                                  {"A11", "F6:H8 F9 H9", "F6:H8 F9 H9"},
                                                                  {"A12", "F6:H8 F9 H9", "F6:H8 F9 H9"},
                                                                  {"A13", "F6:H9", "F6:H9"},
                                                                  {"A14", "F6:H9", "F6:H9"},
                                                                  {"A15", "F6:H9", "F6:H9"},
                                                              });
}

// B10:E11 with E11 deleted leftward.
TEST(CfSqrefExcelGapFixture, RightLineCornerDeletedLeftward) {
  CheckFarEdge({"right_line_corner_left", "E11", CellShift::kLeft}, {
                                                                        {"B01", "B10:E11", "B10:E11"},
                                                                        {"B02", "B10:E11", "B10:E11"},
                                                                        {"B03", "B10:E11", "B10:E11"},
                                                                        {"B04", "B10:E11", "B10:E11"},
                                                                        {"B05", "B10:E10 B11:D11", "B10:E10 B11:D11"},
                                                                        {"B06", "B10:E11", "B10:E11"},
                                                                        {"B07", "B10:E10 B11:D11", "B10:E10 B11:D11"},
                                                                        {"B08", "B10:E11", "B10:E11"},
                                                                        {"B09", "B10:E10 B11:D11", "B10:E10 B11:D11"},
                                                                        {"B10", "B10:E10 B11:D11", "B10:E10 B11:D11"},
                                                                        {"B11", "B10:E10 B11:D11", "B10:E10 B11:D11"},
                                                                        {"B12", "B10:E10 B11:D11", "B10:E10 B11:D11"},
                                                                        {"B13", "B10:E11", "B10:E11"},
                                                                        {"B14", "B10:E11", "B10:E11"},
                                                                        {"B15", "B10:E11", "B10:E11"},
                                                                    });
}

// D4:F8 with F6 deleted leftward; where the rule splits, Excel writes the
// full-width bands first and the shortened band last.
TEST(CfSqrefExcelGapFixture, RightLineMiddleCellDeletedLeftward) {
  CheckFarEdge({"right_line_middle_left", "F6", CellShift::kLeft},
               {
                   {"E01", "D4:F8", "D4:F8"},
                   {"E02", "D4:F8", "D4:F8"},
                   {"E03", "D4:F8", "D4:F8"},
                   {"E04", "D4:F8", "D4:F8"},
                   {"E05", "D4:F8", "D4:F8"},
                   {"E06", "D4:F8", "D4:F8"},
                   {"E07", "D4:F8", "D4:F8"},
                   {"E08", "D4:F8", "D4:F8"},
                   {"E09", "D4:F8", "D4:F8"},
                   {"E10", "D4:F5 D7:F8 D6:E6", "D4:F5 D6:E6 D7:F8"},
                   {"E11", "D4:F5 D7:F8 D6:E6", "D4:F5 D6:E6 D7:F8"},
                   {"E12", "D4:F8", "D4:F8"},
                   {"E13", "D4:F8", "D4:F8"},
                   {"E14", "D4:F8", "D4:F8"},
                   {"E15", "D4:F5 D7:F8 D6:E6", "D4:F5 D6:E6 D7:F8"},
                   {"E16", "D4:F5 D7:F8 D6:E6", "D4:F5 D6:E6 D7:F8"},
                   {"E17", "D4:F8", "D4:F8"},
               });
}

// Piece order of a conditional format's sqref after open and after a cell
// delete (`tests/fixtures/excel/cf_sqref_arrangement/`). Only the order and
// grouping of the pieces differ from Excel's save, never the cells covered;
// the pins record the engine's current text, and a comment names Excel's
// where it differs.

std::string ColumnLetters(std::uint32_t col) {
  std::string out;
  for (std::uint32_t n = col + 1U; n > 0U; n = (n - 1U) / 26U) {
    out.insert(out.begin(), static_cast<char>('A' + (n - 1U) % 26U));
  }
  return out;
}

std::string CellText(const CellAddress& cell) {
  return ColumnLetters(cell.col) + std::to_string(cell.row + 1U);
}

// Every block's sqref pieces in stored order, joined by " || " across blocks.
std::string SqrefOf(const Sheet& sheet) {
  std::string out;
  for (const cf::ConditionalFormat& block : sheet.conditional_formats()) {
    std::string text;
    for (const cf::CFCellRange& range : block.sqref) {
      text += text.empty() ? "" : " ";
      text += CellText(range.first);
      if (range.first != range.last) {
        text += ":" + CellText(range.last);
      }
    }
    out += out.empty() ? text : " || " + text;
  }
  return out;
}

std::string LoadedSqref(const std::string& fixture) {
  const Workbook wb = Load(ReadFixture("cf_sqref_arrangement/" + fixture));
  return wb.sheet_count() == 0U ? std::string() : SqrefOf(wb.sheet(0));
}

// A single-rule merging block joins a same-columns pair before a same-rows pair
// and orders the pieces by top row, bottom row, left column, as Excel saves them.
TEST(CfSqrefExcelGapFixture, OpenJoinsSameColumnsPairFirstAsExcelDoes) {
  EXPECT_EQ(LoadedSqref("heldout_merge_A.xlsx"), "C2 E2 B2:B3");  // authored "C2 B3 B2 E2"
  EXPECT_EQ(LoadedSqref("heldout_merge_B.xlsx"), "C2 B2:B3");     // authored "B2 C2 B3"
}

// A block holding two data bars keeps its stored piece order on open.
TEST(CfSqrefExcelGapFixture, OpenKeepsStoredPieceOrderOfTwoDataBarRules) {
  // Excel saves "B2:B3 F7 D5 H9".
  EXPECT_EQ(LoadedSqref("heldout_merge_C.xlsx"), "F7 B2:B3 D5 H9");
}

// F6:H9 with G7 deleted upward: the full-width band above, the unmoved columns
// beside the hole, then the moved part, whatever the rule kind.
TEST(CfSqrefExcelGapFixture, InsideCellDeleteSplitsIntoBandsThenMovedPart) {
  for (const char* name : {"D03", "D13"}) {
    SCOPED_TRACE(name);
    Workbook wb = Load(ReadFixture("cf_sqref_arrangement/inside_delete_D.xlsx"));
    std::size_t index = wb.sheet_count();
    for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
      if (wb.sheet(i).name() == name) {
        index = i;
      }
    }
    ASSERT_LT(index, wb.sheet_count());
    ASSERT_EQ(SqrefOf(wb.sheet(index)), "F6:H9");
    ASSERT_TRUE(static_cast<bool>(wb.delete_cells(index, Rect("G7"), CellShift::kUp)));
    EXPECT_EQ(SqrefOf(wb.sheet(index)), "F6:H6 F7:F9 H7:H9 G7:G8");
  }
}

// The single-cell first piece trades places with the second only in a block of
// one data bar or colour scale rule; a block of several rules keeps its order.
TEST(CfSqrefExcelGapFixture, OpenKeepsFirstPieceOfMultiRuleVisualBlock) {
  // Excel saves "B2 F7 || F7 B2": the first block holds the expression rule.
  EXPECT_EQ(LoadedSqref("first_piece_trade_v01.xlsx"), "F7 B2");
  // Excel saves "B2:B3 F7".
  EXPECT_EQ(LoadedSqref("first_piece_trade_v02.xlsx"), "F7 B2:B3");
  // Excel saves "B2:C2 F7".
  EXPECT_EQ(LoadedSqref("first_piece_trade_v07.xlsx"), "F7 B2:C2");
}

// Every validation's sqref in file order, legacy then x14, joined by " || ".
std::string ValidationText(const std::string& xml) {
  std::string out;
  for (std::size_t at = xml.find("<dataValidation "); at != std::string::npos;
       at = xml.find("<dataValidation ", at + 1U)) {
    const std::size_t end = xml.find('>', at);
    const std::size_t attr = xml.find("sqref=\"", at);
    if (attr == std::string::npos || attr > end) {
      continue;
    }
    const std::size_t first = attr + 7U;
    out += (out.empty() ? "" : " || ") + xml.substr(first, xml.find('"', first) - first);
  }
  return out;
}

struct WholeAxisEdit {
  const char* sheet;
  bool row_axis;
  bool is_delete;
  std::uint32_t index;
  std::uint32_t count = 1U;
};

// B:B, 2:3 and B:C under one-line row and column edits, in conditional
// formats (expression, and a data bar with its x14 part) and validations;
// the authored book carries the whole axes in their compact spelling.
TEST(CfSqrefExcelGapFixture, AWholeAxisStaysWholeThroughAnEditAcrossIt) {
  constexpr WholeAxisEdit kEdits[] = {
      {"o01", true, true, 4U},  {"o02", false, true, 0U},  {"o03", true, true, 1U},  {"o04", false, true, 2U},
      {"o05", true, false, 0U}, {"o06", false, false, 0U}, {"o07", false, true, 1U}, {"o08", true, true, 4U},
      {"o09", true, true, 2U},  {"o10", true, true, 4U},
  };
  const std::string dir = "whole_axis_edit/";
  const std::vector<std::uint8_t> after = ReadFixture(dir + "ops_excel_after.xlsx");
  Workbook wb = Load(ReadFixture(dir + "ops_authored.xlsx"));
  ASSERT_EQ(wb.sheet_count(), std::size(kEdits));
  for (std::size_t i = 0; i < std::size(kEdits); ++i) {
    const WholeAxisEdit& e = kEdits[i];
    ASSERT_EQ(wb.sheet(i).name(), e.sheet);
    const auto done = e.row_axis ? (e.is_delete ? wb.delete_rows(i, e.index, 1U) : wb.insert_rows(i, e.index, 1U))
                                 : (e.is_delete ? wb.delete_cols(i, e.index, 1U) : wb.insert_cols(i, e.index, 1U));
    ASSERT_TRUE(static_cast<bool>(done)) << e.sheet;
  }
  const std::vector<std::uint8_t> saved = Save(wb);
  for (std::size_t i = 0; i < std::size(kEdits); ++i) {
    SCOPED_TRACE(kEdits[i].sheet);
    const std::string excel_xml = ZipEntry(after, SheetPart(i));
    const std::string engine_xml = ZipEntry(saved, SheetPart(i));
    ASSERT_FALSE(BlockText(excel_xml).empty() && ValidationText(excel_xml).empty());
    EXPECT_EQ(BlockText(engine_xml), BlockText(excel_xml));
    EXPECT_EQ(ValidationText(engine_xml), ValidationText(excel_xml));
  }
}

// The data bar's length attributes per element, `-` where one is absent:
// `legacy[min,max] x14[min,max,gradient]`, the x14 part only when present.
std::string BarLengthText(const std::string& xml) {
  const auto attr = [](std::string_view tag, std::string_view name) {
    const std::string key = " " + std::string(name) + "=\"";
    const std::size_t at = tag.find(key);
    if (at == std::string_view::npos) {
      return std::string("-");
    }
    const std::size_t first = at + key.size();
    return std::string(tag.substr(first, tag.find('"', first) - first));
  };
  std::string out;
  const std::string_view text(xml);
  if (const std::size_t at = text.find("<dataBar"); at != std::string_view::npos) {
    const std::string_view tag = text.substr(at, text.find('>', at) - at);
    out += "legacy[" + attr(tag, "minLength") + "," + attr(tag, "maxLength") + "]";
  }
  if (const std::size_t at = text.find("<x14:dataBar"); at != std::string_view::npos) {
    const std::string_view tag = text.substr(at, text.find('>', at) - at);
    out += " x14[" + attr(tag, "minLength") + "," + attr(tag, "maxLength") + "," + attr(tag, "gradient") + "]";
  }
  return out;
}

// The lengths of the legacy (BrtBeginDataBar) and x14 (BrtBeginDataBar14) records of an .xlsb sheet part.
std::string XlsbBarLengthText(const std::string& part) {
  std::string out;
  io::ByteSpan cursor{reinterpret_cast<const std::uint8_t*>(part.data()), part.size()};
  while (cursor.size != 0U) {
    auto rec = io::xlsb::read_record(cursor);
    if (!rec) {
      ADD_FAILURE() << "record walk failed";
      break;
    }
    const io::ByteSpan p = rec.value().payload;
    if (rec.value().type == 467U && p.size >= 2U) {
      out += "legacy[" + std::to_string(p.data[0]) + "," + std::to_string(p.data[1]) + "]";
    } else if (rec.value().type == 1051U && p.size >= 6U) {
      out += " x14[" + std::to_string(p.data[4]) + "," + std::to_string(p.data[5]) + "]";
    }
  }
  return out;
}

// Each sheet holds one data bar whose authored legacy and x14 lengths differ
// in a different way; Excel keeps the legacy pair unless it is 10/90, then
// 0/100 only when the x14 element states exactly that, and adds an x14 part
// for a length of 0 or 100.
TEST(CfSqrefExcelGapFixture, DataBarLengthsSaveAsExcelKeepsThem) {
  const std::string dir = "data_bar_lengths/";
  const std::vector<std::uint8_t> excel_xlsx = ReadFixture(dir + "bars_excel_saved.xlsx");
  const std::vector<std::uint8_t> excel_xlsb = ReadFixture(dir + "bars_excel_saved.xlsb");
  const Workbook wb = Load(ReadFixture(dir + "bars_authored.xlsx"));
  ASSERT_EQ(wb.sheet_count(), 12U);
  const std::vector<std::uint8_t> saved_xlsx = Save(wb);
  auto saved_xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved_xlsb)) << saved_xlsb.error().message();
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    SCOPED_TRACE(wb.sheet(i).name());
    const std::string excel_text = BarLengthText(ZipEntry(excel_xlsx, SheetPart(i)));
    ASSERT_FALSE(excel_text.empty());
    EXPECT_EQ(BarLengthText(ZipEntry(saved_xlsx, SheetPart(i))), excel_text);
    const std::string bin = "xl/worksheets/sheet" + std::to_string(i + 1U) + ".bin";
    EXPECT_EQ(XlsbBarLengthText(ZipEntry(saved_xlsb.value(), bin)), XlsbBarLengthText(ZipEntry(excel_xlsb, bin)));
  }
}

// The sqref of the conditionalFormatting block whose rule has `formula` (XML-escaped), "" when none does.
std::string FormulaBlockSqref(const std::string& xml, const std::string& formula) {
  const std::size_t hit = xml.find("<formula>" + formula + "</formula>");
  if (hit == std::string::npos) {
    return "";
  }
  const std::size_t at = xml.rfind("<conditionalFormatting ", hit);
  const std::size_t first = xml.find("sqref=\"", at) + 7U;
  return xml.substr(first, xml.find('"', first) - first);
}

// An inserted row takes the row above it and an inserted column the column to
// its left; the inherited line extends its source range, in conditional
// formats and validations, while pieces the book holds apart stay apart.
TEST(CfSqrefExcelGapFixture, AnInheritedLineExtendsItsSourceRange) {
  constexpr WholeAxisEdit kEdits[] = {
      {"i01", true, false, 2U},  {"i02", true, false, 1U}, {"i03", true, false, 3U},
      {"i04", false, false, 6U}, {"i05", true, false, 5U}, {"i06", true, false, 1U},
      {"i07", true, false, 2U},  {"i08", true, false, 2U}, {"i09", true, false, 2U},
  };
  const std::string dir = "insert_inherit/";
  const std::vector<std::uint8_t> after = ReadFixture(dir + "insr_excel_saved.xlsx");
  Workbook wb = Load(ReadFixture(dir + "insr_authored.xlsx"));
  ASSERT_EQ(wb.sheet_count(), std::size(kEdits));
  for (std::size_t i = 0; i < std::size(kEdits); ++i) {
    const WholeAxisEdit& e = kEdits[i];
    ASSERT_EQ(wb.sheet(i).name(), e.sheet);
    const auto done = e.row_axis ? wb.insert_rows(i, e.index, 1U) : wb.insert_cols(i, e.index, 1U);
    ASSERT_TRUE(static_cast<bool>(done)) << e.sheet;
  }
  const std::vector<std::uint8_t> saved = Save(wb);
  for (std::size_t i = 0; i < std::size(kEdits); ++i) {
    SCOPED_TRACE(kEdits[i].sheet);
    const std::string excel_xml = ZipEntry(after, SheetPart(i));
    const std::string engine_xml = ZipEntry(saved, SheetPart(i));
    ASSERT_FALSE(BlockText(excel_xml).empty() && ValidationText(excel_xml).empty());
    EXPECT_EQ(BlockText(engine_xml), BlockText(excel_xml));
    EXPECT_EQ(ValidationText(engine_xml), ValidationText(excel_xml));
  }
}

// A single-cell rule beside a row inserted inside another rule takes the
// inserted cell below it as one range (F2 -> F2:F3).
TEST(CfSqrefExcelGapFixture, ASingleCellRuleTakesTheInsertedCellBelowIt) {
  constexpr std::size_t kSheet = 5U;
  const std::string dir = "insert_inherit/";
  const std::vector<std::uint8_t> after = ReadFixture(dir + "prio_excel_saved.xlsx");
  Workbook wb = Load(ReadFixture(dir + "prio_authored.xlsx"));
  ASSERT_EQ(wb.sheet(kSheet).name(), "p05");
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(kSheet, 2U, 1U)));
  const std::vector<std::uint8_t> saved = Save(wb);
  const std::string excel_sqref = FormulaBlockSqref(ZipEntry(after, SheetPart(kSheet)), "A1&gt;1");
  ASSERT_EQ(excel_sqref, "F2:F3");
  EXPECT_EQ(FormulaBlockSqref(ZipEntry(saved, SheetPart(kSheet)), "A1&gt;1"), excel_sqref);
}

// Every legacy block in file order: its sqref, then each rule's priority and
// formulas.
std::vector<std::string> RuleText(const std::string& xml) {
  std::vector<std::string> out;
  for (std::size_t at = xml.find("<conditionalFormatting "); at != std::string::npos;
       at = xml.find("<conditionalFormatting ", at + 1U)) {
    const std::string block = xml.substr(at, xml.find("</conditionalFormatting>", at) - at);
    const std::size_t sq = block.find("sqref=\"") + 7U;
    std::string text = block.substr(sq, block.find('"', sq) - sq);
    for (std::size_t r = block.find("<cfRule "); r != std::string::npos; r = block.find("<cfRule ", r + 1U)) {
      const std::size_t p = block.find("priority=\"", r) + 10U;
      text += " p" + block.substr(p, block.find('"', p) - p);
      const std::size_t rule_end = block.find("</cfRule>", r);
      for (std::size_t f = block.find("<formula>", r); f < rule_end; f = block.find("<formula>", f + 1U)) {
        const std::size_t first = f + 9U;
        text += " {" + block.substr(first, block.find("</formula>", first) - first) + "}";
      }
    }
    out.push_back(std::move(text));
  }
  return out;
}

// Every validation in file order: its sqref, then its formulas.
std::vector<std::string> ValidationForms(const std::string& xml) {
  std::vector<std::string> out;
  for (std::size_t at = xml.find("<dataValidation "); at != std::string::npos;
       at = xml.find("<dataValidation ", at + 1U)) {
    const std::string dv = xml.substr(at, xml.find("</dataValidation>", at) - at);
    const std::size_t sq = dv.find("sqref=\"") + 7U;
    std::string text = "dv " + dv.substr(sq, dv.find('"', sq) - sq);
    for (const char* tag : {"<formula1>", "<formula2>"}) {
      const std::size_t f = dv.find(tag);
      if (f != std::string::npos) {
        const std::size_t first = f + 10U;
        text += " {" + dv.substr(first, dv.find("</formula", first) - first) + "}";
      }
    }
    out.push_back(std::move(text));
  }
  return out;
}

// A sheet's legacy blocks, then its validations.
std::vector<std::string> SheetText(const std::string& xml) {
  std::vector<std::string> out = RuleText(xml);
  for (std::string& dv : ValidationForms(xml)) {
    out.push_back(std::move(dv));
  }
  return out;
}

constexpr std::uint32_t kNoEdit = 0xFFFFFFFFU;

// Applies `edits` in sheet order to `<stem>_authored.xlsx` and compares every
// sheet but `open` with the book Excel saved after the same edits.
void CheckPieceBook(const std::string& stem, const std::vector<WholeAxisEdit>& edits,
                    const std::vector<std::string>& open) {
  const std::string dir = "cf_piece_edit/";
  const std::vector<std::uint8_t> after = ReadFixture(dir + stem + "_excel_saved.xlsx");
  Workbook wb = Load(ReadFixture(dir + stem + "_authored.xlsx"));
  ASSERT_EQ(wb.sheet_count(), edits.size());
  for (std::size_t i = 0; i < edits.size(); ++i) {
    const WholeAxisEdit& e = edits[i];
    ASSERT_EQ(wb.sheet(i).name(), e.sheet);
    if (e.index == kNoEdit) {
      continue;
    }
    const auto done = e.row_axis
                          ? (e.is_delete ? wb.delete_rows(i, e.index, e.count) : wb.insert_rows(i, e.index, e.count))
                          : (e.is_delete ? wb.delete_cols(i, e.index, e.count) : wb.insert_cols(i, e.index, e.count));
    ASSERT_TRUE(static_cast<bool>(done)) << e.sheet;
  }
  const std::vector<std::uint8_t> saved = Save(wb);
  for (std::size_t i = 0; i < edits.size(); ++i) {
    if (std::find(open.begin(), open.end(), edits[i].sheet) != open.end()) {
      continue;
    }
    SCOPED_TRACE(edits[i].sheet);
    const std::vector<std::string> excel = SheetText(ZipEntry(after, SheetPart(i)));
    ASSERT_FALSE(excel.empty());
    EXPECT_EQ(SheetText(ZipEntry(saved, SheetPart(i))), excel);
  }
}

// A column-absolute, row-relative reference cuts per cell under a row edit and
// at the edit line under a column edit; the other shapes cut at the line.
TEST(CfSqrefExcelGapFixture, ARuleIsReAdjustedPerPieceAfterALineEdit) {
  CheckPieceBook("asym1",
                 {{"a01", true, true, 4U},
                  {"a02", true, false, 4U},
                  {"a03", true, true, 4U},
                  {"a04", true, false, 4U},
                  {"a05", true, true, 4U},
                  {"a06", true, false, 4U},
                  {"a07", false, true, 4U},
                  {"a08", false, false, 4U},
                  {"a09", false, true, 4U},
                  {"a10", false, false, 4U},
                  {"a11", false, true, 4U},
                  {"a12", false, false, 4U}},
                 {});
  CheckPieceBook("asym2",
                 {{"q01", false, true, 5U},
                  {"q02", false, false, 5U},
                  {"q03", false, true, 5U},
                  {"q04", false, false, 5U},
                  {"q05", false, true, 5U},
                  {"q06", false, false, 5U},
                  {"q07", true, true, 5U},
                  {"q08", true, false, 5U},
                  {"q09", true, true, 5U},
                  {"q10", true, false, 5U},
                  {"q11", true, true, 5U},
                  {"q12", true, false, 5U}},
                 {});
}

TEST(CfSqrefExcelGapFixture, ReferenceShapesReAdjustPerPiece) {
  CheckPieceBook(
      "refb", {{"b01", true, true, 2U},  {"b02", true, true, 0U},  {"b03", true, false, 2U}, {"b04", true, false, 1U},
               {"b05", true, false, 5U}, {"b06", true, true, 2U},  {"b07", true, true, 0U},  {"b08", true, false, 2U},
               {"b09", true, false, 1U}, {"b10", true, false, 5U}, {"b11", true, true, 2U},  {"b12", true, true, 0U},
               {"b13", true, false, 2U}, {"b14", true, false, 1U}, {"b15", true, false, 5U}, {"b16", true, true, 2U},
               {"b17", true, true, 0U},  {"b18", true, false, 2U}, {"b19", true, false, 1U}, {"b20", true, false, 5U},
               {"b21", true, true, 2U},  {"b22", true, false, 2U}, {"b23", true, true, 2U},  {"b24", true, false, 2U},
               {"b25", true, true, 2U},  {"b26", true, false, 2U}},
      {});
  CheckPieceBook(
      "refc",
      {{"c01", false, true, 2U},  {"c02", false, true, 0U},  {"c03", false, false, 2U}, {"c04", false, false, 1U},
       {"c05", false, false, 5U}, {"c06", false, true, 2U},  {"c07", false, true, 0U},  {"c08", false, false, 2U},
       {"c09", false, false, 1U}, {"c10", false, false, 5U}, {"c11", false, true, 2U},  {"c12", false, true, 0U},
       {"c13", false, false, 2U}, {"c14", false, false, 1U}, {"c15", false, false, 5U}, {"c16", false, true, 2U},
       {"c17", false, true, 0U},  {"c18", false, false, 2U}, {"c19", false, false, 1U}, {"c20", false, false, 5U},
       {"c21", false, true, 2U},  {"c22", false, false, 2U}, {"c23", false, true, 2U},  {"c24", false, false, 2U},
       {"c25", false, true, 2U},  {"c26", false, false, 2U}},
      {});
}

// Each edit counts up from the book's highest priority, one draw per piece in
// document order; a validation beside a split rule splits too, with no draw.
TEST(CfSqrefExcelGapFixture, SplitRulesDrawPrioritiesAboveTheBooksHighest) {
  CheckPieceBook("splt",
                 {{"s00", true, false, kNoEdit},
                  {"s01", true, true, 1U},
                  {"s02", true, true, 1U},
                  {"s03", true, true, 2U},
                  {"s04", true, true, 2U},
                  {"s05", true, true, 2U},
                  {"s06", true, false, 2U},
                  {"s07", true, true, 1U}},
                 {});
  CheckPieceBook("dord",
                 {{"d01", true, true, 2U},
                  {"d02", true, true, 0U},
                  {"d03", true, true, 2U},
                  {"d04", true, true, 2U},
                  {"d05", true, true, 2U}},
                 {});
}

// Excel orders a sheet's blocks by position when it opens the book and keeps
// that order through an edit, appending the rules an edit splits off.
TEST(CfSqrefExcelGapFixture, BlocksKeepTheirOpenOrderThroughAnEdit) {
  CheckPieceBook("sort",
                 {{"s01", true, false, kNoEdit},
                  {"s02", true, false, kNoEdit},
                  {"s03", true, false, kNoEdit},
                  {"s04", true, false, kNoEdit},
                  {"s05", true, false, kNoEdit},
                  {"s06", true, false, kNoEdit},
                  {"s07", true, true, 2U},
                  {"s08", false, true, 2U},
                  {"s09", true, true, 2U},
                  {"s10", true, true, 2U},
                  {"s11", true, true, 2U}},
                 {});
}

// A validation is cut as a rule is: the pieces keeping its form stay the
// validation, a changed form becomes a new validation after the others, and an
// absolute reference along the edit keeps the whole-line handling.
TEST(CfSqrefExcelGapFixture, ValidationsAreCutAsRulesAre) {
  CheckPieceBook("dvsplit",
                 {{"v01", true, true, 2U},
                  {"v02", true, false, 2U},
                  {"v03", true, true, 2U},
                  {"v04", true, true, 2U},
                  {"v05", true, true, 0U},
                  {"v06", true, true, 2U},
                  {"v07", true, true, 2U},
                  {"v08", true, true, 2U},
                  {"v09", false, true, 2U},
                  {"v10", true, true, 2U}},
                 {});
}

// A validation with changed pieces moves after the untouched ones, its kept
// pieces with uncut ranges first and its new validations after it; changed
// pieces with one formula become one validation.
TEST(CfSqrefExcelGapFixture, ACutValidationMovesAfterTheUntouchedOnes) {
  CheckPieceBook("dvplace",
                 {{"o01", true, true, 2U},
                  {"o02", true, true, 2U},
                  {"o03", true, true, 4U},
                  {"o04", true, true, 2U},
                  {"o05", true, true, 2U}},
                 {});
}

// A rule over several ranges joins its pieces across them by form; when it
// splits, the ranges the edit does not cut lead the ones it kept from cut ones.
TEST(CfSqrefExcelGapFixture, ARuleKeepsItsUncutRangesAheadOfItsCutPieces) {
  CheckPieceBook("join",
                 {{"j01", true, true, 2U},
                  {"j02", true, false, 2U},
                  {"j03", true, true, 2U},
                  {"j04", true, true, 2U},
                  {"j05", false, true, 2U}},
                 {});
}

// A reference absolute along the edit: an insert never gives the rule a new
// priority for its change; a delete does for any change when it cuts the
// rule's ranges, else only for a lost target, and then not when the ranges move
// up and no reference is relative along the edit.
TEST(CfSqrefExcelGapFixture, AnAbsoluteReferenceDrawsOnlyWhereExcelDoes) {
  CheckPieceBook("abs",
                 {{"x01", true, false, 2U},
                  {"x02", true, false, 2U},
                  {"x03", true, false, 6U},
                  {"x04", true, false, 6U},
                  {"x05", true, true, 2U},
                  {"x06", true, true, 2U},
                  {"x07", true, true, 6U},
                  {"x08", true, true, 8U},
                  {"x09", true, true, 0U},
                  {"x10", true, false, 0U},
                  {"x11", true, true, 0U},
                  {"x12", true, false, 6U},
                  {"x13", true, false, 6U},
                  {"x14", true, false, 2U}},
                 {});
  CheckPieceBook("ren",
                 {{"r01", true, true, 2U},
                  {"r02", true, true, 2U},
                  {"r03", true, true, 3U},
                  {"r04", true, true, 2U},
                  {"r05", false, true, 3U},
                  {"r06", true, true, 2U}},
                 {});
  CheckPieceBook("zabs",
                 {{"a01", true, true, 4U},
                  {"a02", true, true, 4U},
                  {"a03", true, true, 4U},
                  {"a04", true, true, 4U},
                  {"a05", true, true, 1U},
                  {"a06", true, true, 1U},
                  {"a07", true, true, 1U},
                  {"a08", true, true, 1U},
                  {"a09", true, true, 8U},
                  {"a10", true, true, 8U},
                  {"a11", true, true, 8U},
                  {"a12", true, true, 8U}},
                 {});
  CheckPieceBook("zmix",
                 {{"m01", true, true, 4U},
                  {"m02", true, true, 4U},
                  {"m03", true, true, 4U},
                  {"m04", true, true, 4U},
                  {"m05", true, true, 1U},
                  {"m06", true, true, 1U},
                  {"m07", true, true, 1U},
                  {"m08", true, true, 1U},
                  {"m09", true, true, 8U},
                  {"m10", true, true, 8U},
                  {"m11", true, true, 8U},
                  {"m12", true, true, 8U}},
                 {});
  CheckPieceBook("zrel",
                 {{"r01", true, true, 4U},
                  {"r02", true, true, 4U},
                  {"r03", true, true, 4U},
                  {"r04", true, true, 4U},
                  {"r05", true, true, 1U},
                  {"r06", true, true, 1U},
                  {"r07", true, true, 1U},
                  {"r08", true, true, 1U},
                  {"r09", true, true, 8U},
                  {"r10", true, true, 8U},
                  {"r11", true, true, 8U},
                  {"r12", true, true, 8U}},
                 {});
}

// A format an edit cannot touch keeps the whole-line handling it had: its
// formulas rewritten through the edit and its ranges shifted. Each fixture
// sheet is edited wholly past its formats and wholly before them.
void CheckUntouchedFormats(const std::string& stem) {
  for (const bool row_axis : {true, false}) {
    for (const bool before_all : {false, true}) {
      Workbook wb = Load(ReadFixture("cf_piece_edit/" + stem + "_authored.xlsx"));
      const std::uint32_t index = before_all ? 0U : (row_axis ? 60000U : 10000U);
      const std::uint32_t bound = row_axis ? Sheet::kMaxRows : Sheet::kMaxCols;
      for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
        SCOPED_TRACE(stem + " " + wb.sheet(i).name() + (row_axis ? " row " : " col ") + std::to_string(index));
        const std::vector<cf::ConditionalFormat> was = wb.sheet(i).conditional_formats();
        ASSERT_TRUE(static_cast<bool>(row_axis ? wb.insert_rows(i, index, 1U) : wb.insert_cols(i, index, 1U)));
        const std::vector<cf::ConditionalFormat>& now = wb.sheet(i).conditional_formats();
        ASSERT_EQ(now.size(), was.size());
        const parser::RowColShiftTransform shift(wb.sheet(i).name(),
                                                 row_axis ? parser::RowColAxis::kRow : parser::RowColAxis::kCol,
                                                 parser::RowColEdit::kInsert, index, 1U, /*local_means_target=*/true);
        const auto along = [row_axis](CellAddress at) { return row_axis ? at.row : at.col; };
        for (std::size_t k = 0; k < was.size(); ++k) {
          const bool far_edge = std::any_of(was[k].sqref.begin(), was[k].sqref.end(),
                                            [&](const cf::CFCellRange& r) { return along(r.last) == bound - 1U; });
          if (!far_edge) {
            ASSERT_EQ(now[k].sqref.size(), was[k].sqref.size());
            for (std::size_t r = 0; r < was[k].sqref.size(); ++r) {
              const std::uint32_t first = along(was[k].sqref[r].first);
              const std::uint32_t last = along(was[k].sqref[r].last);
              EXPECT_EQ(along(now[k].sqref[r].first), first + (first >= index ? 1U : 0U));
              EXPECT_EQ(along(now[k].sqref[r].last), last + (last >= index ? 1U : 0U));
            }
          }
          ASSERT_EQ(now[k].rules.size(), was[k].rules.size());
          for (std::size_t r = 0; r < was[k].rules.size(); ++r) {
            EXPECT_EQ(now[k].rules[r].priority, was[k].rules[r].priority);
            for (const auto field : {&cf::CFRule::formula1, &cf::CFRule::formula2}) {
              const std::optional<std::string>& f = was[k].rules[r].*field;
              ASSERT_EQ((now[k].rules[r].*field).has_value(), f.has_value());
              if (f.has_value()) {
                EXPECT_EQ(*(now[k].rules[r].*field), parser::rewrite_formula(*f, shift).text);
              }
            }
          }
        }
      }
    }
  }
}

TEST(CfSqrefExcelGapFixture, AFormatTheEditCannotTouchKeepsItsText) {
  for (const char* stem : {"asym1", "asym2", "dord", "splt", "refb", "refc"}) {
    CheckUntouchedFormats(stem);
  }
}

// A range absolute along the edit at both ends over several lines: a one-line
// delete that neither cuts nor moves the rule's ranges gives the rule a new
// priority only at the range's first or last line, or under a row edit at the
// line before the last; a delete that cuts the ranges does for any change.
TEST(CfSqrefExcelGapFixture, AnAbsoluteRangeDrawsAtItsEndLines) {
  CheckPieceBook("spnl7",
                 {{"l701", true, true, 19U},
                  {"l702", true, true, 20U},
                  {"l703", true, true, 21U},
                  {"l704", true, true, 22U},
                  {"l705", true, true, 23U},
                  {"l706", true, true, 24U},
                  {"l707", true, true, 25U}},
                 {});
  CheckPieceBook("spnl8",
                 {{"l801", true, true, 19U},
                  {"l802", true, true, 20U},
                  {"l803", true, true, 21U},
                  {"l804", true, true, 22U},
                  {"l805", true, true, 23U},
                  {"l806", true, true, 24U},
                  {"l807", true, true, 25U},
                  {"l808", true, true, 26U}},
                 {});
  CheckPieceBook("spnw2",
                 {{"w201", true, true, 19U},
                  {"w202", true, true, 20U},
                  {"w203", true, true, 21U},
                  {"w204", true, true, 22U},
                  {"w205", true, true, 23U}},
                 {});
  CheckPieceBook("spnw3",
                 {{"w301", true, true, 19U},
                  {"w302", true, true, 20U},
                  {"w303", true, true, 21U},
                  {"w304", true, true, 22U},
                  {"w305", true, true, 23U}},
                 {});
  CheckPieceBook("spnh2",
                 {{"h201", false, true, 4U},
                  {"h202", false, true, 5U},
                  {"h203", false, true, 6U},
                  {"h204", false, true, 7U},
                  {"h205", false, true, 8U}},
                 {});
  CheckPieceBook("spnh3",
                 {{"h301", false, true, 4U},
                  {"h302", false, true, 5U},
                  {"h303", false, true, 6U},
                  {"h304", false, true, 7U},
                  {"h305", false, true, 8U}},
                 {});
  CheckPieceBook("spnc7",
                 {{"c701", false, true, 4U},
                  {"c702", false, true, 5U},
                  {"c703", false, true, 6U},
                  {"c704", false, true, 7U},
                  {"c705", false, true, 8U},
                  {"c706", false, true, 9U},
                  {"c707", false, true, 10U}},
                 {});
  CheckPieceBook("spnpl",
                 {{"pl01", true, true, 22U},
                  {"pl02", true, true, 22U},
                  {"pl03", true, true, 22U},
                  {"pl04", false, true, 7U},
                  {"pl05", false, true, 7U},
                  {"pl06", false, true, 7U}},
                 {});
  CheckPieceBook(
      "spntw",
      {{"tw01", true, true, 21U}, {"tw02", true, true, 22U}, {"tw03", true, true, 23U}, {"tw04", true, true, 24U}}, {});
  CheckPieceBook("spncx",
                 {{"cx01", true, true, 19U},
                  {"cx02", true, true, 20U},
                  {"cx03", true, true, 21U},
                  {"cx04", true, true, 22U},
                  {"cx05", true, true, 23U}},
                 {});
  CheckPieceBook("spncu",
                 {{"cu01", true, true, 19U},
                  {"cu02", true, true, 21U},
                  {"cu03", true, true, 20U},
                  {"cu04", true, true, 23U},
                  {"cu05", true, true, 19U},
                  {"cu06", true, true, 20U},
                  {"cu07", true, true, 22U},
                  {"cu08", true, true, 23U},
                  {"cu09", false, true, 5U},
                  {"cu10", false, true, 6U},
                  {"cu11", false, true, 7U}},
                 {});
  CheckPieceBook("spnr5",
                 {{"r501", true, true, 19U},
                  {"r502", true, true, 20U},
                  {"r503", true, true, 21U},
                  {"r504", true, true, 22U},
                  {"r505", true, true, 23U},
                  {"r506", true, true, 19U},
                  {"r507", true, true, 20U},
                  {"r508", true, true, 21U},
                  {"r509", true, true, 22U},
                  {"r510", true, true, 23U},
                  {"r511", true, true, 19U},
                  {"r512", true, true, 20U},
                  {"r513", true, true, 21U},
                  {"r514", true, true, 22U},
                  {"r515", true, true, 23U}},
                 {});
  CheckPieceBook("spnr6",
                 {{"r601", true, true, 19U},
                  {"r602", true, true, 20U},
                  {"r603", true, true, 21U},
                  {"r604", true, true, 22U},
                  {"r605", true, true, 23U},
                  {"r606", true, true, 24U},
                  {"r607", true, true, 19U},
                  {"r608", true, true, 20U},
                  {"r609", true, true, 21U},
                  {"r610", true, true, 22U},
                  {"r611", true, true, 23U},
                  {"r612", true, true, 24U}},
                 {});
  CheckPieceBook("spncl",
                 {{"cl01", false, true, 4U},
                  {"cl02", false, true, 5U},
                  {"cl03", false, true, 6U},
                  {"cl04", false, true, 7U},
                  {"cl05", false, true, 8U},
                  {"cl06", false, true, 4U},
                  {"cl07", false, true, 5U},
                  {"cl08", false, true, 6U},
                  {"cl09", false, true, 7U},
                  {"cl10", false, true, 8U}},
                 {});
  CheckPieceBook("spnma",
                 {{"ma01", true, true, 19U},
                  {"ma02", true, true, 20U},
                  {"ma03", true, true, 21U},
                  {"ma04", true, true, 22U},
                  {"ma05", true, true, 23U},
                  {"ma06", true, true, 24U}},
                 {});
}

// A delete at the last line of a rule's range does not cut it: the rule then
// takes a new priority as under a delete that leaves its ranges whole. A delete
// at the range's first or an inner line cuts it, and gives a new priority for
// any change to an absolute reference.
TEST(CfSqrefExcelGapFixture, ADeleteAtARangesLastLineDoesNotCutIt) {
  CheckPieceBook("cutrr",
                 {{"rr01", true, true, 21U},
                  {"rr02", true, true, 21U},
                  {"rr03", true, true, 21U},
                  {"rr04", true, true, 21U},
                  {"rr05", true, true, 21U}},
                 {});
  CheckPieceBook("cutrs",
                 {{"rs01", true, true, 4U},
                  {"rs02", true, true, 5U},
                  {"rs03", true, true, 6U},
                  {"rs04", true, true, 4U},
                  {"rs05", true, true, 6U},
                  {"rs06", true, true, 8U}},
                 {});
  CheckPieceBook("cutrn", {{"rn01", true, true, 4U}, {"rn02", true, true, 5U}, {"rn03", true, true, 6U}}, {});
  CheckPieceBook("cutcr",
                 {{"cr01", false, true, 5U},
                  {"cr02", false, true, 6U},
                  {"cr03", false, true, 7U},
                  {"cr04", false, true, 6U},
                  {"cr05", false, true, 6U}},
                 {});
  CheckPieceBook("cutcs", {{"cs01", false, true, 1U}, {"cs02", false, true, 2U}, {"cs03", false, true, 3U}}, {});
  CheckPieceBook("cutmr",
                 {{"mr01", true, true, 4U},
                  {"mr02", true, true, 5U},
                  {"mr03", true, true, 6U},
                  {"mr04", true, true, 9U},
                  {"mr05", true, true, 10U},
                  {"mr06", true, true, 11U}},
                 {});
  CheckPieceBook(
      "cutmc",
      {{"mc01", false, true, 1U}, {"mc02", false, true, 3U}, {"mc03", false, true, 5U}, {"mc04", false, true, 7U}}, {});
  CheckPieceBook("cutsl",
                 {{"sl01", true, true, 4U},
                  {"sl02", true, true, 5U},
                  {"sl03", true, true, 6U},
                  {"sl04", false, true, 1U},
                  {"sl05", false, true, 3U}},
                 {});
  CheckPieceBook("cutrh",
                 {{"rh01", true, true, 19U},
                  {"rh02", true, true, 20U},
                  {"rh03", true, true, 24U},
                  {"rh04", true, true, 25U},
                  {"rh05", false, true, 4U},
                  {"rh06", false, true, 5U},
                  {"rh07", false, true, 9U},
                  {"rh08", false, true, 10U}},
                 {});
}

// A reference far from the anchor cuts the range only where it crosses the
// edit line, however far it reaches. The re-created rule takes the third new
// priority, as Excel gives it (`insrow` sheet q306 below).
TEST(CfSqrefExcelGapFixture, ALongReachRuleIsCutWhereItsReferencesCross) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{CellAddress{0U, 0U}, CellAddress{199999U, 0U}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "$A1>$A100001";
  format.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(format);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 150000U, 1U)));
  const std::vector<cf::ConditionalFormat>& now = wb.sheet(0).conditional_formats();
  ASSERT_EQ(now.size(), 2U);
  ASSERT_EQ(now[0].sqref.size(), 2U);
  EXPECT_EQ(now[0].sqref[0].first.row, 0U);
  EXPECT_EQ(now[0].sqref[0].last.row, 49999U);
  EXPECT_EQ(now[0].sqref[1].first.row, 150001U);
  EXPECT_EQ(now[0].sqref[1].last.row, 200000U);
  EXPECT_EQ(now[0].rules.front().priority, 1);
  EXPECT_EQ(now[0].rules.front().formula1, std::optional<std::string>("$A1>$A100001"));
  ASSERT_EQ(now[1].sqref.size(), 1U);
  EXPECT_EQ(now[1].sqref[0].first.row, 50000U);
  EXPECT_EQ(now[1].sqref[0].last.row, 150000U);
  EXPECT_EQ(now[1].rules.front().priority, 4);
  EXPECT_EQ(now[1].rules.front().formula1, std::optional<std::string>("$A50001>$A150002"));
}

// Re-created rules that would number past the int32 maximum renumber the sheet densely in the same order first.
TEST(CfSqrefExcelGapFixture, AnEditWhosePiecesWouldPassTheHighestPriorityRenumbersTheSheet) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{CellAddress{0U, 0U}, CellAddress{199999U, 0U}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "$A1>$A100001";
  format.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(format);
  cf::ConditionalFormat highest = format;
  highest.sqref = {cf::CFCellRange{CellAddress{0U, 1U}, CellAddress{0U, 1U}}};
  highest.rules.front().priority = std::numeric_limits<std::int32_t>::max();
  highest.rules.front().formula1 = "$B1>0";
  wb.sheet(0).mutable_conditional_formats().push_back(highest);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 150000U, 1U)));
  const std::vector<cf::ConditionalFormat>& now = wb.sheet(0).conditional_formats();
  ASSERT_EQ(now.size(), 3U);
  ASSERT_EQ(now[0].sqref.size(), 2U);
  EXPECT_EQ(now[0].sqref[0].last.row, 49999U);
  EXPECT_EQ(now[0].sqref[1].first.row, 150001U);
  EXPECT_EQ(now[0].rules.front().priority, 1);
  ASSERT_EQ(now[1].sqref.size(), 1U);
  EXPECT_EQ(now[1].sqref[0].first.col, 1U);
  EXPECT_EQ(now[1].sqref[0].first.row, 0U);
  EXPECT_EQ(now[1].rules.front().priority, 2);
  ASSERT_EQ(now[2].sqref.size(), 1U);
  EXPECT_EQ(now[2].sqref[0].first.row, 50000U);
  EXPECT_EQ(now[2].sqref[0].last.row, 150000U);
  EXPECT_EQ(now[2].rules.front().priority, 5);
  EXPECT_EQ(now[2].rules.front().formula1, std::optional<std::string>("$A50001>$A150002"));
}

// A rule held outside the model takes its place in the dense renumbering too.
TEST(CfSqrefExcelGapFixture, ARetainedRuleAtTheHighestPriorityIsRenumberedWithTheSheet) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{CellAddress{0U, 0U}, CellAddress{199999U, 0U}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "$A1>$A100001";
  format.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(format);
  wb.sheet(0).set_ext_lst_xml(
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" "
      "xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:conditionalFormattings>"
      "<x14:conditionalFormatting><x14:cfRule type=\"iconSet\" priority=\"" +
      std::to_string(std::numeric_limits<std::int32_t>::max()) +
      "\" id=\"{00000000-0000-0000-0000-000000000001}\"><x14:iconSet iconSet=\"3Arrows\">"
      "<x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>33</xm:f></x14:cfvo>"
      "<x14:cfvo type=\"percent\"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>B1</xm:sqref>"
      "</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>");
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 150000U, 1U)));
  const std::vector<cf::ConditionalFormat>& now = wb.sheet(0).conditional_formats();
  ASSERT_EQ(now.size(), 2U);
  EXPECT_EQ(now[0].rules.front().priority, 1);
  EXPECT_EQ(now[1].rules.front().priority, 5);
  EXPECT_EQ(io::x14_cf_priorities(wb.sheet(0).ext_lst_xml()), std::optional<std::vector<std::int64_t>>({2}));
}

// Span ends, one-line areas, spans with relative references beside them, inserts at span ends and multi-range cuts
// under a one-line edit, against Excel's saves of the same books.
TEST(CfSqrefExcelGapFixture, SpansAndRangeListsAreRedrawnAsExcelDoes) {
  CheckPieceBook("spanrel",
                 {{"p101", true, true, 19U},
                  {"p102", true, true, 25U},
                  {"p103", true, true, 24U},
                  {"p104", true, true, 22U},
                  {"p105", true, true, 19U},
                  {"p106", true, true, 25U},
                  {"p107", true, true, 19U}},
                 {});
  CheckPieceBook("oneline",
                 {{"p201", true, true, 19U},
                  {"p202", true, true, 19U},
                  {"p203", false, true, 12U},
                  {"p204", false, true, 12U},
                  {"p205", true, true, 20U},
                  {"p206", true, true, 19U}},
                 {});
  CheckPieceBook("spancol",
                 {{"p301", false, true, 12U},
                  {"p302", false, true, 15U},
                  {"p303", false, true, 14U},
                  {"p304", false, true, 13U},
                  {"p305", false, true, 13U},
                  {"p306", false, true, 1U},
                  {"p307", false, true, 2U}},
                 {});
  CheckPieceBook("spanrow",
                 {{"p401", true, true, 19U},
                  {"p402", true, true, 20U},
                  {"p403", true, true, 20U},
                  {"p404", true, true, 25U},
                  {"p405", true, true, 19U},
                  {"p406", true, true, 24U}},
                 {});
  CheckPieceBook("spanins",
                 {{"p501", true, false, 19U},
                  {"p502", true, false, 25U},
                  {"p503", true, false, 26U},
                  {"p504", true, false, 20U},
                  {"p505", false, false, 12U},
                  {"p506", false, false, 15U},
                  {"p507", true, false, 6U},
                  {"p508", true, false, 6U}},
                 {});
  CheckPieceBook("relacross",
                 {{"p601", true, true, 7U},
                  {"p602", true, true, 7U},
                  {"p603", true, true, 7U},
                  {"p604", true, true, 7U},
                  {"p605", true, true, 2U},
                  {"p606", true, true, 7U},
                  {"p607", true, true, 7U}},
                 {});
  CheckPieceBook("relspan",
                 {{"p701", true, true, 10U},
                  {"p702", true, true, 8U},
                  {"p703", true, true, 14U},
                  {"p704", false, true, 10U},
                  {"p705", false, true, 13U},
                  {"p706", false, true, 10U}},
                 {});
  CheckPieceBook("threerng",
                 {{"p801", true, true, 5U},
                  {"p802", true, true, 15U},
                  {"p803", true, true, 10U},
                  {"p804", true, true, 15U},
                  {"p805", true, false, 10U},
                  {"p806", true, false, 5U}},
                 {});
  CheckPieceBook("tworins",
                 {{"p901", true, false, 5U},
                  {"p902", true, false, 10U},
                  {"p903", true, false, 10U},
                  {"p904", true, false, 29U},
                  {"p905", true, true, 29U}},
                 {});
  CheckPieceBook("tworcut",
                 {{"p1001", true, true, 5U},
                  {"p1002", true, true, 5U},
                  {"p1003", true, true, 10U},
                  {"p1004", true, true, 19U},
                  {"p1005", true, true, 25U},
                  {"p1006", true, true, 24U},
                  {"p1007", true, true, 22U},
                  {"p1008", true, true, 22U}},
                 {});
}

// Inserts cutting a rule whose reference sits a distance away, references on both sides of the cell, a re-created
// rule equal to another rule, touching ranges, and shapes with two areas, another sheet or a defined name. Not
// compared: where a range joined back into its rule is placed in the rule's list, which the engine does not
// reproduce; a rule reading another sheet, saved in x14, which this comparison does not read; a sheet with no rule.
TEST(CfSqrefExcelGapFixture, RulesAreCutAndJoinedAsExcelDoes) {
  CheckPieceBook("joinrow",
                 {{"q101", true, true, 10U},
                  {"q102", true, true, 10U},
                  {"q103", true, true, 11U},
                  {"q104", true, true, 10U},
                  {"q105", true, true, 15U},
                  {"q106", true, true, 10U}},
                 {"q103", "q104", "q106"});
  CheckPieceBook("joincol",
                 {{"q201", false, true, 6U},
                  {"q202", false, true, 6U},
                  {"q203", false, true, 6U},
                  {"q204", false, true, 6U},
                  {"q205", false, true, 6U}},
                 {"q203", "q204", "q205"});
  CheckPieceBook("insrow",
                 {{"q301", true, false, 5U},
                  {"q302", true, false, 10U},
                  {"q303", true, false, 7U},
                  {"q304", true, false, 5U},
                  {"q305", true, false, 6U},
                  {"q306", true, false, 15U},
                  {"q307", true, false, 5U}},
                 {});
  CheckPieceBook("inscol",
                 {{"q401", false, false, 2U},
                  {"q402", false, false, 8U},
                  {"q403", false, false, 5U},
                  {"q404", false, false, 3U},
                  {"q405", false, false, 3U}},
                 {});
  CheckPieceBook("bothsides",
                 {{"q501", true, true, 5U},
                  {"q502", true, true, 5U},
                  {"q503", true, false, 5U},
                  {"q504", false, true, 3U},
                  {"q505", false, false, 3U},
                  {"q506", false, true, 3U},
                  {"q507", true, true, 5U}},
                 {});
  CheckPieceBook("equalrule",
                 {{"q601", true, false, 5U},
                  {"q602", true, false, 5U},
                  {"q603", true, false, 5U},
                  {"q604", true, false, 5U},
                  {"q605", true, true, 10U}},
                 {"q605"});
  CheckPieceBook("touching",
                 {{"q701", true, true, 0U},
                  {"q702", true, true, 39U},
                  {"q703", true, true, 7U},
                  {"q704", false, true, 0U},
                  {"q705", true, true, 0U},
                  {"q706", true, true, 0U},
                  {"q707", true, true, 1U}},
                 {});
  CheckPieceBook("farshape",
                 {{"q801", true, true, 20U},
                  {"q802", true, true, 24U},
                  {"q803", true, true, 5U},
                  {"q804", true, true, 5U},
                  {"q805", true, true, 19U},
                  {"q806", true, true, 5U},
                  {"q807", true, true, 19U},
                  {"q808", true, true, kNoEdit}},
                 {"q804", "q805", "q808"});
}

// Rules with ranges kept, moved and cut by one row or column edit, rows and columns, deletes and inserts, one or two
// rules on a sheet. Not compared: where a range joined back into its rule is placed in the rule's list, which the
// engine does not reproduce (ordtwo r601 and r603 differ by that alone); two rules equal in type, format and formula
// that Excel saves as one rule after the edit (ordtwo r602).
TEST(CfSqrefExcelGapFixture, KeptMovedAndCutRangesAreSavedAsExcelDoes) {
  CheckPieceBook("ordrow",
                 {{"r101", true, true, 12U},
                  {"r102", true, true, 12U},
                  {"r103", true, true, 12U},
                  {"r104", true, true, 12U},
                  {"r105", true, true, 12U},
                  {"r106", true, true, 12U},
                  {"r107", true, true, 12U}},
                 {"r102", "r103", "r104", "r106"});
  CheckPieceBook("ordcol",
                 {{"r201", false, true, 9U},
                  {"r202", false, true, 9U},
                  {"r203", false, true, 9U},
                  {"r204", false, true, 9U},
                  {"r205", false, true, 9U},
                  {"r206", false, true, 9U},
                  {"r207", false, true, 9U}},
                 {"r204"});
  CheckPieceBook(
      "ordinsrow",
      {{"r301", true, false, 12U}, {"r302", true, false, 12U}, {"r303", true, false, 12U}, {"r304", true, false, 12U}},
      {});
  CheckPieceBook(
      "ordinscol",
      {{"r401", false, false, 9U}, {"r402", false, false, 9U}, {"r403", false, false, 9U}, {"r404", false, false, 9U}},
      {});
  CheckPieceBook("ordrel",
                 {{"r501", true, true, 9U},
                  {"r502", true, true, 9U},
                  {"r503", true, true, 9U},
                  {"r504", false, true, 6U},
                  {"r505", false, true, 6U},
                  {"r506", true, true, 9U}},
                 {});
  CheckPieceBook("ordtwo", {{"r601", true, true, 12U}, {"r602", true, true, 12U}, {"r603", true, true, 9U}},
                 {"r601", "r602", "r603"});
  CheckPieceBook("ordmany",
                 {{"r701", true, true, 12U},
                  {"r702", true, true, 12U},
                  {"r703", true, true, 3U},
                  {"r704", true, true, 12U},
                  {"r705", true, true, 12U}},
                 {"r701", "r702"});
  CheckPieceBook("ordends",
                 {{"r801", true, true, 12U},
                  {"r802", true, true, 12U},
                  {"r803", true, true, 12U},
                  {"r804", true, true, 12U},
                  {"r805", true, true, 12U}},
                 {"r801", "r802", "r804", "r805"});
}

// Two rules equal in type, format and formula on one sheet, saved with no edit and after one row or column delete or
// insert that cuts, moves or leaves their ranges. Not compared: sheets where Excel moves ranges between the two rules
// in a way the engine does not (see cf_equal_rules_joined_after_edit).
TEST(CfSqrefExcelGapFixture, EqualRulesAroundALineEditAreSavedAsExcelDoes) {
  CheckPieceBook("eqdelrow",
                 {{"e101", true, true, kNoEdit},
                  {"e102", true, true, 12U},
                  {"e103", true, true, 12U},
                  {"e104", true, true, 12U},
                  {"e105", true, true, 12U},
                  {"e106", true, true, 12U},
                  {"e107", true, true, 12U},
                  {"e108", true, true, 12U},
                  {"e109", true, true, 12U},
                  {"e110", true, true, 12U},
                  {"e111", true, true, 12U},
                  {"e112", true, true, 12U},
                  {"e113", true, true, 12U}},
                 {"e102", "e103", "e104", "e106", "e107", "e109", "e110", "e111", "e113"});
  CheckPieceBook("eqdelcol",
                 {{"e201", false, true, 9U},
                  {"e202", false, true, 9U},
                  {"e203", false, true, 9U},
                  {"e204", false, true, 9U},
                  {"e205", false, true, 9U},
                  {"e206", false, true, 9U},
                  {"e207", false, true, 9U},
                  {"e208", false, true, 9U},
                  {"e209", false, true, 9U},
                  {"e210", false, true, 9U},
                  {"e211", false, true, 9U}},
                 {"e201", "e202", "e203", "e205", "e206", "e208", "e209", "e210"});
  CheckPieceBook("eqinsrow",
                 {{"e301", true, false, 12U},
                  {"e302", true, false, 12U},
                  {"e303", true, false, 12U},
                  {"e304", true, false, 12U},
                  {"e305", true, false, 12U},
                  {"e306", true, false, 12U},
                  {"e307", true, false, 12U},
                  {"e308", true, false, 12U}},
                 {"e301", "e302", "e303", "e305", "e306"});
  CheckPieceBook("eqinscol",
                 {{"e401", false, false, 9U},
                  {"e402", false, false, 9U},
                  {"e403", false, false, 9U},
                  {"e404", false, false, 9U},
                  {"e405", false, false, 9U},
                  {"e406", false, false, 9U},
                  {"e407", false, false, 9U},
                  {"e408", false, false, 9U}},
                 {"e401", "e402", "e403", "e405", "e406"});
}

// Rules equal in type, format and formula on one sheet, opened and saved with no edit: ranges touching only at a
// corner or overlapping without forming a rectangle, and rules that differ in format or stopIfTrue. Not compared:
// sheets where Excel moves single ranges between equal rules on open (see cf_equal_rules_joined_on_open); every
// omthree sheet shows it, so that book is evidence only.
TEST(CfSqrefExcelGapFixture, EqualRulesOpenedAndSavedAsExcelDoes) {
  CheckPieceBook("ompair",
                 {{"o101", true, true, kNoEdit},
                  {"o102", true, true, kNoEdit},
                  {"o103", true, true, kNoEdit},
                  {"o104", true, true, kNoEdit},
                  {"o105", true, true, kNoEdit},
                  {"o106", true, true, kNoEdit},
                  {"o107", true, true, kNoEdit},
                  {"o108", true, true, kNoEdit}},
                 {"o101", "o102", "o103", "o105", "o107", "o108"});
  CheckPieceBook("omthree",
                 {{"o201", true, true, kNoEdit},
                  {"o202", true, true, kNoEdit},
                  {"o203", true, true, kNoEdit},
                  {"o204", true, true, kNoEdit},
                  {"o205", true, true, kNoEdit},
                  {"o206", true, true, kNoEdit}},
                 {"o201", "o202", "o203", "o204", "o205", "o206"});
  CheckPieceBook("omctl", {{"o301", true, true, kNoEdit}, {"o302", true, true, kNoEdit}, {"o303", true, true, kNoEdit}},
                 {"o303"});
  CheckPieceBook("ompaircol",
                 {{"o401", true, true, kNoEdit},
                  {"o402", true, true, kNoEdit},
                  {"o403", true, true, kNoEdit},
                  {"o404", true, true, kNoEdit},
                  {"o405", true, true, kNoEdit},
                  {"o406", true, true, kNoEdit},
                  {"o407", true, true, kNoEdit},
                  {"o408", true, true, kNoEdit}},
                 {"o401", "o402", "o403", "o405", "o407", "o408"});
}

// Equal validations, opened and saved with no edit: adjacent ones that differ in formula or in showing the error
// message stay apart. Not compared: sheets where Excel joins equal validations on open (see
// validation_equal_joined_on_open); every dvoverlap and dvsame sheet shows it, so those books are evidence only.
TEST(CfSqrefExcelGapFixture, EqualValidationsOpenedAndSavedAsExcelDoes) {
  CheckPieceBook("dvopen",
                 {{"p01", true, true, kNoEdit},
                  {"p02", true, true, kNoEdit},
                  {"p03", true, true, kNoEdit},
                  {"p04", true, true, kNoEdit},
                  {"p05", true, true, kNoEdit},
                  {"p06", true, true, kNoEdit},
                  {"p07", true, true, kNoEdit},
                  {"p08", true, true, kNoEdit},
                  {"p09", true, true, kNoEdit},
                  {"p10", true, true, kNoEdit},
                  {"p11", true, true, kNoEdit},
                  {"p12", true, true, kNoEdit},
                  {"p13", true, true, kNoEdit}},
                 {"p01", "p02", "p03", "p04", "p05", "p06", "p09", "p10", "p11", "p12", "p13"});
  CheckPieceBook("dvoverlap", {{"q01", true, true, kNoEdit}}, {"q01"});
  CheckPieceBook("dvsame", {{"q02", true, true, kNoEdit}}, {"q02"});
}

struct BandEdit {
  const char* sheet;
  const char* range;
  CellShift shift;
};

// Applies one Delete Cells or Insert Cells per sheet to `<stem>_authored.xlsx` and compares every sheet but `open`
// with the book Excel saved after the same edits.
void CheckBandBook(const std::string& stem, const std::vector<BandEdit>& edits, const std::vector<std::string>& open) {
  const std::string dir = "cf_piece_edit/";
  const std::vector<std::uint8_t> after = ReadFixture(dir + stem + "_excel_saved.xlsx");
  Workbook wb = Load(ReadFixture(dir + stem + "_authored.xlsx"));
  ASSERT_EQ(wb.sheet_count(), edits.size());
  for (std::size_t i = 0; i < edits.size(); ++i) {
    const BandEdit& e = edits[i];
    ASSERT_EQ(wb.sheet(i).name(), e.sheet);
    const bool removes = e.shift == CellShift::kUp || e.shift == CellShift::kLeft;
    const auto done = removes ? wb.delete_cells(i, Rect(e.range), e.shift) : wb.insert_cells(i, Rect(e.range), e.shift);
    ASSERT_TRUE(static_cast<bool>(done)) << e.sheet;
  }
  const std::vector<std::uint8_t> saved = Save(wb);
  for (std::size_t i = 0; i < edits.size(); ++i) {
    if (std::find(open.begin(), open.end(), edits[i].sheet) != open.end()) {
      continue;
    }
    SCOPED_TRACE(edits[i].sheet);
    const std::vector<std::string> excel = SheetText(ZipEntry(after, SheetPart(i)));
    ASSERT_FALSE(excel.empty());
    EXPECT_EQ(SheetText(ZipEntry(saved, SheetPart(i))), excel);
  }
}

// Validations and their conditional-format twins under a Delete Cells or Insert Cells band across them. Compared: an
// absolute reference, whose formula the band leaves as it was. Not compared: relative references, which Excel
// re-adjusts per piece (see validation_cf_band_edit_per_piece).
TEST(CfSqrefExcelGapFixture, ABandEditAcrossValidationsAndRulesIsSavedAsExcelDoes) {
  CheckBandBook("dvband",
                {{"b01", "D3:D4", CellShift::kUp},
                 {"tb01", "D3:D4", CellShift::kUp},
                 {"b02", "C3:D4", CellShift::kUp},
                 {"tb02", "C3:D4", CellShift::kUp},
                 {"b03", "D3:D4", CellShift::kUp},
                 {"tb03", "D3:D4", CellShift::kUp},
                 {"b04", "D3:D4", CellShift::kDown},
                 {"tb04", "D3:D4", CellShift::kDown},
                 {"b05", "C4:D4", CellShift::kLeft},
                 {"tb05", "C4:D4", CellShift::kLeft},
                 {"b06", "D3:D4", CellShift::kUp},
                 {"tb06", "D3:D4", CellShift::kUp}},
                {"b01", "tb01", "b02", "tb02", "b03", "tb03", "b04", "tb04", "b05", "tb05"});
}

// Validations and their conditional-format twins under a two-line delete or insert, rows and columns. Not compared:
// sheets where the first piece changes form while a later one keeps it, which Excel writes first for a validation
// (see validation_piece_order_first_piece_changed); the rule twins of those sheets are compared.
TEST(CfSqrefExcelGapFixture, ValidationsAreCutOverSeveralLinesAsRulesAre) {
  CheckPieceBook("dvlinesrow",
                 {{"m01", true, true, 2U, 2U},
                  {"tm01", true, true, 2U, 2U},
                  {"m02", true, false, 2U, 2U},
                  {"tm02", true, false, 2U, 2U},
                  {"m03", true, true, 2U, 2U},
                  {"tm03", true, true, 2U, 2U},
                  {"m04", true, true, 2U, 2U},
                  {"tm04", true, true, 2U, 2U},
                  {"m05", true, true, 0U, 2U},
                  {"tm05", true, true, 0U, 2U},
                  {"m06", true, true, 2U, 2U},
                  {"tm06", true, true, 2U, 2U},
                  {"m07", true, true, 2U, 2U},
                  {"tm07", true, true, 2U, 2U},
                  {"m08", true, true, 2U, 2U},
                  {"tm08", true, true, 2U, 2U}},
                 {"m06"});
  CheckPieceBook("dvlinescol",
                 {{"n01", false, true, 2U, 2U},
                  {"tn01", false, true, 2U, 2U},
                  {"n02", false, false, 2U, 2U},
                  {"tn02", false, false, 2U, 2U},
                  {"n03", false, true, 2U, 2U},
                  {"tn03", false, true, 2U, 2U},
                  {"n04", false, true, 2U, 2U},
                  {"tn04", false, true, 2U, 2U},
                  {"n05", false, true, 0U, 2U},
                  {"tn05", false, true, 0U, 2U},
                  {"n06", false, true, 2U, 2U},
                  {"tn06", false, true, 2U, 2U}},
                 {"n06"});
}

// A validation over several ranges, one or two of them cut by a one-line edit: its kept ranges join and keep their
// order as a rule's do. Not compared: k02, where two cut ranges join back (see cf_rejoined_range_list_position).
TEST(CfSqrefExcelGapFixture, AValidationKeepsItsRangesAsARuleDoes) {
  CheckPieceBook("dvkept",
                 {{"k01", true, true, 2U},
                  {"k02", true, true, 2U},
                  {"k03", true, true, 2U},
                  {"k04", true, true, 2U},
                  {"k05", true, false, 3U},
                  {"k06", false, true, 2U},
                  {"k07", false, true, 2U}},
                 {"k02"});
}

// A one-line or two-line edit that changes a validation's first piece: from a two-piece source Excel writes the kept
// list first, as Formulon does. Not compared: the one-piece sources, where Excel writes the changed piece first (see
// validation_piece_order_first_piece_changed).
TEST(CfSqrefExcelGapFixture, AValidationsKeptListGoesFirstFromATwoPieceSource) {
  CheckPieceBook("dvorderrow",
                 {{"o01", true, true, 2U},
                  {"o02", true, true, 2U, 2U},
                  {"o03", true, true, 2U},
                  {"o04", true, true, 2U},
                  {"o05", true, true, 2U, 2U}},
                 {"o01", "o02", "o04", "o05"});
  CheckPieceBook("dvordercol",
                 {{"c01", false, true, 2U},
                  {"c02", false, true, 2U, 2U},
                  {"c03", false, true, 2U},
                  {"c04", false, true, 2U},
                  {"c05", false, true, 2U, 2U}},
                 {"c01", "c02", "c04", "c05"});
}

struct LostReferenceCase {
  const char* written;
  std::uint32_t first_row;
  std::uint32_t first_col;
  std::uint32_t last_row;
  std::uint32_t last_col;
  bool by_column;
  std::uint32_t at;
  std::uint32_t count;
  std::uint32_t kept_first_row;
  std::uint32_t kept_first_col;
};

// A rule whose range survives an edit that deletes the one cell it reads keeps its priority and range, and
// its formula reads #REF!, as in Excel's saved books.
TEST(CfSqrefExcelGapFixture, AKeptRuleReadsRefWhereItsOnlyCellIsDeleted) {
  const LostReferenceCase cases[] = {
      {"A$1>0", 1U, 1U, 4U, 1U, false, 0U, 1U, 0U, 1U},  {"$A$1>0", 1U, 1U, 4U, 1U, false, 0U, 1U, 0U, 1U},
      {"$A1>0", 1U, 1U, 1U, 4U, true, 0U, 1U, 1U, 0U},   {"$A$1>0", 1U, 1U, 1U, 4U, true, 0U, 1U, 1U, 0U},
      {"$A$2>0", 3U, 1U, 6U, 1U, false, 1U, 1U, 2U, 1U}, {"A$2>0", 3U, 1U, 6U, 1U, false, 1U, 1U, 2U, 1U},
  };
  for (const LostReferenceCase& c : cases) {
    SCOPED_TRACE(c.written);
    Workbook wb = Workbook::create();
    cf::ConditionalFormat format;
    format.sqref.push_back(cf::CFCellRange{CellAddress{c.first_row, c.first_col}, CellAddress{c.last_row, c.last_col}});
    cf::CFRule rule;
    rule.type = cf::RuleType::Expression;
    rule.priority = 1;
    rule.formula1 = std::string(c.written);
    format.rules.push_back(rule);
    wb.sheet(0).mutable_conditional_formats().push_back(format);
    if (c.by_column) {
      ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, c.at, c.count)));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, c.at, c.count)));
    }
    const std::vector<cf::ConditionalFormat>& now = wb.sheet(0).conditional_formats();
    ASSERT_EQ(now.size(), 1U);
    ASSERT_EQ(now[0].sqref.size(), 1U);
    EXPECT_EQ(now[0].sqref[0].first.row, c.kept_first_row);
    EXPECT_EQ(now[0].sqref[0].first.col, c.kept_first_col);
    EXPECT_EQ(now[0].rules.front().priority, 1);
    EXPECT_EQ(now[0].rules.front().formula1, std::optional<std::string>("#REF!>0"));
  }
}

// An insert above a range or a reference reaching the sheet's last row moves its first row and keeps the last row
// there, as the row shift does for every other range.
TEST(CfSqrefExcelGapFixture, AnInsertKeepsARangeReachingTheLastRow) {
  const std::uint32_t last = Sheet::kMaxRows - 1U;
  Workbook wb = Workbook::create();
  cf::ConditionalFormat to_end;
  to_end.sqref.push_back(cf::CFCellRange{CellAddress{9U, 0U}, CellAddress{last, 0U}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "A10>0";
  to_end.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(to_end);
  cf::ConditionalFormat reads_to_end;
  reads_to_end.sqref.push_back(cf::CFCellRange{CellAddress{9U, 1U}, CellAddress{19U, 1U}});
  rule.priority = 2;
  rule.formula1 = "SUM($A$10:$A$1048576)>0";
  reads_to_end.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(reads_to_end);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 4U, 1U)));
  const std::vector<cf::ConditionalFormat>& now = wb.sheet(0).conditional_formats();
  ASSERT_EQ(now.size(), 2U);
  ASSERT_EQ(now[0].sqref.size(), 1U);
  EXPECT_EQ(now[0].sqref[0].first.row, 10U);
  EXPECT_EQ(now[0].sqref[0].last.row, last);
  EXPECT_EQ(now[0].rules.front().priority, 1);
  EXPECT_EQ(now[0].rules.front().formula1, std::optional<std::string>("A11>0"));
  ASSERT_EQ(now[1].sqref.size(), 1U);
  EXPECT_EQ(now[1].sqref[0].first.row, 10U);
  EXPECT_EQ(now[1].sqref[0].last.row, 20U);
  EXPECT_EQ(now[1].rules.front().priority, 2);
  EXPECT_EQ(now[1].rules.front().formula1, std::optional<std::string>("SUM($A$11:$A$1048576)>0"));
}

// An insert reaching past the grid edge covers inserted cells up to the last row or column only, in a rule's range
// and a validation's alike.
TEST(CfSqrefExcelGapFixture, InheritedCellsStopAtTheGridEdge) {
  for (const bool row_axis : {true, false}) {
    for (const std::uint32_t count : {5U, 0xFFFFFFFFU}) {
      SCOPED_TRACE(std::string(row_axis ? "rows " : "columns ") + std::to_string(count));
      const std::uint32_t last = (row_axis ? Sheet::kMaxRows : Sheet::kMaxCols) - 1U;
      const CellAddress cell = row_axis ? CellAddress{last - 1U, 0U} : CellAddress{0U, last - 1U};
      Workbook wb = Workbook::create();
      cf::ConditionalFormat format;
      format.sqref.push_back(cf::CFCellRange{cell, cell});
      cf::CFRule rule;
      rule.type = cf::RuleType::Top10;
      rule.priority = 1;
      format.rules.push_back(rule);
      wb.sheet(0).mutable_conditional_formats().push_back(format);
      DataValidation validation;
      validation.ranges.push_back(MergeRange{cell.row, cell.col, cell.row, cell.col});
      wb.sheet(0).mutable_validations().push_back(validation);
      if (row_axis) {
        ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, last, count)));
      } else {
        ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, last, count)));
      }
      const MergeRange want{cell.row, cell.col, row_axis ? last : 0U, row_axis ? 0U : last};
      const auto expect_want = [&want](const MergeRange& got) {
        EXPECT_EQ(got.first_row, want.first_row);
        EXPECT_EQ(got.first_col, want.first_col);
        EXPECT_EQ(got.last_row, want.last_row);
        EXPECT_EQ(got.last_col, want.last_col);
      };
      const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
      ASSERT_EQ(formats.size(), 1U);
      ASSERT_EQ(formats[0].sqref.size(), 1U);
      expect_want(cf::merge_range_of(formats[0].sqref[0]));
      const std::vector<DataValidation>& validations = wb.sheet(0).validations();
      ASSERT_EQ(validations.size(), 1U);
      ASSERT_EQ(validations[0].ranges.size(), 1U);
      expect_want(validations[0].ranges[0]);
    }
  }
}

}  // namespace
}  // namespace formulon
