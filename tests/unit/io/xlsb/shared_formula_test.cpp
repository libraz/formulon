// Shared formulas in `.xlsb`: every member of a `BrtShrFmla` group holds a lone `PtgExp`, and the group's
// tokens resolve against each member. Against the Excel-saved `xlsb_shared_formula_groups.xlsb` (one sheet per
// way of making a group; Excel writes `BrtShrFmla` for the 2-D block on sheet `blk` and individual formulas for
// the single-column groups) and against synthetic sheets for the record orders Excel does not produce.

#include <cstddef>
#include <cstdint>
#include <deque>
#include <functional>
#include <iterator>
#include <map>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/sheet_reader.h"
#include "io/sst_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/sheet_reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "merge_range.h"
#include "reader_test_helpers.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "table.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace reader_test_support;

struct Expect {
  std::uint32_t row;
  std::uint32_t col;
  const char* formula;
  double value;
};

// Sheet `blk`: =A2*10 entered over C2:E3 (A = 1, 2; B = 10, 20).
const Expect kBlock[] = {
    {1, 2, "=A2*10", 10.0}, {1, 3, "=B2*10", 100.0}, {1, 4, "=C2*10", 100.0},
    {2, 2, "=A3*10", 20.0}, {2, 3, "=B3*10", 200.0}, {2, 4, "=C3*10", 200.0},
};

Workbook LoadFixture(std::uint32_t* undecoded = nullptr) {
  const std::vector<std::uint8_t> bytes =
      ReadFixtureFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_shared_formula_groups.xlsb");
  auto result = read_xlsb(test::span_of(bytes));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  if (!result) {
    return Workbook::create_empty();
  }
  if (undecoded != nullptr) {
    *undecoded = result.value().undecoded_formula_count;
  }
  return std::move(result.value().workbook);
}

void ExpectBlock(const Workbook& wb, bool values) {
  const Sheet* sheet = wb.sheet_by_name("blk");
  ASSERT_NE(sheet, nullptr);
  for (const Expect& e : kBlock) {
    SCOPED_TRACE(e.formula);
    const Cell* cell = sheet->cell_at(e.row, e.col);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->formula_text, e.formula);
    if (values) {
      ASSERT_TRUE(cell->cached_value.is_number());
      EXPECT_EQ(cell->cached_value.as_number(), e.value);
    }
  }
}

TEST(XlsbSharedFormula, BlockMembersLoadTheirOwnFormulaAndCachedValue) {
  std::uint32_t undecoded = 1;
  const Workbook wb = LoadFixture(&undecoded);
  EXPECT_EQ(undecoded, 0U);
  ExpectBlock(wb, /*values=*/true);
  // A single-column group, written as individual formulas, loads as before.
  const Sheet* rng = wb.sheet_by_name("rng");
  ASSERT_NE(rng, nullptr);
  ASSERT_NE(rng->cell_at(3, 2), nullptr);
  EXPECT_EQ(rng->cell_at(3, 2)->formula_text, "=A4*10");
}

TEST(XlsbSharedFormula, BlockMembersRecalculate) {
  Workbook wb = LoadFixture();
  const std::size_t blk = wb.sheet_index_by_name("blk");
  ASSERT_NE(blk, Workbook::kNoSheet);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(blk, 1, 0, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Sheet& sheet = wb.sheet(blk);
  ASSERT_TRUE(sheet.cell_at(1, 2)->cached_value.is_number());
  EXPECT_EQ(sheet.cell_at(1, 2)->cached_value.as_number(), 50.0);
  EXPECT_EQ(sheet.cell_at(1, 4)->cached_value.as_number(), 500.0);
  EXPECT_EQ(sheet.cell_at(2, 4)->cached_value.as_number(), 200.0);
}

TEST(XlsbSharedFormula, BlockMembersSurviveAResave) {
  const Workbook wb = LoadFixture();
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb));
  auto again = read_xlsb(test::span_of(xlsb.value()));
  ASSERT_TRUE(static_cast<bool>(again));
  ExpectBlock(again.value().workbook, /*values=*/true);
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  auto opened = read_ooxml(test::span_of(xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(opened));
  ExpectBlock(opened.value().workbook, /*values=*/true);
}

// A written sheet as its records lay it out: each cell's kind by "row,col" ("V" a value, "F" its own tokens,
// "E<row>,<col>" a lone PtgExp naming that cell), and each BrtShrFmla as "<ref> after <cell>: <rgce hex>".
struct Layout {
  std::map<std::string, std::string> cells;
  std::vector<std::string> shared;
};

std::string Hex(ByteSpan bytes) {
  static const char kDigits[] = "0123456789abcdef";
  std::string out;
  for (std::size_t i = 0; i < bytes.size; ++i) {
    out += kDigits[bytes.data[i] >> 4U];
    out += kDigits[bytes.data[i] & 0xFU];
  }
  return out;
}

std::uint32_t U32At(ByteSpan p, std::size_t at) {
  return static_cast<std::uint32_t>(p.data[at]) | static_cast<std::uint32_t>(p.data[at + 1U]) << 8U |
         static_cast<std::uint32_t>(p.data[at + 2U]) << 16U | static_cast<std::uint32_t>(p.data[at + 3U]) << 24U;
}

Layout ReadLayout(const std::vector<std::uint8_t>& package, std::size_t sheet) {
  Layout out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/worksheets/sheet" + std::to_string(sheet + 1U) + ".bin");
  EXPECT_TRUE(static_cast<bool>(part));
  if (!part) {
    return out;
  }
  ByteSpan cursor = SpanOf(part.value());
  std::uint32_t row = 0;
  std::string last;
  while (cursor.size > 0U) {
    auto record = read_record(cursor);
    if (!record) {
      ADD_FAILURE() << "unreadable record";
      return out;
    }
    const ByteSpan p = record.value().payload;
    const std::uint16_t type = record.value().type;
    if (type == 0U) {  // BrtRowHdr
      row = U32At(p, 0);
    } else if (type >= 1U && type <= 11U) {
      last = std::to_string(row) + "," + std::to_string(U32At(p, 0));
      if (type < 8U) {
        out.cells[last] = "V";
        continue;
      }
      // BrtFmlaString / Num / Bool / Error: the value, grbitFlags, then cce + rgce + cb + rgcb.
      std::size_t at = type == 8U ? 12U + 2U * U32At(p, 8) : type == 9U ? 16U : 9U;
      at += 2U;
      const std::uint32_t cce = U32At(p, at);
      const ByteSpan rgce{p.data + at + 4U, cce};
      out.cells[last] = cce == 5U && rgce.data[0] == 0x01U
                            ? "E" + std::to_string(U32At(rgce, 1)) + "," + std::to_string(U32At(p, at + 4U + cce + 4U))
                            : "F";
    } else if (type == 427U) {  // BrtShrFmla
      const std::uint32_t cce = U32At(p, 16);
      out.shared.push_back(std::to_string(U32At(p, 0)) + "," + std::to_string(U32At(p, 8)) + ":" +
                           std::to_string(U32At(p, 4)) + "," + std::to_string(U32At(p, 12)) + " after " + last + ": " +
                           Hex(ByteSpan{p.data + 20U, cce}));
    }
  }
  return out;
}

TEST(XlsbSharedFormula, ResaveWritesEveryGroupAsExcelWroteIt) {
  const std::vector<std::uint8_t> excel =
      ReadFixtureFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_shared_formula_groups.xlsb");
  const Workbook wb = LoadFixture();
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved));
  for (std::size_t sheet = 0; sheet < wb.sheet_count(); ++sheet) {
    SCOPED_TRACE(wb.sheet(sheet).name());
    const Layout want = ReadLayout(excel, sheet);
    const Layout got = ReadLayout(saved.value(), sheet);
    EXPECT_EQ(got.cells, want.cells);
    EXPECT_EQ(got.shared, want.shared);
  }
}

// A sheet with 1..8 in A2:A9 and B2:B9, `formula_at(row, col)` written to each cell of `cells` (0-based) and, with
// `group`, those cells a shared group over it.
Workbook GroupBookOf(const std::vector<std::pair<std::uint32_t, std::uint32_t>>& cells, const MergeRange* group,
                     const std::function<std::string(std::uint32_t, std::uint32_t)>& formula_at) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  for (std::uint32_t row = 1; row <= 8U; ++row) {
    sheet.set_cell_value(row, 0, Value::number(row));
    sheet.set_cell_value(row, 1, Value::number(row + 10U));
  }
  for (const auto& [row, col] : cells) {
    sheet.set_cell_formula(row, col, formula_at(row, col));
  }
  if (group != nullptr) {
    sheet.mutable_shared_formula_groups().push_back(SharedFormulaGroup{*group});
    for (const auto& [row, col] : cells) {
      sheet.set_cell_shared_formula_member(row, col);
    }
  }
  return wb;
}

// GroupBookOf with the formula `pattern`, `@` standing for the cell three columns left and `~` for the one two
// columns left.
Workbook GroupBook(const std::vector<std::pair<std::uint32_t, std::uint32_t>>& cells, const MergeRange* group,
                   const std::string& pattern = "=@*10") {
  return GroupBookOf(cells, group, [&pattern](std::uint32_t row, std::uint32_t col) {
    std::string text = pattern;
    for (const auto& [mark, back] : {std::pair<char, std::uint32_t>{'@', 3U}, {'~', 2U}}) {
      const std::string at = std::string(1, static_cast<char>('A' + col - back)) + std::to_string(row + 1U);
      for (std::size_t i = text.find(mark); i != std::string::npos; i = text.find(mark, i + at.size())) {
        text.replace(i, 1U, at);
      }
    }
    return text;
  });
}

std::vector<std::pair<std::uint32_t, std::uint32_t>> Cells(const MergeRange& r) {
  std::vector<std::pair<std::uint32_t, std::uint32_t>> out;
  for (std::uint32_t row = r.first_row; row <= r.last_row; ++row) {
    for (std::uint32_t col = r.first_col; col <= r.last_col; ++col) {
      out.emplace_back(row, col);
    }
  }
  return out;
}

// `PtgRefN` (value class) three columns left of the member, `PtgInt 10`, `PtgMul`, as Excel writes =A2*10 at D2.
constexpr const char* kTimesTenFromD = "4c00000000fdff1e0a0005";

// Writes `wb`, checks the layout of its first sheet against `want_shared` and the cells' kinds (`exp` names the
// master every listed cell's PtgExp names, or none for individual formulas), then that a load of the save gives
// every cell its formula back. With `reopened` unset the load keeps the saved groups and saves to the same records;
// otherwise it holds the groups Excel makes when it opens the save, and a second load and save changes nothing.
void ExpectSaved(const Workbook& wb, const std::vector<std::pair<std::uint32_t, std::uint32_t>>& cells,
                 const std::vector<std::string>& want_shared, const char* exp,
                 const std::optional<std::vector<MergeRange>>& reopened = std::nullopt) {
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved));
  const Layout layout = ReadLayout(saved.value(), 0);
  EXPECT_EQ(layout.shared, want_shared);
  for (const auto& [row, col] : cells) {
    EXPECT_EQ(layout.cells.at(std::to_string(row) + "," + std::to_string(col)), exp != nullptr ? exp : "F")
        << row << "," << col;
  }
  auto loaded = read_xlsb(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded));
  const Sheet& back = loaded.value().workbook.sheet(0);
  for (const auto& [row, col] : cells) {
    ASSERT_NE(back.cell_at(row, col), nullptr);
    EXPECT_EQ(back.cell_at(row, col)->formula_text, wb.sheet(0).cell_at(row, col)->formula_text);
    bool member = exp != nullptr;
    if (reopened.has_value()) {
      member = false;
      for (const MergeRange& ref : *reopened) {
        member = member || (row >= ref.first_row && row <= ref.last_row && col >= ref.first_col && col <= ref.last_col);
      }
    }
    EXPECT_EQ(back.cell_at(row, col)->shared_formula_member, member) << row << "," << col;
  }
  auto again = write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(again));
  const Layout second = ReadLayout(again.value(), 0);
  if (!reopened.has_value()) {
    EXPECT_EQ(back.shared_formula_groups().size(), want_shared.size());
    EXPECT_EQ(second.cells, layout.cells);
    EXPECT_EQ(second.shared, layout.shared);
    return;
  }
  std::vector<MergeRange> refs;
  for (const SharedFormulaGroup& group : back.shared_formula_groups()) {
    refs.push_back(group.ref);
  }
  EXPECT_EQ(refs, *reopened);
  auto reloaded = read_xlsb(test::span_of(again.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded));
  auto third = write_xlsb(reloaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(third));
  const Layout last = ReadLayout(third.value(), 0);
  EXPECT_EQ(last.cells, second.cells);
  EXPECT_EQ(last.shared, second.shared);
}

TEST(XlsbSharedFormula, SixCellColumnIsOneRecordAfterItsMaster) {
  const MergeRange ref{1, 3, 6, 3};
  ExpectSaved(GroupBook(Cells(ref), &ref), Cells(ref), {std::string("1,3:6,3 after 1,3: ") + kTimesTenFromD}, "E1,3");
}

TEST(XlsbSharedFormula, SixCellRowIsOneRecord) {
  const MergeRange ref{1, 3, 1, 8};
  ExpectSaved(GroupBook(Cells(ref), &ref), Cells(ref), {std::string("1,3:1,8 after 1,3: ") + kTimesTenFromD}, "E1,3");
}

TEST(XlsbSharedFormula, ColumnAbsoluteCellTimesANumberIsOneRecord) {
  // =$A6*10 over E6:F8, as Excel writes it: PtgRefN with a relative row and column A kept absolute.
  const MergeRange ref{5, 4, 7, 5};
  Workbook wb = GroupBook({}, nullptr);
  Sheet& sheet = wb.sheet(0);
  for (const auto& [row, col] : Cells(ref)) {
    sheet.set_cell_formula(row, col, "=$A" + std::to_string(row + 1U) + "*10");
  }
  sheet.mutable_shared_formula_groups().push_back(SharedFormulaGroup{ref});
  for (const auto& [row, col] : Cells(ref)) {
    sheet.set_cell_shared_formula_member(row, col);
  }
  ExpectSaved(wb, Cells(ref), {"5,4:7,5 after 5,4: 4c0000000000801e0a0005"}, "E5,4");
}

TEST(XlsbSharedFormula, RowAbsoluteCellTimesANumberIsOneRecord) {
  // =A$2*10 at D2 over D2:E4, as Excel writes it: PtgRefN with row 2 kept absolute and a column offset of -3.
  const MergeRange ref{1, 3, 3, 4};
  Workbook wb = GroupBook({}, nullptr);
  Sheet& sheet = wb.sheet(0);
  for (const auto& [row, col] : Cells(ref)) {
    sheet.set_cell_formula(row, col, std::string("=") + static_cast<char>('A' + (col - 3U)) + "$2*10");
  }
  sheet.mutable_shared_formula_groups().push_back(SharedFormulaGroup{ref});
  for (const auto& [row, col] : Cells(ref)) {
    sheet.set_cell_shared_formula_member(row, col);
  }
  ExpectSaved(wb, Cells(ref), {"1,3:3,4 after 1,3: 4c01000000fd7f1e0a0005"}, "E1,3");
}

TEST(XlsbSharedFormula, AbsoluteCellTimesANumberIsOneRecord) {
  // =$A$2*10 over D2:E4, as Excel writes it: a plain PtgRef.
  const MergeRange ref{1, 3, 3, 4};
  Workbook wb = GroupBook({}, nullptr);
  Sheet& sheet = wb.sheet(0);
  for (const auto& [row, col] : Cells(ref)) {
    sheet.set_cell_formula(row, col, "=$A$2*10");
  }
  sheet.mutable_shared_formula_groups().push_back(SharedFormulaGroup{ref});
  for (const auto& [row, col] : Cells(ref)) {
    sheet.set_cell_shared_formula_member(row, col);
  }
  ExpectSaved(wb, Cells(ref), {"1,3:3,4 after 1,3: 440100000000001e0a0005"}, "E1,3");
}

TEST(XlsbSharedFormula, AbsOfACellTimesANumberIsOneRecord) {
  // =ABS(A2)*10 over D2:D7, as Excel writes it: PtgRefN, PtgFunc ABS, PtgInt 10, PtgMul.
  const MergeRange ref{1, 3, 6, 3};
  ExpectSaved(GroupBook(Cells(ref), &ref, "=ABS(@)*10"), Cells(ref),
              {"1,3:6,3 after 1,3: 4c00000000fdff4118001e0a0005"}, "E1,3");
}

TEST(XlsbSharedFormula, OverwrittenFirstRowMovesTheRecordToTheNextMember) {
  // D2:E4 with D2 and E2 overwritten: the master is D3, which the members' PtgExp name and the record follows.
  // Opening the save shrinks the group to D3:E4, too small for a record.
  const MergeRange ref{1, 3, 3, 4};
  const std::vector<std::pair<std::uint32_t, std::uint32_t>> cells = {{2, 3}, {2, 4}, {3, 3}, {3, 4}};
  ExpectSaved(GroupBook(cells, &ref), cells, {std::string("1,3:3,4 after 2,3: ") + kTimesTenFromD}, "E2,3",
              std::vector<MergeRange>{{2, 3, 3, 4}});
}

TEST(XlsbSharedFormula, GroupsBelowTheMeasuredSizeAreWrittenCellByCell) {
  const MergeRange five{1, 3, 5, 3};
  ExpectSaved(GroupBook(Cells(five), &five), Cells(five), {}, nullptr);
  // A six-cell ref with one member left.
  const MergeRange six{1, 3, 6, 3};
  const std::vector<std::pair<std::uint32_t, std::uint32_t>> one = {{1, 3}};
  ExpectSaved(GroupBook(one, &six), one, {}, nullptr);
}

TEST(XlsbSharedFormula, GroupsWithHalfTheirRefRoundedDownStillSharedAreOneRecord) {
  using Members = std::vector<std::pair<std::uint32_t, std::uint32_t>>;
  // Six cells, three members.
  const MergeRange six{1, 3, 6, 3};
  const Members three_of_six = {{1, 3}, {4, 3}, {6, 3}};
  ExpectSaved(GroupBook(three_of_six, &six), three_of_six, {std::string("1,3:6,3 after 1,3: ") + kTimesTenFromD},
              "E1,3");
  // Seven cells: three members are enough, two are not.
  const MergeRange seven{1, 3, 7, 3};
  const Members three_of_seven = {{1, 3}, {4, 3}, {7, 3}};
  ExpectSaved(GroupBook(three_of_seven, &seven), three_of_seven, {std::string("1,3:7,3 after 1,3: ") + kTimesTenFromD},
              "E1,3");
  const Members two_of_seven = {{1, 3}, {7, 3}};
  ExpectSaved(GroupBook(two_of_seven, &seven), two_of_seven, {}, nullptr);
  // Ten cells: four members are too few.
  const MergeRange ten{1, 3, 10, 3};
  const Members four_of_ten = {{1, 3}, {4, 3}, {7, 3}, {10, 3}};
  ExpectSaved(GroupBook(four_of_ten, &ten), four_of_ten, {}, nullptr);
}

TEST(XlsbSharedFormula, EveryMeasuredShapeIsOneRecord) {
  // Each formula over D2:D7 with the BrtShrFmla tokens Excel wrote for it: relative axes as offsets from the master,
  // areas, PtgAttr jumps, PtgParen, strings, booleans and constants alike.
  const MergeRange ref{1, 3, 6, 3};
  const std::pair<const char*, const char*> shapes[] = {
      {"=SUM(@:~)", "2d0000000000000000fdfffeff19100000"},
      {"=SUM(@,~,1,2)", "2c00000000fdff2c00000000feff1e01001e020042040400"},
      {"=MAX(@,~)", "2c00000000fdff2c00000000feff42020700"},
      {"=ROUND(@/3,1)", "4c00000000fdff1e0300061e0100411b00"},
      {"=ABS(@)", "4c00000000fdff411800"},
      {"=SQRT(ABS(@))", "4c00000000fdff411800411400"},
      {"=PI()*@", "4113004c00000000fdff05"},
      {"=LEN(\"abc\")+@", "1703006100620063004120004c00000000fdff03"},
      {"=SUM(A:A)-@", "2d00000000ffff0f00fd7ffd7f191000004c00000000fdff04"},
      {"=INDEX(@:~,1,1)", "2d0000000000000000fdfffeff1e01001e010042031d00"},
      {"=OFFSET(@,0,1)", "190100002c00000000fdff1e00001e010042034e00"},
      {"=COUNTIF($A$2:$A$11,@)", "25010000000a000000000000004c00000000fdff415a01"},
      {"=VLOOKUP(@,$A$2:$B$11,2,FALSE)", "4c00000000fdff25010000000a000000000001001e02001d0042046600"},
      {"=TEXT(@,\"0.0\")", "4c00000000fdff17030030002e003000413000"},
      {"=IF(@>5,~,@)", "4c00000000fdff1e05000d19020b002c00000000feff19080e002c00000000fdff1908030042030100"},
      {"=IF(@>5,\"big\",\"small\")",
       "4c00000000fdff1e05000d19020d001703006200690067001908140017050073006d0061006c006c001908030042030100"},
      {"=CHOOSE(1,@,~)", "1e010019040200060011001c002c00000000fdff19080e002c00000000feff1908030042036400"},
      {"=IFERROR(1/(@-1),#N/A)", "1e01004c00000000fdff1e0100041506198002001c2a1908020041e001"},
      {"=@*TRUE", "4c00000000fdff1d0105"},
      {"=@%", "4c00000000fdff14"},
      {"=+@", "4c00000000fdff12"},
      {"=@*1.5", "4c00000000fdff1f000000000000f83f05"},
      {"=@*100000", "4c00000000fdff1f00000000006af84005"},
      {"=@&~", "4c00000000fdff4c00000000feff08"},
      {"=@=~", "4c00000000fdff4c00000000feff0b"},
      {"=(@*10)", "4c00000000fdff1e0a000515"},
      {"=1+2", "1e01001e020003"},
      {"=\"x\"", "1701007800"},
      {"=@", "4c00000000fdff"},
      {"=-@", "4c00000000fdff13"},
      {"=10*@", "1e0a004c00000000fdff05"},
      {"=@+10", "4c00000000fdff1e0a0003"},
      {"=@*10+1", "4c00000000fdff1e0a00051e010003"},
      {"=@*10*2", "4c00000000fdff1e0a00051e020005"},
      {"=(@)*10", "4c00000000fdff151e0a0005"},
      {"=ABS((@))*10", "4c00000000fdff154118001e0a0005"},
      {"=(ABS(@))*10", "4c00000000fdff411800151e0a0005"},
      {"=SIGN(@)*10", "4c00000000fdff411a001e0a0005"},
      {"=SUM(@,1)", "2c00000000fdff1e010042020400"},
      {"=@&\"x\"", "4c00000000fdff170100780008"},
      {"=@^2", "4c00000000fdff1e020007"},
      {"=$B$2*@", "440100000001004c00000000fdff05"},
      {"=$@*10", "4c0000000000801e0a0005"},
      {"=A$2+@", "4c01000000fd7f4c00000000fdff03"},
      {"= @*10", "194000014c00000000fdff1e0a0005"},
      {"=@ * 10", "4c00000000fdff194000011e0a001940000105"},
      {"= 5", "194000011e0500"},
      {"=1.5", "1f000000000000f83f"},
      {"=RAND()*@", "19010000413f004c00000000fdff05"},
      {"=NOW()+@", "19010000414a004c00000000fdff03"},
      {"=IF(@>5,,@)", "4c00000000fdff1e05000d190205001619080e002c00000000fdff1908030042030100"},
  };
  for (const auto& [pattern, rgce] : shapes) {
    SCOPED_TRACE(pattern);
    ExpectSaved(GroupBook(Cells(ref), &ref, pattern), Cells(ref), {std::string("1,3:6,3 after 1,3: ") + rgce}, "E1,3");
  }
}

TEST(XlsbSharedFormula, DeclaredLetGroupsAreOneRecordAsExcelWritesThem) {
  // Each LET over D2:D7 with the BrtShrFmla tokens Excel wrote for its range write, its PtgName indices those of a
  // book naming only _xlfn.LET (1) and _xlpm.x (2): the use is value class at an operator or call operand and
  // reference class as the result or a SUM argument.
  const MergeRange ref{1, 3, 6, 3};
  const std::pair<const char*, const char*> shapes[] = {
      {"=LET(x,@,x>0)", "230100000023020000002c00000000fdff43020000001e00000d4204ff00"},
      {"=LET(x,@,x*2)", "230100000023020000002c00000000fdff43020000001e0200054204ff00"},
      {"=LET(x,@,x)", "230100000023020000002c00000000fdff23020000004204ff00"},
      {"=LET(x,@,ABS(x))", "230100000023020000002c00000000fdff43020000004118004204ff00"},
      {"=LET(x,@:~,SUM(x))>0", "230100000023020000002d0000000000000000fdfffeff2302000000191000004204ff001e00000d"},
      {"=LET(x,@,x)+0", "230100000023020000002c00000000fdff23020000004204ff001e000003"},
      {"=LET(x,@,(x))>0", "230100000023020000002c00000000fdff2302000000154204ff001e00000d"},
  };
  for (const auto& [pattern, rgce] : shapes) {
    SCOPED_TRACE(pattern);
    ExpectSaved(GroupBook(Cells(ref), &ref, pattern), Cells(ref), {std::string("1,3:6,3 after 1,3: ") + rgce}, "E1,3");
  }
}

TEST(XlsbSharedFormula, ShapesExcelNeverSharesAreWrittenCellByCell) {
  // An intersection or a union (PtgMemArea) and a sheet-qualified reference (Ref3d / Area3d). Opening the save groups
  // none of them, as Excel opens them.
  const MergeRange ref{1, 3, 6, 3};
  for (const char* pattern : {"=SUM(@:~ @)", "=SUM((@,~))", "=Sheet1!@*10", "=SUM(Sheet1!@:~)"}) {
    SCOPED_TRACE(pattern);
    ExpectSaved(GroupBook(Cells(ref), &ref, pattern), Cells(ref), {}, nullptr, std::vector<MergeRange>{});
  }
}

// A lone PtgInt, PtgBool, PtgErr or argument-less PtgFunc, with the BrtShrFmla body Excel writes for it.
const std::pair<const char*, const char*> kLoneTokenShapes[] = {
    {"=5", "1e0500"}, {"=TRUE", "1d01"}, {"=#N/A", "1c2a"}, {"=PI()", "411300"}};

TEST(XlsbSharedFormula, DeclaredLoneTokenGroupsAreOneRecord) {
  // Excel's save keeps a declared group whatever its body, a lone token included, as one BrtShrFmla (measured); its
  // open never forms one from free cells, so a load of the save keeps the group it was given.
  const MergeRange ref{1, 3, 6, 3};
  for (const auto& [pattern, rgce] : kLoneTokenShapes) {
    SCOPED_TRACE(pattern);
    ExpectSaved(GroupBook(Cells(ref), &ref, pattern), Cells(ref), {std::string("1,3:6,3 after 1,3: ") + rgce}, "E1,3");
  }
}

TEST(XlsbSharedFormula, DeclaredLoneTokenGroupsSurviveAnXlsxRoundTripIntoXlsb) {
  // The xlsx save writes the declared group shared, its load keeps it, and the xlsb save of that load is one record.
  const MergeRange ref{1, 3, 6, 3};
  for (const auto& [pattern, rgce] : kLoneTokenShapes) {
    SCOPED_TRACE(pattern);
    auto xlsx = write_ooxml(GroupBook(Cells(ref), &ref, pattern));
    ASSERT_TRUE(static_cast<bool>(xlsx));
    auto opened = read_ooxml(test::span_of(xlsx.value()));
    ASSERT_TRUE(static_cast<bool>(opened));
    const Sheet& sheet = opened.value().workbook.sheet(0);
    ASSERT_EQ(sheet.shared_formula_groups().size(), 1U);
    EXPECT_EQ(sheet.shared_formula_groups()[0].ref, ref);
    for (const auto& [row, col] : Cells(ref)) {
      ASSERT_NE(sheet.cell_at(row, col), nullptr);
      EXPECT_TRUE(sheet.cell_at(row, col)->shared_formula_member) << row;
    }
    auto saved = write_xlsb(opened.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved));
    EXPECT_EQ(ReadLayout(saved.value(), 0).shared, std::vector<std::string>{std::string("1,3:6,3 after 1,3: ") + rgce});
  }
}

TEST(XlsbSharedFormula, FreeLoneTokenCellsAreWrittenCellByCell) {
  // Six free cells of one lone token form no group (Excel's open never forms one), so the save writes each cell.
  const MergeRange ref{1, 3, 6, 3};
  for (const auto& [pattern, rgce] : kLoneTokenShapes) {
    SCOPED_TRACE(pattern);
    ExpectSaved(GroupBook(Cells(ref), nullptr, pattern), Cells(ref), {}, nullptr);
  }
}

TEST(XlsbSharedFormula, HeldGroupsOverMixedAnchorCellAreasStayShared) {
  // Excel's save keeps a declared group of =SUM(A$2:B2) over E2:E7 as one BrtShrFmla, though its open never groups
  // such cells (measured).
  const MergeRange measured{1, 4, 6, 4};
  ExpectSaved(
      GroupBookOf(Cells(measured), &measured,
                  [](std::uint32_t row, std::uint32_t) { return "=SUM(A$2:B" + std::to_string(row + 1U) + ")"; }),
      Cells(measured), {"1,4:6,4 after 1,4: 2d0100000000000000fc7ffdff19100000"}, "E1,4");
  // Its save keeps declared groups of =SUM($A:A) and =SUM($1:2) over D2:D7 the same way (measured).
  const MergeRange whole_axis{1, 3, 6, 3};
  ExpectSaved(GroupBookOf(Cells(whole_axis), &whole_axis, [](std::uint32_t, std::uint32_t) { return "=SUM($A:A)"; }),
              Cells(whole_axis), {"1,3:6,3 after 1,3: 2d00000000ffff0f000000fd7f19100000"}, "E1,3");
  ExpectSaved(GroupBookOf(Cells(whole_axis), &whole_axis,
                          [](std::uint32_t row, std::uint32_t) { return "=SUM($1:" + std::to_string(row + 1U) + ")"; }),
              Cells(whole_axis), {"1,3:6,3 after 1,3: 2d00000000000000000000ffbf19100000"}, "E1,3");
  // Other cell areas whose corners differ in relative / absolute flags.
  const MergeRange ref{1, 3, 6, 3};
  const std::function<std::string(std::uint32_t, std::uint32_t)> shapes[] = {
      [](std::uint32_t row, std::uint32_t) { return "=SUM($A$2:A" + std::to_string(row + 1U) + ")"; },
      [](std::uint32_t row, std::uint32_t) { return "=SUM(A$2:$B" + std::to_string(row + 1U) + ")"; },
  };
  for (std::size_t i = 0; i < std::size(shapes); ++i) {
    SCOPED_TRACE(i);
    const Workbook wb = GroupBookOf(Cells(ref), &ref, shapes[i]);
    auto saved = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(saved));
    const Layout layout = ReadLayout(saved.value(), 0);
    ASSERT_EQ(layout.shared.size(), 1U);
    EXPECT_EQ(layout.shared.front().rfind("1,3:6,3 after 1,3: ", 0), 0U);
    ExpectSaved(wb, Cells(ref), layout.shared, "E1,3");
  }
}

// A sheet with table T over A1:D7 (columns a..d, 1..6 in A2:A7, 5..10 in B2:B7, column d blank), and `formula`
// entered in D2 with `fill` filling it down column d as a calculated-column entry, or with no table and `formula`
// entered in each cell of D2:D7; calculated, so only an always-calculating formula is saved with `ca`.
Workbook ColumnBook(const std::string& formula, bool fill) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  const char* const names[] = {"a", "b", "c", "d"};
  for (std::uint32_t col = 0; col < 4U; ++col) {
    sheet.set_cell_value(0, col, Value::text(names[col]));
  }
  for (std::uint32_t row = 1; row <= 6U; ++row) {
    sheet.set_cell_value(row, 0, Value::number(row));
    sheet.set_cell_value(row, 1, Value::number(row + 4U));
  }
  if (!fill) {
    for (std::uint32_t row = 1; row <= 6U; ++row) {
      EXPECT_TRUE(wb.set_cell_formula(0, row, 3, formula).has_value());
    }
    EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    return wb;
  }
  TableMetadata table;
  table.name = "T";
  table.display_name = "T";
  table.ref = "A1:D7";
  for (const char* name : names) {
    table.columns.emplace_back();
    table.columns.back().name = name;
  }
  EXPECT_TRUE(wb.add_table(table).has_value());
  EXPECT_TRUE(wb.set_cell_formula(0, 1, 3, formula).has_value());
  EXPECT_TRUE(wb.follow_entered_table_formula(0, 1, 3).has_value());
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  return wb;
}

// The attributes of D2's <f> in the first sheet of an xlsx `package`, as written.
std::string XlsxD2FormulaAttributes(const std::vector<std::uint8_t>& package) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/worksheets/sheet1.xml");
  if (!part) {
    ADD_FAILURE() << "no sheet1.xml";
    return "?";
  }
  const std::string xml(part.value().begin(), part.value().end());
  const std::size_t cell = xml.find("<c r=\"D2\"");
  const std::size_t f = cell == std::string::npos ? cell : xml.find("<f", cell);
  const std::size_t end = f == std::string::npos ? f : xml.find('>', f);
  return end == std::string::npos ? "?" : xml.substr(f + 2U, end - f - 2U);
}

// The refs of a layout's BrtShrFmla records.
std::vector<std::string> SharedRefs(const Layout& layout) {
  std::vector<std::string> refs;
  for (const std::string& record : layout.shared) {
    refs.push_back(record.substr(0, record.find(':', record.find(" after "))));
  }
  return refs;
}

struct ColumnRow {
  const char* formula;
  bool fill;
  const char* xlsx_attributes;  // D2's <f> attributes in the xlsx save
  bool grouped;                 // D2:D7 one group in both saves
};

// Measured: a calculated-column fill groups as Excel's open groups free cells (so an area whose ends differ in `$`
// flags, a chained range and a range with a call operand stay single), and also groups one call of an argument-less
// volatile built-in; free cells of that call stay single. Both containers give the same answer.
const ColumnRow kColumnRows[] = {
    {"=A2*10", true, " t=\"shared\" ref=\"D2:D7\" si=\"0\"", true},
    {"=PI()", true, "", false},
    {"=NOW()", true, " t=\"shared\" ref=\"D2:D7\" ca=\"1\" si=\"0\"", true},
    {"=TODAY()", true, " t=\"shared\" ref=\"D2:D7\" ca=\"1\" si=\"0\"", true},
    {"=RAND()", true, " t=\"shared\" ref=\"D2:D7\" ca=\"1\" si=\"0\"", true},
    {"=SUM((A2,B2))+RAND()*0", true, " ca=\"1\"", false},
    {"=SUM($A$2:A2)", true, "", false},
    {"=SUM(A$2:A2)", true, "", false},
    {"=SUM($A2:A2)", true, "", false},
    {"=SUM(A2:B2:C2)", true, "", false},
    {"=SUM(INDEX(A:A,2):A2)", true, "", false},
    {"=TODAY()", false, " ca=\"1\"", false},
};

TEST(XlsbSharedFormula, CalculatedColumnFillsGroupAsExcelSavesThemInBothContainers) {
  for (const ColumnRow& row : kColumnRows) {
    SCOPED_TRACE(std::string(row.formula) + (row.fill ? " fill" : " free"));
    const Workbook wb = ColumnBook(row.formula, row.fill);
    for (std::uint32_t r = 1; r <= 6U; ++r) {
      ASSERT_NE(wb.sheet(0).cell_at(r, 3), nullptr) << r;
      EXPECT_EQ(wb.sheet(0).cell_at(r, 3)->shared_formula_member, row.grouped) << r;
    }
    auto xlsx = write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx));
    EXPECT_EQ(XlsxD2FormulaAttributes(xlsx.value()), row.xlsx_attributes);
    auto xlsb = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb));
    EXPECT_EQ(SharedRefs(ReadLayout(xlsb.value(), 0)),
              row.grouped ? std::vector<std::string>{"1,3:6,3 after 1,3"} : std::vector<std::string>{});
  }
}

TEST(XlsbSharedFormula, ALoadedCalculatedColumnOfAVolatileCallKeepsItsGroupInBothContainers) {
  // A file's declared column of =TODAY() is kept as it was declared by both saves of its load.
  auto declared = write_ooxml(ColumnBook("=TODAY()", true));
  ASSERT_TRUE(static_cast<bool>(declared));
  auto opened = read_ooxml(test::span_of(declared.value()));
  ASSERT_TRUE(static_cast<bool>(opened));
  const Workbook& wb = opened.value().workbook;
  ASSERT_EQ(wb.sheet(0).shared_formula_groups().size(), 1U);
  EXPECT_EQ(wb.sheet(0).shared_formula_groups()[0].ref, (MergeRange{1, 3, 6, 3}));
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  EXPECT_EQ(XlsxD2FormulaAttributes(xlsx.value()), " t=\"shared\" ref=\"D2:D7\" ca=\"1\" si=\"0\"");
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb));
  EXPECT_EQ(SharedRefs(ReadLayout(xlsb.value(), 0)), std::vector<std::string>{"1,3:6,3 after 1,3"});
}

TEST(XlsbSharedFormula, ChainedRangeStructuredReferenceAndArrayValuedShapesAreWrittenCellByCell) {
  // A range chained over three cells, a structured reference, and formulas Excel stores as single-cell arrays
  // (INDIRECT, an inline LAMBDA call, an array constant), which reach the writer marked dynamic-array: no BrtShrFmla.
  const MergeRange ref{1, 3, 6, 3};
  const auto row_text = [](const char* head, std::uint32_t row, const char* tail) {
    return std::string(head) + std::to_string(row + 1U) + tail;
  };
  constexpr std::size_t kFirstArrayValued = 2U;
  const std::function<std::string(std::uint32_t, std::uint32_t)> shapes[] = {
      [&](std::uint32_t row, std::uint32_t) {
        const std::string r = std::to_string(row + 1U);
        return "=SUM(A" + r + ":B" + r + ":C" + r + ")";
      },
      [](std::uint32_t, std::uint32_t) { return std::string("=T[@a]*10"); },
      [&](std::uint32_t row, std::uint32_t) {
        return row_text("=INDIRECT(\"B\"&ROW(A", row, "))+A") + std::to_string(row + 1U);
      },
      [&](std::uint32_t row, std::uint32_t) { return row_text("=LAMBDA(x,x*2)(A", row, ")"); },
      [&](std::uint32_t row, std::uint32_t) { return row_text("=INDEX({1,2},1)+A", row, ""); },
  };
  for (std::size_t i = 0; i < std::size(shapes); ++i) {
    SCOPED_TRACE(i);
    Workbook wb = GroupBookOf(Cells(ref), &ref, shapes[i]);
    wb.set_cell_value(0, 0, 0, Value::text("a"));
    wb.set_cell_value(0, 0, 1, Value::text("b"));
    TableMetadata table;
    table.name = "T";
    table.display_name = "T";
    table.ref = "A1:B9";
    table.columns = {TableColumn{}, TableColumn{}};
    table.columns[0].name = "a";
    table.columns[1].name = "b";
    ASSERT_TRUE(wb.add_table(table).has_value());
    for (const auto& [row, col] : Cells(ref)) {
      wb.sheet(0).set_cell_dynamic_array(row, col, i >= kFirstArrayValued);
    }
    if (i >= kFirstArrayValued) {
      // Entered in a cell of its own, the formula takes the dynamic-array mark.
      constexpr std::uint32_t kEntryRow = 10U;
      ASSERT_TRUE(wb.set_cell_formula(0, kEntryRow, ref.first_col, shapes[i](kEntryRow, ref.first_col)).has_value());
      EXPECT_TRUE(wb.sheet(0).cell_at(kEntryRow, ref.first_col)->dynamic_array);
    }
    auto saved = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(saved));
    EXPECT_TRUE(ReadLayout(saved.value(), 0).shared.empty());
  }
}

TEST(XlsbSharedFormula, ImplicitIntersectionOfAnAreaIsOneRecord) {
  const MergeRange ref{1, 3, 6, 3};
  ExpectSaved(GroupBookOf(Cells(ref), &ref,
                          [](std::uint32_t row, std::uint32_t) {
                            const std::string r = std::to_string(row + 1U);
                            return "=@A" + r + ":B" + r + "*10";
                          }),
              Cells(ref), {"1,3:6,3 after 1,3: 4d0000000000000000fdfffeff1e0a0005"}, "E1,3");
}

TEST(XlsbSharedFormula, NameAndSpillReferenceShapesAreOneRecord) {
  // Excel's tokens with the PtgName index left out: it follows the book's name table. The spill row compares the
  // PtgName token alone: its ANCHORARRAY call takes value class in a shared body where Excel writes reference class.
  const MergeRange ref{1, 3, 6, 3};
  const struct {
    const char* pattern;
    const char* before_index;
    const char* after_index;
  } shapes[] = {
      {"=nm", "43", ""},
      {"=nm+1", "43", "1e010003"},
      {"=SUM($H$2#)+@", "23", nullptr},
  };
  for (const auto& shape : shapes) {
    SCOPED_TRACE(shape.pattern);
    Workbook wb = GroupBook(Cells(ref), &ref, shape.pattern);
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "=5")));
    wb.sheet(0).set_cell_formula(1, 7, "=SEQUENCE(3)");
    auto saved = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(saved));
    const std::vector<std::string> shared = ReadLayout(saved.value(), 0).shared;
    ASSERT_EQ(shared.size(), 1U);
    const std::string head = std::string("1,3:6,3 after 1,3: ") + shape.before_index;
    constexpr std::size_t kNameIndexHex = 8U;
    EXPECT_EQ(shared[0].substr(0, head.size()), head);
    if (shape.after_index != nullptr) {
      ASSERT_EQ(shared[0].size(), head.size() + kNameIndexHex + std::string(shape.after_index).size());
      EXPECT_EQ(shared[0].substr(head.size() + kNameIndexHex), shape.after_index);
    }
  }
}

// Synthetic sheets: records in the order given, each FmlaNum cell under the row header before it.
std::vector<std::uint8_t> Exp(std::uint32_t row) {
  std::vector<std::uint8_t> rgce{0x01};
  AppendU32(rgce, row);
  return rgce;
}

// `PtgRefN` (value class) two columns left of the member, `PtgInt 10`, `PtgMul`: =<col-2><row>*10.
const std::vector<std::uint8_t> kTimesTen = {0x4C, 0x00, 0x00, 0x00, 0x00, 0xFE, 0xFF, 0x1E, 0x0A, 0x00, 0x05};

void RowHdr(std::vector<std::uint8_t>& body, std::uint32_t row) {
  std::vector<std::uint8_t> p;
  AppendU32(p, row);
  AppendRecord(body, 0, p);
}

void FmlaNum(std::vector<std::uint8_t>& body, std::uint32_t col, double cached, const std::vector<std::uint8_t>& rgce,
             const std::vector<std::uint8_t>& rgcb = {}) {
  std::vector<std::uint8_t> p;
  AppendU32(p, col);
  AppendU32(p, 0);  // iStyleRef + fPhShow
  AppendDouble(p, cached);
  p.push_back(0);
  p.push_back(0);  // grbitFlags
  AppendU32(p, static_cast<std::uint32_t>(rgce.size()));
  p.insert(p.end(), rgce.begin(), rgce.end());
  AppendU32(p, static_cast<std::uint32_t>(rgcb.size()));
  p.insert(p.end(), rgcb.begin(), rgcb.end());
  AppendRecord(body, 9, p);
}

void Real(std::vector<std::uint8_t>& body, std::uint32_t col, double v) {
  std::vector<std::uint8_t> p;
  AppendU32(p, col);
  AppendU32(p, 0);
  AppendDouble(p, v);
  AppendRecord(body, 5, p);
}

// BrtShrFmla (427) or, with `array`, BrtArrFmla (426, one flag byte after the RfX).
void RangeFormula(std::vector<std::uint8_t>& body, bool array, std::uint32_t r0, std::uint32_t r1, std::uint32_t c0,
                  std::uint32_t c1, const std::vector<std::uint8_t>& rgce) {
  std::vector<std::uint8_t> p;
  AppendU32(p, r0);
  AppendU32(p, r1);
  AppendU32(p, c0);
  AppendU32(p, c1);
  if (array) {
    AppendU8(p, 0);
  }
  AppendU32(p, static_cast<std::uint32_t>(rgce.size()));
  p.insert(p.end(), rgce.begin(), rgce.end());
  AppendU32(p, 0);
  AppendRecord(body, array ? 426 : 427, p);
}

Workbook LoadSheet(const std::vector<std::uint8_t>& data, std::uint32_t* skipped = nullptr) {
  std::vector<std::uint8_t> body;
  AppendRecord(body, 129, {});  // BrtBeginSheet
  AppendRecord(body, 145, {});  // BrtBeginSheetData
  body.insert(body.end(), data.begin(), data.end());
  AppendRecord(body, 146, {});  // BrtEndSheetData
  AppendRecord(body, 130, {});  // BrtEndSheet
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", body});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
  auto result = read_xlsb(SpanOf(BuildZip(parts)));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  if (skipped != nullptr && result) {
    *skipped = result.value().skipped_feature_count;
  }
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

// Values 1 and 2 in A1:A2; C1:C2 a shared group of =A1*10 (master C1) in the order `late` picks.
std::vector<std::uint8_t> TwoRowGroup(bool with_record, bool late) {
  std::vector<std::uint8_t> d;
  RowHdr(d, 0);
  Real(d, 0, 1.0);
  FmlaNum(d, 2, 10.0, Exp(0));
  if (with_record && !late) {
    RangeFormula(d, false, 0, 1, 2, 2, kTimesTen);
  }
  RowHdr(d, 1);
  Real(d, 0, 2.0);
  FmlaNum(d, 2, 20.0, Exp(0));
  if (with_record && late) {
    RangeFormula(d, false, 0, 1, 2, 2, kTimesTen);
  }
  return d;
}

TEST(XlsbSharedFormula, RecordAfterTheMembersStillResolvesThem) {
  const Workbook wb = LoadSheet(TwoRowGroup(true, /*late=*/true));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->formula_text, "=A1*10");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->formula_text, "=A2*10");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->cached_value.as_number(), 20.0);
}

// A follower's text is not in the file, so each copy is charged to the sheet's load budget; the master's is not.
TEST(XlsbSharedFormula, FollowerTextIsCharged) {
  std::vector<std::uint8_t> body;
  AppendRecord(body, 129, {});  // BrtBeginSheet
  AppendRecord(body, 145, {});  // BrtBeginSheetData
  const std::vector<std::uint8_t> rows = TwoRowGroup(true, /*late=*/false);
  body.insert(body.end(), rows.begin(), rows.end());
  AppendRecord(body, 146, {});  // BrtEndSheetData
  AppendRecord(body, 130, {});  // BrtEndSheet
  const auto decode = [&body](Workbook& wb, std::uint64_t max_cell_bytes) {
    std::deque<std::string> text_storage;
    std::uint32_t undecoded = 0;
    return DecodeSheetBin(body, 0, wb, SharedStringTable{}, text_storage, {wb.sheet(0).name()}, {}, {}, {}, &undecoded,
                          /*rich_values=*/nullptr, /*deferred=*/nullptr, /*verbatim_value_entries=*/std::nullopt,
                          max_cell_bytes);
  };
  // These row headers state a row number only, so none is buffered or charged.
  const std::uint64_t exact = 2U * kSheetLoadRowBytes + 4U * kSheetLoadCellBytes + std::string("=A2*10").size();
  Workbook fits = Workbook::create();
  auto ok = decode(fits, exact);
  ASSERT_TRUE(static_cast<bool>(ok)) << ok.error().context();
  EXPECT_EQ(fits.sheet(0).cell_at(1, 2)->formula_text, "=A2*10");

  Workbook over = Workbook::create();
  auto refused = decode(over, exact - 1U);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_NE(refused.error().context().find(" sheet_index=0 row=1 col=2"), std::string::npos)
      << refused.error().context();
}

TEST(XlsbSharedFormula, MemberWithoutItsRecordKeepsTheCachedValue) {
  std::uint32_t skipped = 0U;
  const Workbook wb = LoadSheet(TwoRowGroup(false, false), &skipped);
  EXPECT_EQ(skipped, 2U);
  for (std::uint32_t row = 0; row < 2; ++row) {
    const Cell* cell = wb.sheet(0).cell_at(row, 2);
    ASSERT_NE(cell, nullptr);
    EXPECT_TRUE(cell->formula_text.empty());
    EXPECT_EQ(cell->cached_value.as_number(), 10.0 * (row + 1));
  }
}

TEST(XlsbSharedFormula, MembersOfAMovedMasterResolveByTheCellTheyName) {
  // C1:D3 with C1, D1 and C2 overwritten: the master is D2, which the record follows, and C3 lies left of it.
  std::vector<std::uint8_t> at_d2;
  AppendU32(at_d2, 3);
  std::vector<std::uint8_t> d;
  RowHdr(d, 0);
  Real(d, 2, 5.0);
  Real(d, 3, 5.0);
  RowHdr(d, 1);
  Real(d, 2, 5.0);
  FmlaNum(d, 3, 0.0, Exp(1), at_d2);
  RangeFormula(d, false, 0, 2, 2, 3, kTimesTen);
  RowHdr(d, 2);
  FmlaNum(d, 2, 0.0, Exp(1), at_d2);
  FmlaNum(d, 3, 0.0, Exp(1), at_d2);
  const Workbook wb = LoadSheet(d);
  const Sheet& sheet = wb.sheet(0);
  EXPECT_EQ(sheet.cell_at(1, 3)->formula_text, "=B2*10");
  EXPECT_EQ(sheet.cell_at(2, 2)->formula_text, "=A3*10");
  EXPECT_EQ(sheet.cell_at(2, 3)->formula_text, "=B3*10");
  ASSERT_EQ(sheet.shared_formula_groups().size(), 1U);
  // Opening shrinks the stored C1:D3 to its members' bounding box.
  EXPECT_EQ(sheet.shared_formula_groups()[0].ref, (MergeRange{1, 2, 2, 3}));
  EXPECT_TRUE(sheet.cell_at(2, 2)->shared_formula_member);
  EXPECT_TRUE(sheet.cell_at(1, 2)->formula_text.empty());
}

TEST(XlsbSharedFormula, PtgExpNamingAnotherRowIsNotResolved) {
  std::vector<std::uint8_t> d;
  RowHdr(d, 0);
  FmlaNum(d, 2, 10.0, Exp(0));
  RangeFormula(d, false, 0, 1, 2, 2, kTimesTen);
  RowHdr(d, 1);
  FmlaNum(d, 2, 7.0, Exp(5));
  std::uint32_t skipped = 0U;
  const Workbook wb = LoadSheet(d, &skipped);
  EXPECT_EQ(skipped, 1U);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->formula_text, "=A1*10");
  EXPECT_TRUE(wb.sheet(0).cell_at(1, 2)->formula_text.empty());
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->cached_value.as_number(), 7.0);
}

TEST(XlsbSharedFormula, ArrayFormulaCellsAreNotTakenByASharedRecord) {
  // A legacy array formula of =7 over E1:E2 whose shells name row 0, with a shared record over the same cells
  // and row: the array formula's cells load exactly as they do without it.
  const auto sheet = [](bool with_shared) {
    std::vector<std::uint8_t> d;
    RowHdr(d, 0);
    FmlaNum(d, 4, 7.0, Exp(0));
    RangeFormula(d, true, 0, 1, 4, 4, {0x1E, 0x07, 0x00});
    if (with_shared) {
      RangeFormula(d, false, 0, 1, 4, 4, kTimesTen);
    }
    RowHdr(d, 1);
    FmlaNum(d, 4, 7.0, Exp(0));
    return d;
  };
  const Workbook plain = LoadSheet(sheet(false));
  const Workbook both = LoadSheet(sheet(true));
  for (std::uint32_t row = 0; row < 2; ++row) {
    const Cell* want = plain.sheet(0).cell_at(row, 4);
    const Cell* got = both.sheet(0).cell_at(row, 4);
    ASSERT_EQ(want == nullptr, got == nullptr);
    if (want != nullptr) {
      EXPECT_EQ(got->formula_text, want->formula_text);
    }
  }
  ASSERT_NE(both.sheet(0).cell_at(0, 4), nullptr);
  EXPECT_FALSE(both.sheet(0).cell_at(0, 4)->formula_text.empty());
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
