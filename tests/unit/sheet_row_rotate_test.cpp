// Unit tests for `Sheet::rotate_rows_in_band` and `rotate_sqref_ranges`. Most cases use a table A1:B6 with its header
// on row 1 and its totals row on row 6 that shrinks to end on row 4: inside rows 4..6 of columns A:B, row 6 goes to
// row 4 and rows 4..5 move down one. Every holder but a hyperlink follows its cells and nothing outside the window
// moves.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_types.h"
#include "data_table.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "threaded_comment.h"
#include "utils/a1_ref.h"
#include "utils/band.h"
#include "value.h"

namespace formulon {
namespace {

// Rows 4..6 (0-based 3..5) across A:B, a table whose header is on row 1.
constexpr std::uint32_t kFirst = 3U;
constexpr std::uint32_t kLast = 5U;
constexpr Band kBand{0U, 1U};

CellAddress Addr(std::string_view a1) {
  CellAddress out{0U, 0U};
  EXPECT_TRUE(a1::parse_a1_ref(a1, &out.row, &out.col)) << a1;
  return out;
}

// "B3" or "B3:C4" as a rectangle.
MergeRange Rect(std::string_view a1) {
  const std::size_t colon = a1.find(':');
  const CellAddress first = Addr(a1.substr(0, colon));
  const CellAddress last = colon == std::string_view::npos ? first : Addr(a1.substr(colon + 1U));
  return MergeRange{first.row, first.col, last.row, last.col};
}

// A rectangle as "B3" (one cell) or "B3:C4".
std::string A1(const MergeRange& r) {
  std::string out = a1::encode_a1(r.first_row, r.first_col);
  if (r.first_row != r.last_row || r.first_col != r.last_col) {
    out += ":" + a1::encode_a1(r.last_row, r.last_col);
  }
  return out;
}

// The ranges as space-separated text, in stored order.
std::string SqrefText(const std::vector<MergeRange>& ranges) {
  std::string out;
  for (const MergeRange& r : ranges) {
    out += out.empty() ? A1(r) : " " + A1(r);
  }
  return out;
}

std::vector<MergeRange> Rects(const std::vector<std::string_view>& texts) {
  std::vector<MergeRange> out;
  for (const std::string_view text : texts) {
    out.push_back(Rect(text));
  }
  return out;
}

void AddCf(Sheet& sheet, const std::vector<std::string_view>& ranges) {
  cf::ConditionalFormat format;
  format.sqref = cf::sqref_of(Rects(ranges));
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = static_cast<std::int32_t>(sheet.conditional_formats().size() + 1U);
  rule.formula1 = "TRUE";
  format.rules.push_back(rule);
  sheet.mutable_conditional_formats().push_back(std::move(format));
}

std::string CfText(const Sheet& sheet, std::size_t index) {
  return SqrefText(cf::merge_ranges_of(sheet.conditional_formats()[index].sqref));
}

void AddDv(Sheet& sheet, const std::vector<std::string_view>& ranges) {
  DataValidation dv;
  dv.type = 3;  // list
  dv.formula1 = "\"a,b\"";
  dv.ranges = Rects(ranges);
  sheet.mutable_validations().push_back(std::move(dv));
}

Hyperlink Link(std::string_view range, std::string target) {
  const MergeRange r = Rect(range);
  Hyperlink link;
  link.row = r.first_row;
  link.col = r.first_col;
  link.last_row = r.last_row;
  link.last_col = r.last_col;
  link.target = std::move(target);
  return link;
}

std::string LinkRange(const Hyperlink& link) {
  return A1(MergeRange{link.row, link.col, link.last_row, link.last_col});
}

DataTableInput Input(std::string_view a1, bool deleted = false) {
  const CellAddress at = Addr(a1);
  DataTableInput input;
  input.present = true;
  input.deleted = deleted;
  input.row = at.row;
  input.col = at.col;
  return input;
}

std::string InputCell(const DataTableInput& input) {
  return a1::encode_a1(input.row, input.col);
}

std::string TextAt(const Sheet& sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  const Cell* cell = sheet.cell_at(at.row, at.col);
  return cell != nullptr && cell->cached_value.is_text() ? std::string(cell->cached_value.as_text()) : "<none>";
}

double NumberAt(const Sheet& sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  const Cell* cell = sheet.cell_at(at.row, at.col);
  EXPECT_NE(cell, nullptr) << a1;
  return cell != nullptr && cell->cached_value.is_number() ? cell->cached_value.as_number() : -1.0;
}

// The own format at `a1` as "xf/explicit", or "none".
std::string StyleAt(const Sheet& sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  const std::optional<StyleSlot> slot = sheet.cell_style_at(at.row, at.col);
  return slot.has_value() ? std::to_string(slot->xf) + (slot->explicit_xf ? "/explicit" : "/implicit") : "none";
}

void Rotate(Sheet& sheet) {
  sheet.rotate_rows_in_band(kFirst, kLast, kBand, RowRotation::kLastToFirst);
}

// `rotate_sqref_ranges` over `band` (A:B by default), as text.
std::string RotatedSqref(const std::vector<std::string_view>& ranges, std::uint32_t first, std::uint32_t last,
                         RowRotation rotation, Band band = kBand) {
  return SqrefText(rotate_sqref_ranges(Rects(ranges), first, last, band, rotation));
}

std::vector<std::string> LinkRanges(const Sheet& sheet) {
  std::vector<std::string> out;
  for (const Hyperlink& link : sheet.hyperlinks()) {
    out.push_back(LinkRange(link));
  }
  return out;
}

std::set<std::pair<std::uint32_t, std::uint32_t>> AsSet(const std::vector<CellAddress>& cells) {
  std::set<std::pair<std::uint32_t, std::uint32_t>> out;
  for (const CellAddress& at : cells) {
    out.emplace(at.row, at.col);
  }
  return out;
}

TEST(SheetRowRotate, CellsAndFormatsRotateWithinTheBand) {
  Sheet sheet("Sheet1");
  for (std::uint32_t row = 1U; row <= 4U; ++row) {
    sheet.set_cell_value(row, 0U, Value::number(static_cast<double>(row + 1U)));
    if (row != 3U) {
      sheet.set_cell_text(row, 1U, "b" + std::to_string(row + 1U));
    }
  }
  sheet.set_cell_xf_index(3U, 1U, 9U);  // B4 blank, a style run
  sheet.set_cell_xf_index(4U, 0U, 4U);  // A5
  sheet.set_cell_text(5U, 0U, "Total");
  sheet.set_cell_formula(5U, 1U, "=SUBTOTAL(109,B2:B5)");
  sheet.set_cell_xf_index(5U, 1U, 7U);

  Rotate(sheet);

  EXPECT_EQ(NumberAt(sheet, "A2"), 2.0);
  EXPECT_EQ(TextAt(sheet, "B3"), "b3");
  EXPECT_EQ(TextAt(sheet, "A4"), "Total");
  const Cell* totals = sheet.cell_at(3U, 1U);
  ASSERT_NE(totals, nullptr);
  EXPECT_EQ(totals->formula_text, "=SUBTOTAL(109,B2:B5)");
  EXPECT_EQ(StyleAt(sheet, "B4"), "7/explicit");
  EXPECT_EQ(NumberAt(sheet, "A5"), 4.0);
  EXPECT_EQ(sheet.cell_at(4U, 1U), nullptr);
  EXPECT_EQ(StyleAt(sheet, "B5"), "9/explicit");
  EXPECT_EQ(NumberAt(sheet, "A6"), 5.0);
  EXPECT_EQ(StyleAt(sheet, "A6"), "4/explicit");
  EXPECT_EQ(TextAt(sheet, "B6"), "b5");
  EXPECT_EQ(StyleAt(sheet, "A5"), "0/implicit");
}

TEST(SheetRowRotate, GrowCellsAndFormatsRotateWithinTheBand) {
  // A1:B4 with its totals row on row 4 grows to end on row 6: row 4 goes to row 6 and rows 5..6 move up one.
  Sheet sheet("Sheet1");
  sheet.set_cell_text(1U, 0U, "a2");
  sheet.set_cell_text(3U, 0U, "Total");
  sheet.set_cell_formula(3U, 1U, "=SUBTOTAL(109,B2:B3)");
  sheet.set_cell_xf_index(3U, 1U, 7U);
  sheet.set_cell_value(4U, 1U, Value::number(99.0));
  sheet.set_cell_xf_index(4U, 0U, 4U);  // A5
  sheet.set_cell_value(5U, 1U, Value::number(98.0));
  sheet.set_cell_text(5U, 0U, "a6");
  sheet.set_cell_text(4U, 2U, "c5");

  sheet.rotate_rows_in_band(3U, 5U, kBand, RowRotation::kFirstToLast);

  EXPECT_EQ(TextAt(sheet, "A2"), "a2");
  EXPECT_EQ(NumberAt(sheet, "B4"), 99.0);
  EXPECT_EQ(StyleAt(sheet, "A4"), "4/explicit");
  EXPECT_EQ(NumberAt(sheet, "B5"), 98.0);
  EXPECT_EQ(TextAt(sheet, "A6"), "Total");
  const Cell* totals = sheet.cell_at(5U, 1U);
  ASSERT_NE(totals, nullptr);
  EXPECT_EQ(totals->formula_text, "=SUBTOTAL(109,B2:B3)");
  EXPECT_EQ(StyleAt(sheet, "B6"), "7/explicit");
  EXPECT_EQ(TextAt(sheet, "A5"), "a6");
  EXPECT_EQ(TextAt(sheet, "C5"), "c5");
}

TEST(SheetRowRotate, SqrefRangesFollowTheirCells) {
  // A1:B6 shrinks to end on row 5: row 6 goes to row 5 and row 5 to row 6.
  EXPECT_EQ(RotatedSqref({"A2:Z5"}, 4U, 5U, RowRotation::kLastToFirst), "A2:Z4 C5:Z5 A6:B6");
  EXPECT_EQ(RotatedSqref({"B2:B5"}, 4U, 5U, RowRotation::kLastToFirst), "B2:B4 B6");
  // A1:B4 grows to end on row 6: row 4 goes to row 6 and rows 5..6 move up one.
  EXPECT_EQ(RotatedSqref({"B5:B6"}, 3U, 5U, RowRotation::kFirstToLast), "B4:B5");
  EXPECT_EQ(RotatedSqref({"B2:B6"}, 3U, 5U, RowRotation::kFirstToLast), "B2:B6");
  EXPECT_EQ(RotatedSqref({"B2:B4"}, 3U, 5U, RowRotation::kFirstToLast), "B2:B3 B6");
  // Pieces of several ranges join where their cells meet.
  EXPECT_EQ(RotatedSqref({"B6", "B2:B4"}, 4U, 5U, RowRotation::kLastToFirst), "B2:B5");
}

TEST(SheetRowRotate, SqrefsAwayFromTheWindowAreReturnedUnchanged) {
  EXPECT_EQ(RotatedSqref({"C1", "A1:A3"}, 4U, 5U, RowRotation::kLastToFirst), "C1 A1:A3");
  EXPECT_EQ(RotatedSqref({"C5", "A1", "A7:B9"}, 4U, 5U, RowRotation::kLastToFirst), "C5 A1 A7:B9");
}

TEST(SheetRowRotate, ASqrefToTheGridEndSplitsIntoPieces) {
  EXPECT_EQ(RotatedSqref({"B6:B1048576"}, 4U, 5U, RowRotation::kLastToFirst), "B5 B7:B1048576");
  EXPECT_EQ(RotatedSqref({"A1:Z1048576"}, 4U, 5U, RowRotation::kLastToFirst), "A1:Z1048576");
  EXPECT_EQ(RotatedSqref({"B5:C1048576"}, 3U, 5U, RowRotation::kFirstToLast), "B4 B5:C5 C6 B7:C1048576");
}

TEST(SheetRowRotate, SqrefWindowEndsMoveToTheOtherEnd) {
  // Rows 4..6: shrinking moves row 6 to row 4 and rows 4..5 down one; growing moves row 4 to row 6 and rows 5..6 up.
  EXPECT_EQ(RotatedSqref({"B5:B6"}, 3U, 5U, RowRotation::kLastToFirst), "B4 B6");
  EXPECT_EQ(RotatedSqref({"B4:B5"}, 3U, 5U, RowRotation::kLastToFirst), "B5:B6");
  EXPECT_EQ(RotatedSqref({"B4:B6"}, 3U, 5U, RowRotation::kLastToFirst), "B4:B6");
  EXPECT_EQ(RotatedSqref({"B4:B5"}, 3U, 5U, RowRotation::kFirstToLast), "B4 B6");
  EXPECT_EQ(RotatedSqref({"B5:B6"}, 3U, 5U, RowRotation::kFirstToLast), "B4:B5");
  EXPECT_EQ(RotatedSqref({"B4:B6"}, 3U, 5U, RowRotation::kFirstToLast), "B4:B6");
}

TEST(SheetRowRotate, ASqrefLeftOfTheBandKeepsItsColumns) {
  // Band B:C, rows 4..6 shrinking: the part in column A and column D stays, the part in B:C on row 4 moves to row 5.
  EXPECT_EQ(RotatedSqref({"A2:D4"}, 3U, 5U, RowRotation::kLastToFirst, Band{1U, 2U}), "A2:D3 A4 D4 B5:C5");
}

TEST(SheetRowRotate, AWindowAtTheGridCornerStaysOnTheGrid) {
  // Band XFD, rows 1048574..1048576.
  constexpr Band kLastColumn{16383U, 16383U};
  EXPECT_EQ(RotatedSqref({"XFD1048575:XFD1048576"}, 1048573U, 1048575U, RowRotation::kLastToFirst, kLastColumn),
            "XFD1048574 XFD1048576");
  EXPECT_EQ(RotatedSqref({"XFD1048575:XFD1048576"}, 1048573U, 1048575U, RowRotation::kFirstToLast, kLastColumn),
            "XFD1048574:XFD1048575");
  EXPECT_EQ(RotatedSqref({"XFD1:XFD1048576"}, 1048573U, 1048575U, RowRotation::kLastToFirst, kLastColumn),
            "XFD1:XFD1048576");
}

TEST(SheetRowRotate, AWindowToTheGridEndMapsAWholeColumnInPieces) {
  EXPECT_EQ(RotatedSqref({"B6:B1048576"}, 3U, 1048575U, RowRotation::kLastToFirst), "B4 B7:B1048576");
  EXPECT_EQ(RotatedSqref({"B1:B1048576"}, 3U, 1048575U, RowRotation::kFirstToLast), "B1:B1048576");
  EXPECT_EQ(RotatedSqref({"A2:A1048576"}, 3U, 1048575U, RowRotation::kFirstToLast), "A2:A1048576");
  EXPECT_EQ(RotatedSqref({"A1:A200003"}, 3U, 200002U, RowRotation::kLastToFirst), "A1:A200003");
}

TEST(SheetRowRotate, GrowNotesErrorDetailsAndInputsFollowAndLinksStay) {
  // Rows 4..6 grow: row 4 goes to row 6 and rows 5..6 move up one.
  Sheet sheet("Sheet1");
  sheet.mutable_hyperlinks().push_back(Link("A4", "https://example.com/1"));
  sheet.mutable_hyperlinks().push_back(Link("A5", "https://example.com/2"));
  sheet.mutable_comments().emplace_back(5U, 1U, "a", "b6 note");
  CellErrorDetail detail;
  detail.code = ErrorCode::Calc;
  detail.sub_type = 1U;
  sheet.set_error_detail(3U, 0U, detail);  // A4
  DataTable table;
  table.ref = Rect("E10:F12");
  table.two_dimensional = true;
  table.r1 = Input("B5");
  table.r2 = Input("A4");
  sheet.mutable_data_tables().push_back(table);

  sheet.rotate_rows_in_band(kFirst, kLast, kBand, RowRotation::kFirstToLast);

  EXPECT_EQ(LinkRanges(sheet), (std::vector<std::string>{"A4", "A5"}));
  ASSERT_EQ(sheet.comments().size(), 1U);
  EXPECT_EQ(a1::encode_a1(sheet.comments()[0].row, sheet.comments()[0].col), "B5");
  const std::vector<std::pair<CellAddress, CellErrorDetail>> details = sheet.error_details();
  ASSERT_EQ(details.size(), 1U);
  EXPECT_EQ(a1::encode_a1(details[0].first.row, details[0].first.col), "A6");
  ASSERT_EQ(sheet.data_tables().size(), 1U);
  EXPECT_EQ(InputCell(sheet.data_tables()[0].r1), "B4");
  EXPECT_EQ(InputCell(sheet.data_tables()[0].r2), "A6");
}

TEST(SheetRowRotate, RulesAreLeftForTheWorkbook) {
  Sheet sheet("Sheet1");
  AddCf(sheet, {"B2:B5"});
  AddDv(sheet, {"B4:B6"});

  Rotate(sheet);

  EXPECT_EQ(CfText(sheet, 0U), "B2:B5");
  ASSERT_EQ(sheet.validations().size(), 1U);
  EXPECT_EQ(SqrefText(sheet.validations()[0].ranges), "B4:B6");
}

TEST(SheetRowRotate, NotesThreadsRichValuesAndErrorDetailsFollow) {
  Sheet sheet("Sheet1");
  sheet.mutable_comments().emplace_back(5U, 1U, "a", "totals note");  // B6
  sheet.mutable_comments().emplace_back(3U, 0U, "a", "data note");    // A4
  sheet.mutable_comments().emplace_back(5U, 2U, "a", "outside");      // C6
  ThreadedComment thread;
  thread.id = "{00000000-0000-0000-0000-000000000001}";
  thread.row = 4U;  // B5
  thread.col = 1U;
  thread.text = "thread";
  ThreadedComment reply = thread;
  reply.id = "{00000000-0000-0000-0000-000000000002}";
  reply.parent_id = thread.id;
  reply.text = "reply";
  sheet.mutable_threaded_comments().push_back(thread);
  sheet.mutable_threaded_comments().push_back(reply);
  for (const std::string_view a1 : {"A3", "A6", "C5"}) {
    const CellAddress at = Addr(a1);
    sheet.set_cell_value(at.row, at.col, Value::error(ErrorCode::Value));
    OpaqueRichValue value;
    value.structure_type = "_linkedEntity";
    value.keys.push_back(OpaqueRichValueKey{"_DisplayString", "s", "", std::string(a1), "", ""});
    sheet.set_rich_value(at.row, at.col, value);
  }
  const auto detail = [](std::uint32_t sub_type) {
    CellErrorDetail d;
    d.code = ErrorCode::Calc;
    d.sub_type = sub_type;
    return d;
  };
  sheet.set_error_detail(5U, 1U, detail(1U));  // B6
  sheet.set_error_detail(4U, 0U, detail(2U));  // A5
  sheet.set_error_detail(3U, 2U, detail(3U));  // C4

  Rotate(sheet);

  const std::vector<CellComment>& notes = sheet.comments();
  ASSERT_EQ(notes.size(), 3U);
  EXPECT_EQ(a1::encode_a1(notes[0].row, notes[0].col), "B4");
  EXPECT_EQ(a1::encode_a1(notes[1].row, notes[1].col), "A5");
  EXPECT_EQ(a1::encode_a1(notes[2].row, notes[2].col), "C6");
  const std::vector<ThreadedComment>& threads = sheet.threaded_comments();
  ASSERT_EQ(threads.size(), 2U);
  EXPECT_EQ(threads[0].text, "thread");
  EXPECT_EQ(a1::encode_a1(threads[0].row, threads[0].col), "B6");
  EXPECT_EQ(a1::encode_a1(threads[1].row, threads[1].col), "B6");

  const std::vector<CellRichValue> rich = sheet.rich_values();
  ASSERT_EQ(rich.size(), 3U);
  EXPECT_EQ(a1::encode_a1(rich[0].row, rich[0].col), "A3");
  EXPECT_EQ(a1::encode_a1(rich[1].row, rich[1].col), "A4");
  EXPECT_EQ(rich[1].value.keys.front().value, "A6");
  EXPECT_EQ(a1::encode_a1(rich[2].row, rich[2].col), "C5");
  EXPECT_TRUE(sheet.rich_value_at(3U, 0U).has_value());
  EXPECT_FALSE(sheet.rich_value_at(5U, 0U).has_value());

  const std::vector<std::pair<CellAddress, CellErrorDetail>> details = sheet.error_details();
  ASSERT_EQ(details.size(), 3U);
  EXPECT_EQ(a1::encode_a1(details[0].first.row, details[0].first.col), "B4");
  EXPECT_EQ(details[0].second.sub_type, 1U);
  EXPECT_EQ(a1::encode_a1(details[1].first.row, details[1].first.col), "C4");
  EXPECT_EQ(details[1].second.sub_type, 3U);
  EXPECT_EQ(a1::encode_a1(details[2].first.row, details[2].first.col), "A6");
  EXPECT_EQ(details[2].second.sub_type, 2U);
  ASSERT_TRUE(sheet.error_detail_at(3U, 1U).has_value());
  EXPECT_FALSE(sheet.error_detail_at(5U, 1U).has_value());
}

TEST(SheetRowRotate, DataTableInputsFollowTheirCells) {
  Sheet sheet("Sheet1");
  DataTable moved;
  moved.ref = Rect("E10:F12");
  moved.two_dimensional = true;
  moved.r1 = Input("B5");
  moved.r2 = Input("A6");
  DataTable kept;
  kept.ref = Rect("E20:E22");
  kept.two_dimensional = true;
  kept.r1 = Input("C5");
  kept.r2 = Input("B5", /*deleted=*/true);
  sheet.mutable_data_tables().push_back(moved);
  sheet.mutable_data_tables().push_back(kept);

  Rotate(sheet);

  const std::vector<DataTable>& tables = sheet.data_tables();
  ASSERT_EQ(tables.size(), 2U);
  EXPECT_EQ(A1(tables[0].ref), "E10:F12");
  EXPECT_EQ(InputCell(tables[0].r1), "B6");
  EXPECT_EQ(InputCell(tables[0].r2), "A4");
  EXPECT_EQ(InputCell(tables[1].r1), "C5");
  EXPECT_EQ(InputCell(tables[1].r2), "B5");
  EXPECT_TRUE(tables[1].r2.deleted);
}

TEST(SheetRowRotate, NothingOutsideTheWindowMoves) {
  Sheet sheet("Sheet1");
  sheet.set_cell_text(2U, 0U, "a3");
  sheet.set_cell_text(6U, 0U, "a7");
  sheet.set_cell_text(6U, 1U, "b7");
  sheet.set_cell_text(3U, 2U, "c4");
  sheet.set_cell_text(5U, 2U, "c6");
  sheet.set_cell_xf_index(4U, 3U, 5U);  // D5
  sheet.mutable_comments().emplace_back(4U, 2U, "a", "c5 note");
  sheet.mutable_hyperlinks().push_back(Link("A8", "https://example.com/below"));
  sheet.add_merge(Rect("C8:D9"));
  AddCf(sheet, {"D2:D9"});
  AddDv(sheet, {"C4:C6"});

  Rotate(sheet);

  EXPECT_EQ(TextAt(sheet, "A3"), "a3");
  EXPECT_EQ(TextAt(sheet, "A7"), "a7");
  EXPECT_EQ(TextAt(sheet, "B7"), "b7");
  EXPECT_EQ(TextAt(sheet, "C4"), "c4");
  EXPECT_EQ(TextAt(sheet, "C6"), "c6");
  EXPECT_EQ(StyleAt(sheet, "D5"), "5/explicit");
  for (const std::string_view a1 : {"A4", "A5", "A6", "B4", "B5", "B6"}) {
    const CellAddress at = Addr(a1);
    EXPECT_FALSE(sheet.has_cell_or_style(at.row, at.col)) << a1;
  }
  ASSERT_EQ(sheet.comments().size(), 1U);
  EXPECT_EQ(a1::encode_a1(sheet.comments()[0].row, sheet.comments()[0].col), "C5");
  ASSERT_EQ(sheet.hyperlinks().size(), 1U);
  EXPECT_EQ(LinkRange(sheet.hyperlinks()[0]), "A8");
  ASSERT_EQ(sheet.merges().size(), 1U);
  EXPECT_EQ(A1(sheet.merges()[0]), "C8:D9");
  EXPECT_EQ(CfText(sheet, 0U), "D2:D9");
  ASSERT_EQ(sheet.validations().size(), 1U);
  EXPECT_EQ(SqrefText(sheet.validations()[0].ranges), "C4:C6");
}

TEST(SheetRowRotate, TheFormulaIndexMatchesARebuild) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(4U, 1U, "=1");  // B5
  sheet.set_cell_formula(5U, 0U, "=2");  // A6
  sheet.set_cell_formula(4U, 2U, "=3");  // C5
  sheet.set_cell_value(3U, 0U, Value::number(4.0));
  const std::uint64_t revision = sheet.cell_enumeration_revision();

  Rotate(sheet);

  std::set<std::pair<std::uint32_t, std::uint32_t>> rebuilt;
  for (const auto& [row, cells] : sheet.rows()) {
    for (const auto entry : cells) {
      if (!entry.cell.formula_text.empty()) {
        rebuilt.emplace(row, entry.col);
      }
    }
  }
  const std::set<std::pair<std::uint32_t, std::uint32_t>> expected = {{5U, 1U}, {3U, 0U}, {4U, 2U}};
  EXPECT_EQ(rebuilt, expected);
  EXPECT_EQ(AsSet(sheet.all_formula_cells()), expected);
  EXPECT_EQ(sheet.formula_cell_count(), 3U);
  EXPECT_NE(sheet.cell_enumeration_revision(), revision);
}

TEST(SheetRowRotate, SpillTablesAreLeftAlone) {
  Sheet sheet("Sheet1");
  ASSERT_TRUE(sheet.commit_spill(1U, 3U, 2U, 1U, {Value::number(1.0), Value::number(2.0)}));               // D2:D3
  sheet.restore_blocked_spill_footprints({BlockedSpillFootprint{3U, 1U, 2U, 1U, SpillCause::kOccupied}});  // B4

  Rotate(sheet);

  const std::vector<SpillFootprint> committed = sheet.committed_spill_footprints();
  ASSERT_EQ(committed.size(), 1U);
  EXPECT_EQ(committed[0].anchor_row, 1U);
  EXPECT_EQ(committed[0].anchor_col, 3U);
  EXPECT_EQ(committed[0].rows, 2U);
  EXPECT_EQ(committed[0].cols, 1U);
  EXPECT_NE(sheet.spill_region_covering(2U, 3U), nullptr);
  const std::vector<BlockedSpillFootprint> blocked = sheet.blocked_spill_footprints();
  ASSERT_EQ(blocked.size(), 1U);
  EXPECT_EQ(blocked[0].anchor_row, 3U);
  EXPECT_EQ(blocked[0].anchor_col, 1U);
  EXPECT_EQ(blocked[0].rows, 2U);
}

}  // namespace
}  // namespace formulon
