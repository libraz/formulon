//
// Matrix coverage for structural edits: every sheet-attached structure has to
// follow the same coordinate mapping the edit defines.
//
// The individual structures each grew their own shift helper, so a new one is
// easy to add and easy to forget to wire in — and a forgotten one is silent:
// the workbook still loads, the numbers still look plausible, and the
// conditional format simply colours the wrong band. These tests fix one
// workbook that carries every structure at a known coordinate and assert the
// post-edit coordinate for all of them under each operation, so a structure
// that is not wired into an edit fails here rather than in a user's file.
//
// Row/column axis (insert / delete): cells, formula text, defined names,
// hyperlinks (single-cell and range), merges, comments, data-validation
// ranges, conditional-format sqref, spill regions, table refs, column and row
// layout, manual page breaks, pivot anchors, and the dependency graph
// (observed through a recalc rather than by inspecting the graph directly).
//
// Nine of those — hyperlinks, comments, merges, validation ranges,
// conditional-format sqref, row/column layout, manual breaks, pivot anchors,
// and the raw auto-filter's `ref` rectangle — are exactly what
// `Sheet::shift_sheet_metadata` enumerates, and each is asserted under all
// four operations. Adding a structure there without adding it here puts the
// header's coverage claim back out of date.
//
// Sheet axis (rename / move / remove): the structures keyed by sheet name or
// sheet index rather than by coordinate.

#include <algorithm>
#include <cstdint>
#include <deque>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// Anchor coordinates every structure is placed at, all 0-based. Row 5 /
// column 3 sit strictly after the edit origin below, so an edit that fails to
// shift a structure leaves it at a coordinate this file can name exactly.
constexpr std::uint32_t kAnchorRow = 5;
constexpr std::uint32_t kAnchorCol = 3;
// Edits happen at row/col 1, before every anchor, and move one band.
constexpr std::uint32_t kEditOrigin = 1;
constexpr std::uint32_t kEditCount = 1;

TEST(StructuralEditMatrix, DeletionRemovesConsumedValidationsAndPreservesSurvivingRanges) {
  for (const bool rows : {false, true}) {
    SCOPED_TRACE(rows ? "rows" : "cols");
    Workbook wb = Workbook::create();
    DataValidation consumed;
    consumed.type = 3;
    consumed.formula1 = "\"one,two\"";
    consumed.ranges.push_back(MergeRange{1, 1, 1, 1});
    DataValidation surviving = consumed;
    surviving.ranges.push_back(MergeRange{3, 3, 3, 3});
    wb.sheet(0).mutable_validations().push_back(std::move(consumed));
    wb.sheet(0).mutable_validations().push_back(std::move(surviving));

    ASSERT_TRUE(static_cast<bool>(rows ? wb.delete_rows(0, 1, 1) : wb.delete_cols(0, 1, 1)));
    ASSERT_EQ(wb.sheet(0).validations().size(), 1U);
    const auto& ranges = wb.sheet(0).validations()[0].ranges;
    ASSERT_EQ(ranges.size(), 1U);
    EXPECT_EQ(ranges[0].first_row, rows ? 2U : 3U);
    EXPECT_EQ(ranges[0].last_row, rows ? 2U : 3U);
    EXPECT_EQ(ranges[0].first_col, rows ? 3U : 2U);
    EXPECT_EQ(ranges[0].last_col, rows ? 3U : 2U);

    auto written = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(written));
    auto loaded = io::read_ooxml(io::ByteSpan{written.value().data(), written.value().size()});
    ASSERT_TRUE(static_cast<bool>(loaded));
    ASSERT_EQ(loaded.value().workbook.sheet(0).validations().size(), 1U);
    EXPECT_EQ(loaded.value().workbook.sheet(0).validations()[0].formula1, "\"one,two\"");
  }
}

/// Builds a workbook whose single sheet carries one instance of every
/// structure a row/column edit has to move.
Workbook MakeWorkbook() {
  Workbook wb = Workbook::create();

  // Values feeding the formula and aggregate targets. D6 / D7 (0-based
  // (5,3) / (6,3)).
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, kAnchorRow, kAnchorCol, Value::number(10.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, kAnchorRow + 1U, kAnchorCol, Value::number(20.0))));
  // A formula referencing them, parked out of the way at (0, 0).
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SUM(D6:D7)")));

  std::vector<DefinedName> names;
  DefinedName dn;
  dn.name = "Anchor";
  dn.formula = "Sheet1!$D$6:$D$7";
  dn.local_sheet_id = -1;
  names.push_back(dn);
  wb.set_defined_names(std::move(names));

  Sheet& sheet = wb.sheet(0);

  // Hyperlinks are rectangle metadata, not just a left-top anchor. Include
  // both a single-cell link and a two-by-two range in the same edit matrix.
  Hyperlink single;
  single.row = kAnchorRow;
  single.col = kAnchorCol;
  single.last_row = kAnchorRow;
  single.last_col = kAnchorCol;
  single.target = "https://single.example";
  sheet.mutable_hyperlinks().push_back(single);
  Hyperlink hyperlink_range;
  hyperlink_range.row = kAnchorRow;
  hyperlink_range.col = kAnchorCol;
  hyperlink_range.last_row = kAnchorRow + 1U;
  hyperlink_range.last_col = kAnchorCol + 1U;
  hyperlink_range.location = "Sheet1!A1";
  sheet.mutable_hyperlinks().push_back(hyperlink_range);

  // Merges are rectangle metadata like hyperlinks; a two-by-two block
  // exercises both corners under one edit.
  sheet.mutable_merges().push_back(MergeRange{kAnchorRow, kAnchorCol, kAnchorRow + 1U, kAnchorCol + 1U});

  // Comments are single-cell anchors and shift on both axes.
  CellComment comment;
  comment.row = kAnchorRow;
  comment.col = kAnchorCol;
  comment.author = "Reviewer";
  comment.text = "anchored note";
  sheet.mutable_comments().push_back(comment);

  // A validation carries its own range list, shifted by the same
  // rectangle helper the merges use.
  DataValidation validation;
  validation.ranges.push_back(MergeRange{kAnchorRow, kAnchorCol, kAnchorRow + 1U, kAnchorCol + 1U});
  validation.type = 3;  // list
  validation.formula1 = "$D$6:$D$7";
  sheet.mutable_validations().push_back(validation);

  cf::ConditionalFormat format;
  cf::CFCellRange range;
  range.first = CellAddress{kAnchorRow, kAnchorCol};
  range.last = CellAddress{kAnchorRow + 1U, kAnchorCol};
  format.sqref.push_back(range);
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "D6>5";
  format.rules.push_back(rule);
  sheet.mutable_conditional_formats().push_back(format);

  ColumnLayout col;
  col.first = kAnchorCol;
  col.last = kAnchorCol;
  col.width = 33.5;
  sheet.mutable_layout().columns.push_back(col);

  RowLayout row;
  row.row = kAnchorRow;
  row.height = 42.0;
  row.has_height = true;
  sheet.mutable_layout().row_overrides.push_back(row);

  ManualBreak row_break;
  row_break.id = kAnchorRow;
  row_break.manual = true;
  sheet.mutable_print_settings().manual_row_breaks.push_back(row_break);

  ManualBreak col_break;
  col_break.id = kAnchorCol;
  col_break.manual = true;
  sheet.mutable_print_settings().manual_col_breaks.push_back(col_break);

  // The auto-filter element is retained as raw XML, but its `ref` rectangle
  // decides which cells the filter is attached to and so has to move with
  // them. Same rectangle as the merge above.
  sheet.set_auto_filter(io::auto_filter_from_xml("<autoFilter ref=\"D6:E7\"><filterColumn colId=\"0\"/></autoFilter>"));

  auto pivot = std::make_unique<pivot::PivotTable>();
  pivot->set_anchor(kAnchorRow, kAnchorCol, /*rows=*/2, /*cols=*/2);
  sheet.mutable_pivot_tables().push_back(std::move(pivot));

  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "D6:D7";
  table.sheet_index = 0;
  wb.mutable_tables().push_back(table);

  return wb;
}

/// The single conditional-format range on the sheet.
const cf::CFCellRange& OnlyCfRange(const Workbook& wb) {
  return wb.sheet(0).conditional_formats().at(0).sqref.at(0);
}

/// The auto-filter element, with its `ref` rectangle rewritten to
/// `expected_ref` and everything else left verbatim.
void ExpectAutoFilterRef(const Sheet& sheet, const std::string& expected_ref) {
  EXPECT_EQ(io::auto_filter_xml(sheet.auto_filter()),
            "<autoFilter ref=\"" + expected_ref + "\"><filterColumn colId=\"0\"/></autoFilter>");
}

/// Post-edit coordinates of the three rectangle/anchor structures after a
/// *row* edit: `moved_row` is where `kAnchorRow` ended up, and every column
/// coordinate must be untouched. Kept as one helper so the four operations
/// cannot drift into checking different structures.
void ExpectRowEditMovedRectangles(const Sheet& sheet, std::uint32_t moved_row) {
  ASSERT_EQ(sheet.merges().size(), 1U);
  EXPECT_EQ(sheet.merges().at(0).first_row, moved_row);
  EXPECT_EQ(sheet.merges().at(0).last_row, moved_row + 1U);
  EXPECT_EQ(sheet.merges().at(0).first_col, kAnchorCol);
  EXPECT_EQ(sheet.merges().at(0).last_col, kAnchorCol + 1U);

  ASSERT_EQ(sheet.comments().size(), 1U);
  EXPECT_EQ(sheet.comments().at(0).row, moved_row);
  EXPECT_EQ(sheet.comments().at(0).col, kAnchorCol);

  ASSERT_EQ(sheet.validations().size(), 1U);
  ASSERT_EQ(sheet.validations().at(0).ranges.size(), 1U);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).first_row, moved_row);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).last_row, moved_row + 1U);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).first_col, kAnchorCol);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).last_col, kAnchorCol + 1U);
}

/// Column-axis counterpart: `moved_col` is where `kAnchorCol` ended up and
/// every row coordinate must be untouched.
void ExpectColEditMovedRectangles(const Sheet& sheet, std::uint32_t moved_col) {
  ASSERT_EQ(sheet.merges().size(), 1U);
  EXPECT_EQ(sheet.merges().at(0).first_col, moved_col);
  EXPECT_EQ(sheet.merges().at(0).last_col, moved_col + 1U);
  EXPECT_EQ(sheet.merges().at(0).first_row, kAnchorRow);
  EXPECT_EQ(sheet.merges().at(0).last_row, kAnchorRow + 1U);

  ASSERT_EQ(sheet.comments().size(), 1U);
  EXPECT_EQ(sheet.comments().at(0).col, moved_col);
  EXPECT_EQ(sheet.comments().at(0).row, kAnchorRow);

  ASSERT_EQ(sheet.validations().size(), 1U);
  ASSERT_EQ(sheet.validations().at(0).ranges.size(), 1U);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).first_col, moved_col);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).last_col, moved_col + 1U);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).first_row, kAnchorRow);
  EXPECT_EQ(sheet.validations().at(0).ranges.at(0).last_row, kAnchorRow + 1U);
}

/// Adds a second sheet whose metadata formulas all point at the edited sheet.
/// The edited sheet's own validation comes from `MakeWorkbook`.
///
/// A row/column edit on Sheet1 is not a Sheet1-only event: every qualified
/// reference to Sheet1 shifts wherever it lives, while an unqualified one on
/// Sheet2 names Sheet2 and must be left alone. Sheet2 therefore carries both
/// kinds, and its own sqref stays at the Sheet1 anchor coordinates so a
/// coordinate shift leaking across sheets shows up here too.
Workbook MakeCrossSheetWorkbook() {
  Workbook wb = MakeWorkbook();

  Sheet& other = wb.sheet(wb.add_sheet("Sheet2"));

  cf::ConditionalFormat cross_sheet_format;
  cf::CFCellRange cross_sheet_range;
  cross_sheet_range.first = CellAddress{kAnchorRow, kAnchorCol};
  cross_sheet_range.last = CellAddress{kAnchorRow + 1U, kAnchorCol};
  cross_sheet_format.sqref.push_back(cross_sheet_range);
  cf::CFRule cross_sheet_rule;
  cross_sheet_rule.type = cf::RuleType::Expression;
  cross_sheet_rule.priority = 1;
  cross_sheet_rule.formula1 = "Sheet1!D6>0";
  cross_sheet_format.rules.push_back(cross_sheet_rule);
  other.mutable_conditional_formats().push_back(cross_sheet_format);

  cf::ConditionalFormat local_format;
  cf::CFCellRange local_range;
  local_range.first = CellAddress{0, 0};
  local_range.last = CellAddress{0, 0};
  local_format.sqref.push_back(local_range);
  cf::CFRule local_rule;
  local_rule.type = cf::RuleType::Expression;
  local_rule.priority = 2;
  local_rule.formula1 = "D6>5";
  local_format.rules.push_back(local_rule);
  other.mutable_conditional_formats().push_back(local_format);

  Hyperlink qualified;
  qualified.row = 0;
  qualified.col = 0;
  qualified.last_row = 0;
  qualified.last_col = 0;
  qualified.location = "Sheet1!D6";
  other.mutable_hyperlinks().push_back(qualified);
  Hyperlink fragment;
  fragment.row = 1;
  fragment.col = 0;
  fragment.last_row = 1;
  fragment.last_col = 0;
  fragment.location = "#Sheet1!D6";
  other.mutable_hyperlinks().push_back(fragment);

  DataValidation cross_sheet_validation;
  cross_sheet_validation.ranges.push_back(MergeRange{0, 0, 0, 0});
  cross_sheet_validation.formula1 = "Sheet1!$D$6:$D$7";
  other.mutable_validations().push_back(cross_sheet_validation);

  TableMetadata table;
  table.id = 2;
  table.name = "Table2";
  table.display_name = "Table2";
  table.ref = "A1:B2";
  table.sheet_index = 1;
  table.columns.push_back(TableColumn{1, "Value", {}, {}, "Sheet1!D6*2"});
  wb.mutable_tables().push_back(table);

  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  cache->mutable_worksheet_source() = {true, "$D$6:$D$7", "Sheet1", ""};
  wb.add_pivot_cache(std::move(cache));

  return wb;
}

/// Extends the ordinary cross-sheet fixture with metadata whose owner cannot
/// be inferred from the workbook. These holders must use the caller's
/// unowned policy instead of accidentally borrowing Sheet1's local transform.
Workbook MakeCrossSheetWorkbookWithUnownedSources() {
  Workbook wb = MakeCrossSheetWorkbook();

  auto missing_sheet_cache = std::make_unique<pivot::PivotCache>();
  missing_sheet_cache->set_cache_id(2U);
  missing_sheet_cache->mutable_worksheet_source() = {true, "$D$6:$D$7", "Missing", ""};
  wb.add_pivot_cache(std::move(missing_sheet_cache));

  auto qualified_cache = std::make_unique<pivot::PivotCache>();
  qualified_cache->set_cache_id(3U);
  qualified_cache->mutable_worksheet_source() = {true, "Sheet1!$D$6:$D$7", "", ""};
  wb.add_pivot_cache(std::move(qualified_cache));

  auto remote_cache = std::make_unique<pivot::PivotCache>();
  remote_cache->set_cache_id(4U);
  remote_cache->mutable_worksheet_source() = {true, "$D$6:$D$7", "Sheet2", ""};
  wb.add_pivot_cache(std::move(remote_cache));

  TableMetadata unowned_table;
  unowned_table.id = 3;
  unowned_table.name = "UnownedTable";
  unowned_table.display_name = "UnownedTable";
  unowned_table.ref = "D6:D7";
  unowned_table.sheet_index = wb.sheet_count() + 10U;
  unowned_table.columns.push_back(TableColumn{1, "Value", {}, {}, "Sheet1!D6*2"});
  wb.mutable_tables().push_back(std::move(unowned_table));

  return wb;
}

/// Builds two sheets whose defined names exercise every owner policy used by
/// a row/column edit. The local name is deliberately anchored at A1 and has
/// two dependents: the first is the exact A1 reproduction, while the second
/// survives a delete of row/column zero so the four-operation matrix can also
/// observe the resulting #REF! mapping.
Workbook MakeDefinedNameOwnerWorkbook() {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(7.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(1, 0, 0, Value::number(11.0))));

  wb.set_defined_names({
      DefinedName{"Local", "$A$1", 0, false, ""},
      DefinedName{"OtherLocal", "$A$1", 1, false, ""},
      DefinedName{"OtherQualified", "Sheet1!$A$1", 1, false, ""},
      DefinedName{"GlobalQualified", "Sheet1!$A$1", -1, false, ""},
      DefinedName{"InvalidQualified", "Sheet1!$A$1", 99, false, ""},
      DefinedName{"GlobalUnqualified", "$A$1", -1, false, ""},
      DefinedName{"InvalidUnqualified", "$A$1", 99, false, ""},
  });

  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 2, "=Local")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 2, "=Local")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 2, "=OtherLocal")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 3, "=OtherQualified")));
  return wb;
}

/// The cross-sheet rule on Sheet2 — the one qualified with the edited sheet.
const std::string& CrossSheetCfFormula(const Workbook& wb) {
  return *wb.sheet(1).conditional_formats().at(0).rules.at(0).formula1;
}

std::vector<eval::CellNodeId> CycleMarks(const Workbook& wb, std::uint32_t sheet_id) {
  std::vector<eval::CellNodeId> cells;
  wb.recalc_engine().cycle_mark_cells(sheet_id, &cells);
  return cells;
}

void Recalculate(Workbook& wb, bool parallel) {
  if (parallel) {
    eval::SchedulerConfig config;
    config.num_threads = 2U;
    const auto result = wb.recalc_parallel(eval::default_registry(), config, nullptr);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  } else {
    const auto result = wb.recalc(eval::default_registry());
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  }
}

std::vector<eval::CellNodeId> ExpectedFrozenCycleMarks(std::uint32_t sheet_id, std::uint32_t row, std::uint32_t col) {
  const auto sheet = static_cast<std::uint16_t>(sheet_id);
  return {{sheet, row, col}, {sheet, row, col + 1U}, {sheet, row, col + 3U}};
}

void ExpectFrozenSpillValues(const Workbook& wb, std::uint32_t sheet_id, std::uint32_t row, std::uint32_t col,
                             double base) {
  const SpillRegion* spill = wb.sheet(sheet_id).spill_region_at_anchor(row, col);
  ASSERT_NE(spill, nullptr);
  EXPECT_EQ(spill->rows, 2U);
  EXPECT_EQ(spill->cols, 1U);
  for (std::uint32_t offset = 0U; offset < 2U; ++offset) {
    const Value value = wb.sheet(sheet_id).resolve_cell_value(row + offset, col);
    ASSERT_TRUE(value.is_number()) << value.debug_to_string();
    EXPECT_EQ(value.as_number(), base + static_cast<double>(offset + 1U));
  }
  const Value feedback = wb.sheet(sheet_id).resolve_cell_value(row, col + 1U);
  ASSERT_TRUE(feedback.is_number()) << feedback.debug_to_string();
  EXPECT_EQ(feedback.as_number(), 0.0);
  const Value reader = wb.sheet(sheet_id).resolve_cell_value(row, col + 3U);
  ASSERT_TRUE(reader.is_number()) << reader.debug_to_string();
  EXPECT_EQ(reader.as_number(), (base + 1.0) * 10.0);
}

void ExpectFrozenSpillCycle(const Workbook& wb, std::uint32_t sheet_id, std::uint32_t row, std::uint32_t col,
                            double base) {
  EXPECT_EQ(CycleMarks(wb, sheet_id), ExpectedFrozenCycleMarks(sheet_id, row, col));
  ExpectFrozenSpillValues(wb, sheet_id, row, col, base);
}

void AddFrozenSpillCycleAt(Workbook& wb, std::uint32_t sheet_id, std::uint32_t row, std::uint32_t col, double base,
                           std::string_view base_name = {}) {
  const std::string anchor = a1::encode_a1(row, col);
  const std::string feedback = a1::encode_a1(row, col + 1U);
  const std::string control = a1::encode_a1(row, col + 2U);
  const std::string reader = a1::encode_a1(row, col + 3U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(sheet_id, row, col + 1U, Value::number(0.0))));
  std::string base_expression;
  if (base_name.empty()) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(sheet_id, row, col + 2U, Value::number(base))));
    base_expression = control;
  } else {
    base_expression = std::string(base_name);
  }
  ASSERT_TRUE(
      static_cast<bool>(wb.set_cell_formula(sheet_id, row, col, "=SEQUENCE(2,1)+" + feedback + "+" + base_expression)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_id, row, col + 3U, "=" + anchor + "*10")));
  Recalculate(wb, false);
  const SpillRegion* prior = wb.sheet(sheet_id).spill_region_at_anchor(row, col);
  ASSERT_NE(prior, nullptr);
  EXPECT_EQ(prior->rows, 2U);
  EXPECT_EQ(prior->cols, 1U);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_id, row, col + 1U, "=" + anchor + "+1")));
  Recalculate(wb, false);
  const std::vector<eval::CellNodeId> marks = CycleMarks(wb, sheet_id);
  for (const eval::CellNodeId& cell : ExpectedFrozenCycleMarks(sheet_id, row, col)) {
    EXPECT_NE(std::find(marks.begin(), marks.end(), cell), marks.end()) << cell.row << "," << cell.col;
  }
  ExpectFrozenSpillValues(wb, sheet_id, row, col, base);
}

void ExpectCrossSheetFrozenSpillCycle(const Workbook& wb) {
  const std::vector<eval::CellNodeId> sheet_one_marks{{0U, 0U, 0U}, {0U, 0U, 3U}};
  const std::vector<eval::CellNodeId> sheet_two_marks{{1U, 0U, 1U}};
  EXPECT_EQ(CycleMarks(wb, 0U), sheet_one_marks);
  EXPECT_EQ(CycleMarks(wb, 1U), sheet_two_marks);
  const SpillRegion* spill = wb.sheet(0U).spill_region_at_anchor(0U, 0U);
  ASSERT_NE(spill, nullptr);
  EXPECT_EQ(spill->rows, 2U);
  EXPECT_EQ(spill->cols, 1U);
  const Value anchor = wb.sheet(0U).resolve_cell_value(0U, 0U);
  const Value child = wb.sheet(0U).resolve_cell_value(1U, 0U);
  const Value reader = wb.sheet(0U).resolve_cell_value(0U, 3U);
  const Value feedback = wb.sheet(1U).resolve_cell_value(0U, 1U);
  ASSERT_TRUE(anchor.is_number()) << anchor.debug_to_string();
  ASSERT_TRUE(child.is_number()) << child.debug_to_string();
  ASSERT_TRUE(reader.is_number()) << reader.debug_to_string();
  ASSERT_TRUE(feedback.is_number()) << feedback.debug_to_string();
  EXPECT_EQ(anchor, Value::number(41.0));
  EXPECT_EQ(child, Value::number(42.0));
  EXPECT_EQ(reader, Value::number(410.0));
  EXPECT_EQ(feedback, Value::number(0.0));
}

// ---------------------------------------------------------------------------
// Row axis
// ---------------------------------------------------------------------------

TEST(StructuralEditMatrix, InsertRowsMovesEveryRowAnchoredStructure) {
  Workbook wb = MakeWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  const Sheet& sheet = wb.sheet(0);
  const std::uint32_t moved = kAnchorRow + kEditCount;

  // 1. Cells.
  ASSERT_NE(sheet.cell_at(moved, kAnchorCol), nullptr);
  EXPECT_EQ(sheet.cell_at(moved, kAnchorCol)->cached_value.as_number(), 10.0);
  EXPECT_EQ(sheet.cell_at(kAnchorRow, kAnchorCol), nullptr) << "value left behind at the pre-edit row";

  // 2. Formula text.
  ASSERT_NE(sheet.cell_at(0, 0), nullptr);
  EXPECT_EQ(sheet.cell_at(0, 0)->formula_text, "=SUM(D7:D8)");

  // 3. Defined names.
  EXPECT_EQ(wb.defined_names().at(0).formula, "Sheet1!$D$7:$D$8");

  // 4. Conditional-format sqref.
  EXPECT_EQ(OnlyCfRange(wb).first.row, moved);
  EXPECT_EQ(OnlyCfRange(wb).last.row, moved + 1U);

  ASSERT_EQ(sheet.hyperlinks().size(), 2U);
  EXPECT_EQ(sheet.hyperlinks()[0].row, moved);
  EXPECT_EQ(sheet.hyperlinks()[0].col, kAnchorCol);
  EXPECT_EQ(sheet.hyperlinks()[0].last_row, moved);
  EXPECT_EQ(sheet.hyperlinks()[0].last_col, kAnchorCol);
  EXPECT_EQ(sheet.hyperlinks()[1].row, moved);
  EXPECT_EQ(sheet.hyperlinks()[1].col, kAnchorCol);
  EXPECT_EQ(sheet.hyperlinks()[1].last_row, moved + 1U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_col, kAnchorCol + 1U);

  ExpectRowEditMovedRectangles(sheet, moved);

  // 5. Row layout.
  ASSERT_EQ(sheet.layout().row_overrides.size(), 1U);
  EXPECT_EQ(sheet.layout().row_overrides.at(0).row, moved);

  // 6. Manual row breaks.
  ASSERT_EQ(sheet.print_settings().manual_row_breaks.size(), 1U);
  EXPECT_EQ(sheet.print_settings().manual_row_breaks.at(0).id, moved);

  // 7. Pivot anchor.
  ASSERT_EQ(sheet.pivot_tables().size(), 1U);
  EXPECT_EQ(sheet.pivot_tables().at(0)->anchor_row(), moved);

  // 8. Auto-filter ref.
  ExpectAutoFilterRef(sheet, "D7:E8");

  // 9. Table ref.
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.tables().at(0).ref, "D7:D8");

  // 10. Dependency graph: writing to a shifted cell must reach the formula.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, moved, kAnchorCol, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 21.0);
}

TEST(StructuralEditMatrix, DeleteRowsMovesEveryRowAnchoredStructure) {
  Workbook wb = MakeWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, kEditOrigin, kEditCount)));
  const Sheet& sheet = wb.sheet(0);
  const std::uint32_t moved = kAnchorRow - kEditCount;

  ASSERT_NE(sheet.cell_at(moved, kAnchorCol), nullptr);
  EXPECT_EQ(sheet.cell_at(moved, kAnchorCol)->cached_value.as_number(), 10.0);

  ASSERT_NE(sheet.cell_at(0, 0), nullptr);
  EXPECT_EQ(sheet.cell_at(0, 0)->formula_text, "=SUM(D5:D6)");

  EXPECT_EQ(wb.defined_names().at(0).formula, "Sheet1!$D$5:$D$6");

  EXPECT_EQ(OnlyCfRange(wb).first.row, moved);
  EXPECT_EQ(OnlyCfRange(wb).last.row, moved + 1U);

  ASSERT_EQ(sheet.hyperlinks().size(), 2U);
  EXPECT_EQ(sheet.hyperlinks()[0].row, moved);
  EXPECT_EQ(sheet.hyperlinks()[0].col, kAnchorCol);
  EXPECT_EQ(sheet.hyperlinks()[0].last_row, moved);
  EXPECT_EQ(sheet.hyperlinks()[0].last_col, kAnchorCol);
  EXPECT_EQ(sheet.hyperlinks()[1].row, moved);
  EXPECT_EQ(sheet.hyperlinks()[1].col, kAnchorCol);
  EXPECT_EQ(sheet.hyperlinks()[1].last_row, moved + 1U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_col, kAnchorCol + 1U);

  ExpectRowEditMovedRectangles(sheet, moved);

  ASSERT_EQ(sheet.layout().row_overrides.size(), 1U);
  EXPECT_EQ(sheet.layout().row_overrides.at(0).row, moved);

  ASSERT_EQ(sheet.print_settings().manual_row_breaks.size(), 1U);
  EXPECT_EQ(sheet.print_settings().manual_row_breaks.at(0).id, moved);

  ASSERT_EQ(sheet.pivot_tables().size(), 1U);
  EXPECT_EQ(sheet.pivot_tables().at(0)->anchor_row(), moved);

  ExpectAutoFilterRef(sheet, "D5:E6");

  EXPECT_EQ(wb.tables().at(0).ref, "D5:D6");

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, moved, kAnchorCol, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 21.0);
}

// ---------------------------------------------------------------------------
// Column axis
// ---------------------------------------------------------------------------

TEST(StructuralEditMatrix, InsertColsMovesEveryColumnAnchoredStructure) {
  Workbook wb = MakeWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, kEditOrigin, kEditCount)));
  const Sheet& sheet = wb.sheet(0);
  const std::uint32_t moved = kAnchorCol + kEditCount;

  ASSERT_NE(sheet.cell_at(kAnchorRow, moved), nullptr);
  EXPECT_EQ(sheet.cell_at(kAnchorRow, moved)->cached_value.as_number(), 10.0);
  // A column insert shifts within each row's dense cell vector, so the vacated
  // slot stays addressable and must read back blank rather than keeping the
  // old value (a row insert erases the whole row, hence the null check there).
  const Cell* vacated = sheet.cell_at(kAnchorRow, kAnchorCol);
  EXPECT_TRUE(vacated == nullptr || vacated->cached_value.is_blank()) << "value left behind at the pre-edit column";

  // The formula itself sits at (0, 0), which the insert at column 1 does not
  // move; only its references shift from column D to column E.
  ASSERT_NE(sheet.cell_at(0, 0), nullptr);
  EXPECT_EQ(sheet.cell_at(0, 0)->formula_text, "=SUM(E6:E7)");

  EXPECT_EQ(wb.defined_names().at(0).formula, "Sheet1!$E$6:$E$7");

  EXPECT_EQ(OnlyCfRange(wb).first.col, moved);
  EXPECT_EQ(OnlyCfRange(wb).last.col, moved);

  ASSERT_EQ(sheet.hyperlinks().size(), 2U);
  EXPECT_EQ(sheet.hyperlinks()[0].row, kAnchorRow);
  EXPECT_EQ(sheet.hyperlinks()[0].col, moved);
  EXPECT_EQ(sheet.hyperlinks()[0].last_row, kAnchorRow);
  EXPECT_EQ(sheet.hyperlinks()[0].last_col, moved);
  EXPECT_EQ(sheet.hyperlinks()[1].row, kAnchorRow);
  EXPECT_EQ(sheet.hyperlinks()[1].col, moved);
  EXPECT_EQ(sheet.hyperlinks()[1].last_row, kAnchorRow + 1U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_col, moved + 1U);

  ExpectColEditMovedRectangles(sheet, moved);

  ASSERT_EQ(sheet.layout().columns.size(), 1U);
  EXPECT_EQ(sheet.layout().columns.at(0).first, moved);
  EXPECT_EQ(sheet.layout().columns.at(0).last, moved);

  ASSERT_EQ(sheet.print_settings().manual_col_breaks.size(), 1U);
  EXPECT_EQ(sheet.print_settings().manual_col_breaks.at(0).id, moved);

  ASSERT_EQ(sheet.pivot_tables().size(), 1U);
  EXPECT_EQ(sheet.pivot_tables().at(0)->anchor_col(), moved);

  ExpectAutoFilterRef(sheet, "E6:F7");

  EXPECT_EQ(wb.tables().at(0).ref, "E6:E7");

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, kAnchorRow, moved, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 21.0);
}

TEST(StructuralEditMatrix, DeleteColsMovesEveryColumnAnchoredStructure) {
  Workbook wb = MakeWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, kEditOrigin, kEditCount)));
  const Sheet& sheet = wb.sheet(0);
  const std::uint32_t moved = kAnchorCol - kEditCount;

  ASSERT_NE(sheet.cell_at(kAnchorRow, moved), nullptr);
  EXPECT_EQ(sheet.cell_at(kAnchorRow, moved)->cached_value.as_number(), 10.0);

  ASSERT_NE(sheet.cell_at(0, 0), nullptr);
  EXPECT_EQ(sheet.cell_at(0, 0)->formula_text, "=SUM(C6:C7)");

  EXPECT_EQ(wb.defined_names().at(0).formula, "Sheet1!$C$6:$C$7");

  EXPECT_EQ(OnlyCfRange(wb).first.col, moved);
  EXPECT_EQ(OnlyCfRange(wb).last.col, moved);

  ASSERT_EQ(sheet.hyperlinks().size(), 2U);
  EXPECT_EQ(sheet.hyperlinks()[0].row, kAnchorRow);
  EXPECT_EQ(sheet.hyperlinks()[0].col, moved);
  EXPECT_EQ(sheet.hyperlinks()[0].last_row, kAnchorRow);
  EXPECT_EQ(sheet.hyperlinks()[0].last_col, moved);
  EXPECT_EQ(sheet.hyperlinks()[1].row, kAnchorRow);
  EXPECT_EQ(sheet.hyperlinks()[1].col, moved);
  EXPECT_EQ(sheet.hyperlinks()[1].last_row, kAnchorRow + 1U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_col, moved + 1U);

  ExpectColEditMovedRectangles(sheet, moved);

  ASSERT_EQ(sheet.layout().columns.size(), 1U);
  EXPECT_EQ(sheet.layout().columns.at(0).first, moved);

  ASSERT_EQ(sheet.print_settings().manual_col_breaks.size(), 1U);
  EXPECT_EQ(sheet.print_settings().manual_col_breaks.at(0).id, moved);

  ASSERT_EQ(sheet.pivot_tables().size(), 1U);
  EXPECT_EQ(sheet.pivot_tables().at(0)->anchor_col(), moved);

  ExpectAutoFilterRef(sheet, "C6:D7");

  EXPECT_EQ(wb.tables().at(0).ref, "C6:C7");

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, kAnchorRow, moved, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 21.0);
}

// One cell through an edit: before the index it stays, inside a delete or
// pushed off the grid it goes (unchanged), outside a band it stays.
TEST(StructuralEditMatrix, ShiftCellFollowsTheEditRule) {
  const auto shifted = [](const StructuralEdit& edit, std::uint32_t row, std::uint32_t col) {
    const bool kept = shift_cell(edit, row, col);
    return std::vector<std::uint32_t>{kept ? 1U : 0U, row, col};
  };
  const StructuralEdit insert_rows{4U, 2U, false, true, std::nullopt};
  EXPECT_EQ(shifted(insert_rows, 3U, 7U), (std::vector<std::uint32_t>{1U, 3U, 7U}));
  EXPECT_EQ(shifted(insert_rows, 4U, 7U), (std::vector<std::uint32_t>{1U, 6U, 7U}));
  EXPECT_EQ(shifted(insert_rows, a1::kMaxRows - 2U, 7U), (std::vector<std::uint32_t>{0U, a1::kMaxRows - 2U, 7U}));
  EXPECT_EQ(shifted(insert_rows, a1::kMaxRows - 3U, 7U), (std::vector<std::uint32_t>{1U, a1::kMaxRows - 1U, 7U}));
  const StructuralEdit delete_cols{4U, 2U, true, false, std::nullopt};
  EXPECT_EQ(shifted(delete_cols, 9U, 3U), (std::vector<std::uint32_t>{1U, 9U, 3U}));
  EXPECT_EQ(shifted(delete_cols, 9U, 4U), (std::vector<std::uint32_t>{0U, 9U, 4U}));
  EXPECT_EQ(shifted(delete_cols, 9U, 5U), (std::vector<std::uint32_t>{0U, 9U, 5U}));
  EXPECT_EQ(shifted(delete_cols, 9U, 6U), (std::vector<std::uint32_t>{1U, 9U, 4U}));
  const StructuralEdit band_delete{4U, 2U, true, true, Band{2U, 3U}};
  EXPECT_EQ(shifted(band_delete, 8U, 1U), (std::vector<std::uint32_t>{1U, 8U, 1U}));
  EXPECT_EQ(shifted(band_delete, 8U, 3U), (std::vector<std::uint32_t>{1U, 6U, 3U}));
  EXPECT_EQ(shifted(band_delete, 8U, 4U), (std::vector<std::uint32_t>{1U, 8U, 4U}));
  EXPECT_EQ(shifted(band_delete, 5U, 2U), (std::vector<std::uint32_t>{0U, 5U, 2U}));
}

// An edit that moves a defined name recomputes the edited sheet's formulas, moved or not, and the name's readers:
// B1, C1 (reads Rate) and B6 (moved, reads it). Sheet2's formula names neither and keeps its value.
TEST(StructuralEditMatrix, NameShiftingEditEvaluatesTheNameReadersNext) {
  Workbook wb = Workbook::create();
  const std::size_t other = wb.add_sheet("Sheet2");
  for (std::uint32_t row = 0; row < 6U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 0, Value::number(row + 1.0))));
  }
  wb.set_defined_names({DefinedName{"Rate", "Sheet1!$A$5", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=A1*2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 2, "=Rate")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 5, 1, "=Rate+A6")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(other, 0, 0, "=1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 3U);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->cached_value.as_number(), 5.0);
  EXPECT_EQ(wb.sheet(0).cell_at(6, 1)->formula_text, "=Rate+A7");
  EXPECT_EQ(wb.sheet(0).cell_at(6, 1)->cached_value.as_number(), 11.0);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 2, 1)));
  stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 3U);
  EXPECT_EQ(wb.sheet(0).cell_at(5, 1)->formula_text, "=Rate+A6");
  EXPECT_EQ(wb.sheet(0).cell_at(5, 1)->cached_value.as_number(), 11.0);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 1)->cached_value.as_number(), 2.0);
}

eval::HostCallOutcome StartStreamToken(eval::HostCall& call, void* user_data) {
  const auto token = call.create_token();
  if (!token) {
    return eval::HostCallOutcome::kFailed;
  }
  *static_cast<std::uint64_t*>(user_data) = token.value();
  return eval::HostCallOutcome::kOk;
}

void CancelStreamToken(std::uint64_t, void*) {}

// A host subscription moves with its cell when the edit also moves a defined name.
TEST(StructuralEditMatrix, NameShiftingEditCarriesHostTouches) {
  Workbook wb = Workbook::create();
  std::uint64_t token = 0U;
  eval::HostFunctionSpec spec;
  spec.name = "TOUCHFN";
  spec.mode = eval::HostFunctionMode::kStream;
  spec.callback = &StartStreamToken;
  spec.user_data = &token;
  spec.on_cancel = &CancelStreamToken;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  wb.set_defined_names({DefinedName{"Rate", "Sheet1!$A$5", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 5, 1, "=TOUCHFN()")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const eval::CellNodeId before{0U, 5U, 1U};
  const std::vector<std::uint64_t> touches = wb.host_tokens().capture_touches(before);
  ASSERT_EQ(touches, std::vector<std::uint64_t>{token});

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  EXPECT_TRUE(wb.host_tokens().capture_touches(before).empty());
  EXPECT_EQ(wb.host_tokens().capture_touches(eval::CellNodeId{0U, 6U, 1U}), touches);
}

// Every cell's cached value after the caller's recalc equals what a full recalc then produces.
void ExpectValuesMatchFullRecalc(Workbook& wb) {
  std::vector<std::vector<std::pair<CellAddress, Value>>> before(wb.sheet_count());
  // A cached text belongs to its cell and goes when the recalc rewrites it, so the kept value reads a copy.
  std::deque<std::string> texts;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (const auto& [row, cells] : wb.sheet(s).rows()) {
      for (const auto& [col, cell] : cells) {
        Value kept = cell.cached_value;
        if (kept.is_text()) {
          kept = Value::text(texts.emplace_back(kept.as_text()));
        }
        before[s].emplace_back(CellAddress{row, static_cast<std::uint32_t>(col)}, kept);
      }
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (const auto& [address, value] : before[s]) {
      const Cell* cell = wb.sheet(s).cell_at(address.row, address.col);
      ASSERT_NE(cell, nullptr);
      EXPECT_TRUE(cell->cached_value == value) << "sheet " << s << " row " << address.row << " col " << address.col;
    }
  }
}

// Rate = Sheet1!$A$5 over A1:A6 = 1..6, so an insert above row 5 moves its target to $A$6.
Workbook MakeRateWorkbook() {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  for (std::uint32_t row = 0; row < 6U; ++row) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 0, Value::number(row + 1.0))));
  }
  wb.set_defined_names({DefinedName{"Rate", "Sheet1!$A$5", -1, false, ""}});
  return wb;
}

// A workbook name with a sheet-unqualified body keeps its text through the edit, yet its reader on the edited sheet
// now reads the cell the edit moved into the named address.
TEST(StructuralEditMatrix, UnqualifiedNameReaderRecomputesAfterAnEdit) {
  Workbook wb = MakeRateWorkbook();
  wb.set_defined_names({DefinedName{"Here", "$A$5", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=Here")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 1, "=Here")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(0).cell_at(0, 1)->cached_value.as_number(), 5.0);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.defined_names()[0].formula, "$A$5");
  EXPECT_EQ(wb.sheet(0).cell_at(0, 1)->cached_value.as_number(), 4.0);
  ExpectValuesMatchFullRecalc(wb);
}

// A reader whose text the edit leaves alone still sees the name's new target.
TEST(StructuralEditMatrix, NameShiftingEditUpdatesAReaderWithNoTextChange) {
  Workbook wb = MakeRateWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, "=ROW(Rate)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 1, 0, "=CELL(\"address\",Rate)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(1).cell_at(0, 0)->cached_value.as_number(), 5.0);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(1).cell_at(0, 0)->formula_text, "=ROW(Rate)");
  EXPECT_EQ(wb.sheet(1).cell_at(0, 0)->cached_value.as_number(), 6.0);
  EXPECT_EQ(wb.sheet(1).cell_at(1, 0)->cached_value.as_text(), "Sheet1!$A$6");
  ExpectValuesMatchFullRecalc(wb);
}

// Dynamic-reference readers on another sheet, neither moved nor rewritten, follow the cells the edit moved.
TEST(StructuralEditMatrix, NameShiftingEditKeepsDynamicReadersExact) {
  Workbook wb = MakeRateWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, "=INDIRECT(\"Sheet1!A5\")")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 1, 0, "=OFFSET(Sheet1!A1,4,0)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(1).cell_at(0, 0)->cached_value.as_number(), 5.0);
  ASSERT_EQ(wb.sheet(1).cell_at(1, 0)->cached_value.as_number(), 5.0);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(1).cell_at(1, 0)->formula_text, "=OFFSET(Sheet1!A1,4,0)");
  EXPECT_EQ(wb.sheet(1).cell_at(0, 0)->cached_value.as_number(), 4.0);
  EXPECT_EQ(wb.sheet(1).cell_at(1, 0)->cached_value.as_number(), 4.0);
  ExpectValuesMatchFullRecalc(wb);
}

// With iteration off, a cycle the edit does not touch keeps its values.
TEST(StructuralEditMatrix, NameShiftingEditKeepsAnUntouchedCycleWithIterationOff) {
  Workbook wb = MakeRateWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 1, "=C1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 2, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value b1 = wb.sheet(1).cell_at(0, 1)->cached_value;
  const Value c1 = wb.sheet(1).cell_at(0, 2)->cached_value;

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_TRUE(wb.sheet(1).cell_at(0, 1)->cached_value == b1);
  EXPECT_TRUE(wb.sheet(1).cell_at(0, 2)->cached_value == c1);
}

// A spill whose anchor reads no rewritten name keeps its geometry; one that reads the name reshapes.
TEST(StructuralEditMatrix, NameShiftingEditKeepsAnUnrelatedSpill) {
  Workbook wb = MakeRateWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 2, "=SUM(A1#)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 4, "=SEQUENCE(ROW(Rate))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(1).spill_region_at_anchor(0, 4), nullptr);
  ASSERT_EQ(wb.sheet(1).spill_region_at_anchor(0, 4)->rows, 5U);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 2, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(1).spill_region_at_anchor(0, 0), nullptr);
  EXPECT_EQ(wb.sheet(1).spill_region_at_anchor(0, 0)->rows, 3U);
  EXPECT_EQ(wb.sheet(1).cell_at(0, 2)->cached_value.as_number(), 6.0);
  ASSERT_NE(wb.sheet(1).spill_region_at_anchor(0, 4), nullptr);
  EXPECT_EQ(wb.sheet(1).spill_region_at_anchor(0, 4)->rows, 6U);
  ExpectValuesMatchFullRecalc(wb);
}

// A delete that consumes the sheet AutoFilter erases `_FilterDatabase`; its reader is evaluated next.
TEST(StructuralEditMatrix, NameErasingEditEvaluatesTheReaders) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_auto_filter(io::auto_filter_from_xml("<autoFilter ref=\"D6:E7\"/>"));
  wb.set_defined_names({DefinedName{"_xlnm._FilterDatabase", "Sheet1!$D$6:$E$7", 0, true, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=ROWS(_xlnm._FilterDatabase)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 2.0);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 5, 2)));
  ASSERT_TRUE(wb.defined_names().empty());
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0).cell_at(0, 0)->cached_value.is_error());
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_error(), ErrorCode::Name);
  ExpectValuesMatchFullRecalc(wb);
}

TEST(StructuralEditMatrix, DeleteRowsShrinksTheAutoFilterRef) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_auto_filter(io::auto_filter_from_xml("<autoFilter ref=\"D6:E8\"/>"));

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 7, 1)));
  EXPECT_EQ(io::auto_filter_xml(wb.sheet(0).auto_filter()), "<autoFilter ref=\"D6:E7\"/>");
}

TEST(StructuralEditMatrix, DeleteRowsDropsAnAutoFilterWhoseRangeIsFullyConsumed) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_auto_filter(
      io::auto_filter_from_xml("<autoFilter ref=\"D6:E7\"><filterColumn colId=\"0\"/></autoFilter>"));

  // Deleting every filtered row leaves no rectangle to attach the filter to,
  // which Excel resolves by dropping the element rather than keeping an
  // empty one.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 5, 2)));
  EXPECT_TRUE(io::auto_filter_xml(wb.sheet(0).auto_filter()).empty());
}

TEST(StructuralEditMatrix, InsertColsKeepsASingleCellAutoFilterRefSingleCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_auto_filter(io::auto_filter_from_xml("<autoFilter ref=\"D6\"/>"));

  // A one-cell `ref` is written without the `:` form, and stays that way.
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, 1, 2)));
  EXPECT_EQ(io::auto_filter_xml(wb.sheet(0).auto_filter()), "<autoFilter ref=\"F6\"/>");
}

TEST(StructuralEditMatrix, EditsLeaveAnUnparsableAutoFilterRefAlone) {
  Workbook wb = Workbook::create();
  // A `ref` this layer cannot decode is retained verbatim rather than
  // rewritten from a guess.
  const std::string original = "<autoFilter ref=\"Sheet1!D6:E7\"/>";
  wb.sheet(0).set_auto_filter(io::auto_filter_from_xml(original));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 1, 1)));
  EXPECT_EQ(io::auto_filter_xml(wb.sheet(0).auto_filter()), original);
}

// The worksheet `<extLst>` is retained verbatim, but its x14 ranges and
// formulas move with the edit, as Excel moves them: the x14 CF range stays
// equal to the legacy sqref it extends, and a sparkline's location and
// source move like ordinary references. Excel-saved counterparts are
// compared in tests/unit/io/x14_structural_edit_fixture_test.cpp.

namespace {

const char kExtLstDataBarAndSparkline[] =
    "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\">"
    "<x14:conditionalFormattings><x14:conditionalFormatting>"
    "<x14:cfRule type=\"dataBar\" id=\"{00000000-0000-0000-0000-000000000001}\"/>"
    "<xm:sqref>A1:A10</xm:sqref>"
    "</x14:conditionalFormatting></x14:conditionalFormattings></ext>"
    "<ext uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\">"
    "<x14:sparklineGroups><x14:sparklineGroup><x14:colorSeries rgb=\"FF376092\"/><x14:sparklines>"
    "<x14:sparkline><xm:f>Sheet1!A1:A10</xm:f><xm:sqref>C1</xm:sqref></x14:sparkline>"
    "</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>";

void AddLinkedDataBar(Sheet& sheet) {
  cf::ConditionalFormat block;
  block.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule rule;
  rule.type = cf::RuleType::DataBar;
  rule.id = "{00000000-0000-0000-0000-000000000001}";
  block.rules.push_back(rule);
  sheet.mutable_conditional_formats().push_back(block);
}

}  // namespace

TEST(StructuralEditMatrix, EditsMoveExtLstRangesAndFormulas) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_ext_lst_xml(kExtLstDataBarAndSparkline);
  AddLinkedDataBar(sheet);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 5)));

  ASSERT_EQ(sheet.conditional_formats().size(), 1U);
  ASSERT_EQ(sheet.conditional_formats()[0].sqref.size(), 1U);
  EXPECT_EQ(sheet.conditional_formats()[0].sqref[0].first.row, 5U);
  EXPECT_EQ(sheet.conditional_formats()[0].sqref[0].last.row, 14U);
  std::string expected = kExtLstDataBarAndSparkline;
  expected.replace(expected.find("A1:A10</xm:sqref>"), 6, "A6:A15");
  expected.replace(expected.find("Sheet1!A1:A10"), 13, "Sheet1!A6:A15");
  expected.replace(expected.find("C1</xm:sqref>"), 2, "C6");
  EXPECT_EQ(sheet.ext_lst_xml(), expected);
}

TEST(StructuralEditMatrix, DeletingASparklineLocationRemovesItsGroup) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_ext_lst_xml(kExtLstDataBarAndSparkline);
  AddLinkedDataBar(sheet);

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 2, 1)));

  EXPECT_EQ(sheet.ext_lst_xml(),
            "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\">"
            "<x14:conditionalFormattings><x14:conditionalFormatting>"
            "<x14:cfRule type=\"dataBar\" id=\"{00000000-0000-0000-0000-000000000001}\"/>"
            "<xm:sqref>A1:A10</xm:sqref>"
            "</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>");
}

TEST(StructuralEditMatrix, DeletingEveryExtLstRangeEmptiesIt) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_ext_lst_xml(kExtLstDataBarAndSparkline);
  AddLinkedDataBar(sheet);

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 0, 3)));

  EXPECT_TRUE(sheet.conditional_formats().empty());
  EXPECT_EQ(sheet.ext_lst_xml(), "");
}

// A retained `<worksheet>` child that names cells moves with a row/column
// edit, as the modelled structures beside it do; the per-kind rules are
// pinned against Excel in unit/io/retained_children_edit_fixture_test.cpp.

TEST(StructuralEditMatrix, EditsMoveRawWorksheetChildrenWithTheModelledRanges) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);

  // `<sortState>` is the everyday case: Excel writes it whenever a range
  // is sorted without a table, and it names a rectangle.
  sheet.mutable_raw_extensions().push_back(
      WorksheetRawChild{11U, "<sortState ref=\"A1:C10\"><sortCondition ref=\"A1:A10\"/></sortState>"});
  sheet.mutable_merges().push_back(MergeRange{0U, 0U, 9U, 2U});

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 5)));

  ASSERT_EQ(sheet.merges().size(), 1U);
  EXPECT_EQ(sheet.merges()[0].first_row, 5U);
  EXPECT_EQ(sheet.merges()[0].last_row, 14U);
  ASSERT_EQ(sheet.raw_extensions().size(), 1U);
  EXPECT_EQ(sheet.raw_extensions()[0].xml, "<sortState ref=\"A6:C15\"><sortCondition ref=\"A6:A15\"/></sortState>");
}

TEST(StructuralEditMatrix, DeleteRowsShrinksHyperlinkRange) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Hyperlink single;
  single.row = 5;
  single.col = 3;
  single.last_row = 5;
  single.last_col = 3;
  Hyperlink range;
  range.row = 5;
  range.col = 3;
  range.last_row = 6;
  range.last_col = 4;
  sheet.mutable_hyperlinks() = {single, range};

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 6, 1)));
  ASSERT_EQ(sheet.hyperlinks().size(), 2U);
  EXPECT_EQ(sheet.hyperlinks()[0].row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[0].col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[0].last_row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[0].last_col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[1].row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[1].col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_col, 4U);
}

TEST(StructuralEditMatrix, DeleteRowsDropsFullyConsumedHyperlinkRange) {
  Workbook wb = Workbook::create();
  Hyperlink range;
  range.row = 5;
  range.col = 3;
  range.last_row = 6;
  range.last_col = 4;
  wb.sheet(0).mutable_hyperlinks().push_back(range);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 5, 2)));
  EXPECT_TRUE(wb.sheet(0).hyperlinks().empty());
}

TEST(StructuralEditMatrix, DeleteColsShrinksHyperlinkRange) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Hyperlink single;
  single.row = 5;
  single.col = 3;
  single.last_row = 5;
  single.last_col = 3;
  Hyperlink range;
  range.row = 5;
  range.col = 3;
  range.last_row = 6;
  range.last_col = 4;
  sheet.mutable_hyperlinks() = {single, range};

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 4, 1)));
  ASSERT_EQ(sheet.hyperlinks().size(), 2U);
  EXPECT_EQ(sheet.hyperlinks()[0].col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[0].row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[0].last_col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[0].last_row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[1].col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[1].row, 5U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_col, 3U);
  EXPECT_EQ(sheet.hyperlinks()[1].last_row, 6U);
}

TEST(StructuralEditMatrix, DeleteColsDropsFullyConsumedHyperlinkRange) {
  Workbook wb = Workbook::create();
  Hyperlink range;
  range.row = 5;
  range.col = 3;
  range.last_row = 6;
  range.last_col = 4;
  wb.sheet(0).mutable_hyperlinks().push_back(range);

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 3, 2)));
  EXPECT_TRUE(wb.sheet(0).hyperlinks().empty());
}

// ---------------------------------------------------------------------------
// Cross-sheet metadata formulas
// ---------------------------------------------------------------------------
//
// The coordinate half of a structure is sheet-local, but its formula half is
// not: a rule, link, validation, table column or pivot source on any sheet may
// name the edited sheet, and those references shift exactly like a cell
// formula's do. Text and coordinates are separate concerns here — the same
// edit that shifts Sheet2's reference to Sheet1 must leave Sheet2's own sqref
// and its own unqualified references alone.

TEST(StructuralEditMatrix, CrossSheetConditionalFormatFormulaShiftsOnEveryEdit) {
  Workbook inserted_rows = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(inserted_rows.insert_rows(0, kEditOrigin, kEditCount)));
  EXPECT_EQ(CrossSheetCfFormula(inserted_rows), "Sheet1!D7>0");

  Workbook deleted_rows = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(deleted_rows.delete_rows(0, kEditOrigin, kEditCount)));
  EXPECT_EQ(CrossSheetCfFormula(deleted_rows), "Sheet1!D5>0");

  Workbook inserted_cols = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(inserted_cols.insert_cols(0, kEditOrigin, kEditCount)));
  EXPECT_EQ(CrossSheetCfFormula(inserted_cols), "Sheet1!E6>0");

  Workbook deleted_cols = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(deleted_cols.delete_cols(0, kEditOrigin, kEditCount)));
  EXPECT_EQ(CrossSheetCfFormula(deleted_cols), "Sheet1!C6>0");
}

TEST(StructuralEditMatrix, CrossSheetConditionalFormatFormulaBecomesRefWhenTargetDeleted) {
  Workbook wb = MakeCrossSheetWorkbook();
  // Both anchor rows: the pivot there moves or goes whole.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, kAnchorRow, 2U)));
  EXPECT_EQ(CrossSheetCfFormula(wb), "Sheet1!#REF!>0");
}

TEST(StructuralEditMatrix, LocalConditionalFormatOnOtherSheetIsNotShifted) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  ASSERT_TRUE(wb.sheet(1).conditional_formats().at(1).rules.at(0).formula1.has_value());
  EXPECT_EQ(*wb.sheet(1).conditional_formats().at(1).rules.at(0).formula1, "D6>5")
      << "an unqualified reference on Sheet2 names Sheet2, which the edit did not touch";
}

TEST(StructuralEditMatrix, TargetSheetConditionalFormatFormulaStillShifts) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  ASSERT_TRUE(wb.sheet(0).conditional_formats().at(0).rules.at(0).formula1.has_value());
  EXPECT_EQ(*wb.sheet(0).conditional_formats().at(0).rules.at(0).formula1, "D8>5");
}

TEST(StructuralEditMatrix, CrossSheetConditionalFormatSqrefIsNotShifted) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  const cf::CFCellRange& range = wb.sheet(1).conditional_formats().at(0).sqref.at(0);
  EXPECT_EQ(range.first.row, kAnchorRow);
  EXPECT_EQ(range.last.row, kAnchorRow + 1U);
  EXPECT_EQ(range.first.col, kAnchorCol);
}

// Excel never rewrites an internal hyperlink's location: not on an insert,
// not when the target row is deleted, not when the target sheet is renamed.
TEST(StructuralEditMatrix, CrossSheetHyperlinkLocationKeepsItsTextOnEveryEdit) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  // The target D6 is now D7; delete both anchor rows (the pivot there goes whole).
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, kAnchorRow + 1U, 2U)));
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0, "X")));
  ASSERT_EQ(wb.sheet(1).hyperlinks().size(), 2U);
  EXPECT_EQ(wb.sheet(1).hyperlinks()[0].location, "Sheet1!D6");
  EXPECT_EQ(wb.sheet(1).hyperlinks()[1].location, "#Sheet1!D6");
  EXPECT_EQ(wb.sheet(1).hyperlinks()[0].row, 0U) << "the link anchor lives on Sheet2 and does not move";
}

TEST(StructuralEditMatrix, TargetSheetValidationListFormulaShiftsOnRowInsert) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  ASSERT_EQ(wb.sheet(0).validations().size(), 1U);
  EXPECT_EQ(wb.sheet(0).validations()[0].formula1, "$D$7:$D$8");
}

TEST(StructuralEditMatrix, CrossSheetValidationFormulaShiftsOnRowInsert) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  ASSERT_EQ(wb.sheet(1).validations().size(), 1U);
  EXPECT_EQ(wb.sheet(1).validations()[0].formula1, "Sheet1!$D$7:$D$8");
}

TEST(StructuralEditMatrix, CrossSheetTableCalculatedColumnFormulaShifts) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  ASSERT_EQ(wb.tables().size(), 2U);
  ASSERT_EQ(wb.tables().at(1).columns.size(), 1U);
  EXPECT_EQ(wb.tables().at(1).columns.at(0).calculated_column_formula, "Sheet1!D7*2");
  EXPECT_EQ(wb.tables().at(1).ref, "A1:B2") << "the table's own range lives on Sheet2 and does not move";
}

TEST(StructuralEditMatrix, PivotWorksheetSourceRefShiftsOnRowInsert) {
  Workbook wb = MakeCrossSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  ASSERT_EQ(wb.pivot_caches().size(), 1U);
  ASSERT_NE(wb.pivot_caches()[0], nullptr);
  EXPECT_EQ(wb.pivot_caches()[0]->worksheet_source().ref, "$D$7:$D$8");
  EXPECT_EQ(wb.pivot_caches()[0]->worksheet_source().sheet, "Sheet1");
}

TEST(StructuralEditMatrix, UnownedMetadataDoesNotBorrowFirstSheetTransform) {
  for (const bool rows : {false, true}) {
    for (const bool insert : {false, true}) {
      SCOPED_TRACE(std::string(rows ? "rows" : "cols") + (insert ? " insert" : " delete"));
      Workbook wb = MakeCrossSheetWorkbookWithUnownedSources();
      if (rows) {
        ASSERT_TRUE(static_cast<bool>(insert ? wb.insert_rows(0, kEditOrigin, kEditCount)
                                             : wb.delete_rows(0, kEditOrigin, kEditCount)));
      } else {
        ASSERT_TRUE(static_cast<bool>(insert ? wb.insert_cols(0, kEditOrigin, kEditCount)
                                             : wb.delete_cols(0, kEditOrigin, kEditCount)));
      }

      const std::string local_ref = rows ? (insert ? "$D$7:$D$8" : "$D$5:$D$6") : (insert ? "$E$6:$E$7" : "$C$6:$C$7");
      const std::string qualified_ref = rows ? (insert ? "Sheet1!$D$7:$D$8" : "Sheet1!$D$5:$D$6")
                                             : (insert ? "Sheet1!$E$6:$E$7" : "Sheet1!$C$6:$C$7");

      ASSERT_EQ(wb.pivot_caches().size(), 4U);
      ASSERT_NE(wb.pivot_caches()[0], nullptr);
      ASSERT_NE(wb.pivot_caches()[1], nullptr);
      ASSERT_NE(wb.pivot_caches()[2], nullptr);
      ASSERT_NE(wb.pivot_caches()[3], nullptr);
      EXPECT_EQ(wb.pivot_caches()[0]->worksheet_source().ref, local_ref);
      EXPECT_EQ(wb.pivot_caches()[1]->worksheet_source().ref, "$D$6:$D$7")
          << "a source on a missing sheet has no safe local owner";
      EXPECT_EQ(wb.pivot_caches()[2]->worksheet_source().ref, qualified_ref)
          << "a qualified source still follows Sheet1 even without worksheetSource/@sheet";
      EXPECT_EQ(wb.pivot_caches()[3]->worksheet_source().ref, "$D$6:$D$7")
          << "a valid source on Sheet2 is outside the edited sheet";

      ASSERT_EQ(wb.tables().size(), 3U);
      EXPECT_EQ(wb.tables()[0].ref, rows ? (insert ? "D7:D8" : "D5:D6") : (insert ? "E6:E7" : "C6:C7"));
      EXPECT_EQ(wb.tables()[1].ref, "A1:B2");
      EXPECT_EQ(wb.tables()[2].ref, "D6:D7") << "a table whose sheet index is outside the workbook has no local owner";
      EXPECT_EQ(wb.tables()[2].columns[0].calculated_column_formula,
                rows ? (insert ? "Sheet1!D7*2" : "Sheet1!D5*2") : (insert ? "Sheet1!E6*2" : "Sheet1!C6*2"));
    }
  }
}

TEST(StructuralEditMatrix, DefinedNamesUseTheirOwningSheetTransform) {
  const auto run_case = [](const bool rows, const bool deletion) {
    SCOPED_TRACE(std::string(rows ? "rows" : "cols") + (deletion ? " delete" : " insert"));
    Workbook wb = MakeDefinedNameOwnerWorkbook();
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    const Cell* initial_local = wb.sheet(0).cell_at(0, 2);
    const Cell* initial_other_local = wb.sheet(1).cell_at(0, 2);
    const Cell* initial_other_qualified = wb.sheet(1).cell_at(0, 3);
    ASSERT_NE(initial_local, nullptr);
    ASSERT_NE(initial_other_local, nullptr);
    ASSERT_NE(initial_other_qualified, nullptr);
    ASSERT_TRUE(initial_local->cached_value.is_number());
    ASSERT_TRUE(initial_other_local->cached_value.is_number());
    ASSERT_TRUE(initial_other_qualified->cached_value.is_number());
    EXPECT_EQ(initial_local->cached_value.as_number(), 7.0);
    EXPECT_EQ(initial_other_local->cached_value.as_number(), 11.0);
    EXPECT_EQ(initial_other_qualified->cached_value.as_number(), 7.0);

    if (rows) {
      ASSERT_TRUE(static_cast<bool>(deletion ? wb.delete_rows(0, 0, 1) : wb.insert_rows(0, 0, 1)));
    } else {
      ASSERT_TRUE(static_cast<bool>(deletion ? wb.delete_cols(0, 0, 1) : wb.insert_cols(0, 0, 1)));
    }

    const std::string local_formula = deletion ? "#REF!" : (rows ? "$A$2" : "$B$1");
    const std::string qualified_formula = deletion ? "Sheet1!#REF!" : (rows ? "Sheet1!$A$2" : "Sheet1!$B$1");
    const std::string unchanged_formula = "$A$1";
    ASSERT_EQ(wb.defined_names().size(), 7U);
    EXPECT_EQ(wb.defined_names()[0].formula, local_formula);
    EXPECT_EQ(wb.defined_names()[1].formula, unchanged_formula)
        << "an unqualified name owned by Sheet2 is outside a Sheet1 edit";
    EXPECT_EQ(wb.defined_names()[2].formula, qualified_formula)
        << "a qualified reference follows Sheet1 even when owned by Sheet2";
    EXPECT_EQ(wb.defined_names()[3].formula, qualified_formula)
        << "a global name uses the explicit qualified-only fallback";
    EXPECT_EQ(wb.defined_names()[4].formula, qualified_formula)
        << "an invalid owner uses the explicit qualified-only fallback";
    EXPECT_EQ(wb.defined_names()[5].formula, unchanged_formula)
        << "a global unqualified name has no sheet owner to edit";
    EXPECT_EQ(wb.defined_names()[6].formula, unchanged_formula)
        << "an invalid owner cannot make an unqualified name local";

    const std::uint32_t surviving_local_row = rows ? (deletion ? 0U : 1U) : 0U;
    const std::uint32_t surviving_local_col = rows ? 2U : (deletion ? 1U : 3U);
    const Cell* local_result = wb.sheet(0).cell_at(surviving_local_row, surviving_local_col);
    ASSERT_NE(local_result, nullptr);
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    if (deletion) {
      ASSERT_TRUE(local_result->cached_value.is_error());
      EXPECT_EQ(local_result->cached_value.as_error(), ErrorCode::Ref);
    } else {
      ASSERT_TRUE(local_result->cached_value.is_number());
      EXPECT_EQ(local_result->cached_value.as_number(), 7.0);
    }
    const Cell* other_local_result = wb.sheet(1).cell_at(0, 2);
    ASSERT_NE(other_local_result, nullptr);
    ASSERT_TRUE(other_local_result->cached_value.is_number());
    EXPECT_EQ(other_local_result->cached_value.as_number(), 11.0);
    const Cell* qualified_result = wb.sheet(1).cell_at(0, 3);
    ASSERT_NE(qualified_result, nullptr);
    if (deletion) {
      ASSERT_TRUE(qualified_result->cached_value.is_error());
      EXPECT_EQ(qualified_result->cached_value.as_error(), ErrorCode::Ref);
    } else {
      ASSERT_TRUE(qualified_result->cached_value.is_number());
      EXPECT_EQ(qualified_result->cached_value.as_number(), 7.0);
    }
  };

  for (const bool rows : {false, true}) {
    for (const bool deletion : {false, true}) {
      run_case(rows, deletion);
    }
  }
}

// ---------------------------------------------------------------------------
// Spill regions
// ---------------------------------------------------------------------------
//
// Spill is the one structure that is deliberately *not* remapped: the edit
// drops every region and the next recalc re-spills from the anchor formula.
// Remapping would have to decide what a spill that straddles a deleted band
// means, and the recalc already knows.

TEST(StructuralEditMatrix, RowEditDropsSpillAndRecalcRebuildsIt) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, kAnchorRow, kAnchorCol, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(kAnchorRow, kAnchorCol), nullptr);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, kEditOrigin, kEditCount)));
  const std::uint32_t moved = kAnchorRow + kEditCount;
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(kAnchorRow, kAnchorCol), nullptr)
      << "a stale region at the pre-edit anchor would hide real cells";

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const SpillRegion* region = wb.sheet(0).spill_region_at_anchor(moved, kAnchorCol);
  ASSERT_NE(region, nullptr) << "recalc did not re-spill at the shifted anchor";
  EXPECT_EQ(region->rows, 3U);
  EXPECT_EQ(region->cols, 1U);
}

// ---------------------------------------------------------------------------
// Compact range dependencies
// ---------------------------------------------------------------------------
//
// A rectangle too wide to be flattened into per-cell edges is remapped by
// rewriting the formula text and re-registering it. The rewrite is only half
// the contract: the re-registered rectangle has to watch the shifted
// coordinates, which nothing else in this file would notice.

TEST(StructuralEditMatrix, StructuralEditRemapsCompactBoundedRange) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, kAnchorRow, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 2, "=SUM(Sheet1!A1:A60000)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(1).cell_at(0, 2), nullptr);
  EXPECT_EQ(wb.sheet(1).cell_at(0, 2)->cached_value.as_number(), 1.0);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  EXPECT_EQ(wb.sheet(1).cell_at(0, 2)->formula_text, "=SUM(Sheet1!A3:A60002)");

  // A write at the rectangle's new first row must wake the aggregate; the
  // pre-edit rectangle would have covered it too, so the payload also has to
  // change to prove the shifted literal is still inside.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, 0, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(1).cell_at(0, 2)->cached_value.as_number(), 6.0);
}

// ---------------------------------------------------------------------------
// Sheet axis
// ---------------------------------------------------------------------------

TEST(StructuralEditMatrix, RenameSheetRewritesEverySheetNameQualifiedReference) {
  Workbook wb = MakeWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0, "Renamed")));

  EXPECT_EQ(wb.sheet(0).name(), "Renamed");
  EXPECT_EQ(wb.defined_names().at(0).formula, "Renamed!$D$6:$D$7");
}

TEST(StructuralEditMatrix, MoveSheetKeepsTablesAttachedToTheirOwnSheet) {
  Workbook wb = MakeWorkbook();
  wb.add_sheet("Second");
  ASSERT_EQ(wb.sheet_count(), 2U);

  // Move Sheet1 (index 0, the one carrying the table) to the end.
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0, 1)));
  ASSERT_EQ(wb.sheet(1).name(), "Sheet1");

  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.tables().at(0).sheet_index, 1U) << "the table stayed pinned to the old index, attaching it to Second";
}

TEST(StructuralEditMatrix, RemoveSheetDropsItsTables) {
  Workbook wb = MakeWorkbook();
  wb.add_sheet("Second");
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(0)));

  EXPECT_TRUE(wb.tables().empty()) << "a table left behind would be written against a sheet that no longer exists";
}

TEST(StructuralEditMatrix, RemovingATablesSheetSendsStructuredReferencesToRef) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  TableMetadata table;
  table.id = 1;
  table.name = "Tbl";
  table.display_name = "Tbl";
  table.ref = "A1:C3";
  table.sheet_index = 2;
  for (const char* name : {"Key", "Val", "Other"}) {
    TableColumn column;
    column.id = static_cast<std::uint32_t>(table.columns.size() + 1U);
    column.name = name;
    table.columns.push_back(column);
  }
  wb.mutable_tables().push_back(table);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SUM(Tbl[Val])")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "=ROWS(Tbl)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 0, "=SUM(Tbl[[Val]:[Other]])")));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=SUM(#REF!)");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 0)->formula_text, "=ROWS(Tbl)");
  EXPECT_EQ(wb.sheet(0).cell_at(2, 0)->formula_text, "=SUM(#REF!)");
}

TEST(CycleStructural, RowInsertKeepsFrozenState) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0);

    ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
    ExpectFrozenSpillCycle(wb, 0U, 1U, 0U, 40.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 1U, 0U, 40.0);
  }
}

TEST(CycleStructural, NameChangingRowEditKeepsOtherSheetsSpills) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    wb.add_sheet("Sheet2");
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("RowAnchor", "Sheet1!$A$1")));
    AddFrozenSpillCycleAt(wb, 1U, 0U, 0U, 70.0);

    ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
    ASSERT_EQ(wb.defined_names().size(), 1U);
    EXPECT_EQ(wb.defined_names()[0].formula, "Sheet1!$A$2");
    ExpectFrozenSpillCycle(wb, 1U, 0U, 0U, 70.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 1U, 0U, 0U, 70.0);
  }
}

TEST(CycleStructural, SheetMoveKeepsFrozenState) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    wb.add_sheet("Middle");
    wb.add_sheet("Tail");
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0);
    AddFrozenSpillCycleAt(wb, 1U, 4U, 3U, 60.0);

    // Sheet1, Middle, Tail becomes Middle, Tail, Sheet1.
    ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 2U)));
    ASSERT_EQ(wb.sheet(2U).name(), "Sheet1");
    ExpectFrozenSpillCycle(wb, 0U, 4U, 3U, 60.0);
    EXPECT_TRUE(CycleMarks(wb, 1U).empty());
    ExpectFrozenSpillCycle(wb, 2U, 0U, 0U, 40.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 4U, 3U, 60.0);
    EXPECT_TRUE(CycleMarks(wb, 1U).empty());
    ExpectFrozenSpillCycle(wb, 2U, 0U, 0U, 40.0);
  }
}

TEST(CycleStructural, SheetRemoveDropsItsState) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    wb.add_sheet("Second");
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0);
    AddFrozenSpillCycleAt(wb, 1U, 4U, 3U, 70.0);

    ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(0U)));
    ExpectFrozenSpillCycle(wb, 0U, 4U, 3U, 70.0);
    EXPECT_TRUE(CycleMarks(wb, 1U).empty());
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 4U, 3U, 70.0);
  }
}

TEST(CycleStructural, SheetRenameKeepsFrozenSpill) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    wb.add_sheet("Other");
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(40.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 1U, Value::number(0.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2,1)+Other!B1+C1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=A1*10")));
    Recalculate(wb, false);
    ASSERT_NE(wb.sheet(0U).spill_region_at_anchor(0U, 0U), nullptr);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 0U, 1U, "=Sheet1!A1+1")));
    Recalculate(wb, false);

    ExpectCrossSheetFrozenSpillCycle(wb);

    ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(1U, "Renamed")));
    const Cell* renamed_formula = wb.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(renamed_formula, nullptr);
    EXPECT_EQ(renamed_formula->formula_text, "=SEQUENCE(2,1)+Renamed!B1+C1");
    ExpectCrossSheetFrozenSpillCycle(wb);

    Recalculate(wb, parallel);
    ExpectCrossSheetFrozenSpillCycle(wb);
  }
}

TEST(CycleStructural, DefinedNameChangeKeepsFrozenSpill) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("CycleBase", "=40")));
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0, "CycleBase");

    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("CycleBase", "=50")));
    ASSERT_EQ(wb.defined_names().size(), 1U);
    EXPECT_EQ(wb.defined_names()[0].formula, "50");
    ExpectFrozenSpillCycle(wb, 0U, 0U, 0U, 40.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 0U, 0U, 40.0);
  }
}

TEST(CycleStructural, ColumnInsertKeepsFrozenState) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0);

    ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0U, 0U, 1U)));
    ExpectFrozenSpillCycle(wb, 0U, 0U, 1U, 40.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 0U, 1U, 40.0);
  }
}

TEST(CycleStructural, ColumnDeleteKeepsFrozenState) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    AddFrozenSpillCycleAt(wb, 0U, 0U, 1U, 40.0);

    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0U, 0U, 1U)));
    ExpectFrozenSpillCycle(wb, 0U, 0U, 0U, 40.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 0U, 0U, 40.0);
  }
}

TEST(CycleStructural, RowDeleteOfAMemberLeavesTheSurvivorsListed) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));
    Recalculate(wb, false);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 2U, "=A2*10")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 0U, Value::number(7.0))));
    Recalculate(wb, false);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A2+1")));
    Recalculate(wb, false);
    ASSERT_EQ(CycleMarks(wb, 0U), (std::vector<eval::CellNodeId>{{0U, 0U, 0U}, {0U, 1U, 0U}, {0U, 1U, 2U}}));
    ASSERT_EQ(wb.sheet(0U).resolve_cell_value(1U, 0U), Value::number(1.0));
    ASSERT_EQ(wb.sheet(0U).resolve_cell_value(1U, 2U), Value::number(10.0));

    // The surviving member and reader move up a row; the value moved up to A2 carries no state.
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 0U, 1U)));
    const Cell* survivor = wb.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(survivor, nullptr);
    EXPECT_EQ(survivor->formula_text, "=#REF!+1");
    EXPECT_EQ(CycleMarks(wb, 0U), (std::vector<eval::CellNodeId>{{0U, 0U, 0U}, {0U, 0U, 2U}}));
    EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 0U), Value::number(1.0));
    EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 2U), Value::number(10.0));
    EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 0U), Value::number(7.0));

    Recalculate(wb, parallel);
    EXPECT_TRUE(CycleMarks(wb, 0U).empty());
    EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 0U), Value::error(ErrorCode::Ref));
    EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 2U), Value::error(ErrorCode::Ref));
    EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 0U), Value::number(7.0));
  }
}

TEST(CycleStructural, RowDeleteOfAReaderKeepsTheCycle) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 3U, 4U, "=A1*100")));
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0);
    ASSERT_EQ(CycleMarks(wb, 0U),
              (std::vector<eval::CellNodeId>{{0U, 0U, 0U}, {0U, 0U, 1U}, {0U, 0U, 3U}, {0U, 3U, 4U}}));
    ASSERT_EQ(wb.sheet(0U).resolve_cell_value(3U, 4U), Value::number(4100.0));

    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 3U, 1U)));
    ExpectFrozenSpillCycle(wb, 0U, 0U, 0U, 40.0);
    Recalculate(wb, parallel);
    ExpectFrozenSpillCycle(wb, 0U, 0U, 0U, 40.0);
  }
}

TEST(CycleStructural, BandInsertMovesOnlyTheBandsState) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    AddFrozenSpillCycleAt(wb, 0U, 0U, 0U, 40.0);
    AddFrozenSpillCycleAt(wb, 0U, 0U, 6U, 70.0);
    const std::vector<eval::CellNodeId> marks{{0U, 0U, 6U}, {0U, 0U, 7U}, {0U, 0U, 9U},
                                              {0U, 1U, 0U}, {0U, 1U, 1U}, {0U, 1U, 3U}};

    // Insert Cells over A1:D1, shifting down: columns A:D move, G:J stay.
    ASSERT_TRUE(static_cast<bool>(wb.insert_cells(0U, MergeRange{0U, 0U, 0U, 3U}, CellShift::kDown)));
    EXPECT_EQ(CycleMarks(wb, 0U), marks);
    ExpectFrozenSpillValues(wb, 0U, 1U, 0U, 40.0);
    ExpectFrozenSpillValues(wb, 0U, 0U, 6U, 70.0);
    Recalculate(wb, parallel);
    EXPECT_EQ(CycleMarks(wb, 0U), marks);
    ExpectFrozenSpillValues(wb, 0U, 1U, 0U, 40.0);
    ExpectFrozenSpillValues(wb, 0U, 0U, 6U, 70.0);
  }
}

TEST(CycleStructural, BlockedSpillMemberKeepsItsFootprint) {
  for (const bool remove : {false, true}) {
    for (const bool parallel : {false, true}) {
      SCOPED_TRACE(remove ? "remove" : "move");
      SCOPED_TRACE(parallel ? "parallel" : "serial");
      Workbook wb = Workbook::create();
      wb.add_sheet("Middle");
      wb.add_sheet("Tail");
      const std::uint32_t sheet = remove ? 1U : 0U;
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(sheet, 0U, 1U, Value::number(0.0))));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(sheet, 1U, 0U, Value::number(5.0))));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, 0U, 0U, "=SEQUENCE(2,1)+B1")));
      Recalculate(wb, false);
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, 0U, 1U, "=A1+1")));
      Recalculate(wb, false);
      ASSERT_EQ(wb.sheet(sheet).resolve_cell_value(0U, 0U), Value::error(ErrorCode::Spill));
      ASSERT_TRUE(wb.sheet(sheet).blocked_spill_footprint_at(0U, 0U).has_value());

      // Sheet1 moves last, or its removal makes Middle the first sheet.
      ASSERT_TRUE(static_cast<bool>(remove ? wb.remove_sheet(0U) : wb.move_sheet(0U, 2U)));
      const std::uint32_t moved = remove ? 0U : 2U;
      const auto expect_state = [&] {
        const auto id = static_cast<std::uint16_t>(moved);
        EXPECT_EQ(CycleMarks(wb, moved), (std::vector<eval::CellNodeId>{{id, 0U, 0U}, {id, 0U, 1U}}));
        EXPECT_EQ(wb.sheet(moved).resolve_cell_value(0U, 0U), Value::error(ErrorCode::Spill));
        const std::optional<BlockedSpillFootprint> footprint = wb.sheet(moved).blocked_spill_footprint_at(0U, 0U);
        ASSERT_TRUE(footprint.has_value());
        EXPECT_EQ(footprint->rows, 2U);
        EXPECT_EQ(footprint->cols, 1U);
      };
      expect_state();
      Recalculate(wb, parallel);
      expect_state();
    }
  }
}

TEST(CycleStructural, IterationOnCarriesOnlyTheMarks) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    wb.add_sheet("Middle");
    wb.add_sheet("Tail");
    IterativeOptions options;
    options.enabled = true;
    options.max_iterations = 1U;
    options.max_change = 1e-12;
    wb.set_iterative_options(options);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1*0.5+1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1*0.5+1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SEQUENCE(2)+A1")));
    Recalculate(wb, false);
    Recalculate(wb, false);
    const std::vector<eval::CellNodeId> marks_before{{0U, 0U, 0U}, {0U, 0U, 1U}, {0U, 0U, 3U}};
    ASSERT_EQ(CycleMarks(wb, 0U), marks_before);
    ASSERT_NE(wb.sheet(0U).spill_region_at_anchor(0U, 3U), nullptr);
    const Value b1 = wb.sheet(0U).resolve_cell_value(0U, 1U);
    ASSERT_TRUE(b1.is_number()) << b1.debug_to_string();

    // With iteration on the edit clears the spill, and recalculation settles before its explicit sweep.
    ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 2U)));
    const std::vector<eval::CellNodeId> marks{{2U, 0U, 0U}, {2U, 0U, 1U}, {2U, 0U, 3U}};
    EXPECT_EQ(CycleMarks(wb, 2U), marks);
    EXPECT_EQ(wb.sheet(2U).spill_region_at_anchor(0U, 3U), nullptr);
    EXPECT_TRUE(wb.sheet(2U).resolve_cell_value(1U, 3U).is_blank());

    Recalculate(wb, parallel);
    const double settled_a1 = b1.as_number() * 0.5 + 1.0;
    const double settled_b1 = settled_a1 * 0.5 + 1.0;
    const double a1 = settled_b1 * 0.5 + 1.0;
    EXPECT_EQ(CycleMarks(wb, 2U), marks);
    EXPECT_EQ(wb.sheet(2U).resolve_cell_value(0U, 0U), Value::number(a1));
    EXPECT_EQ(wb.sheet(2U).resolve_cell_value(0U, 1U), Value::number(a1 * 0.5 + 1.0));
    EXPECT_EQ(wb.sheet(2U).resolve_cell_value(0U, 3U), Value::number(a1 + 1.0));
    EXPECT_EQ(wb.sheet(2U).resolve_cell_value(1U, 3U), Value::number(a1 + 2.0));
  }
}

}  // namespace
}  // namespace formulon
