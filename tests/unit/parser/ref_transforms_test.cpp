//
// Unit tests for `SheetRenameTransform` and the `local_sheet_needs_quoting_a1`
// helper. The walker integration is exercised in `ast_shift_test.cpp`;
// these tests focus on the per-Reference contract.

#include "parser/ref_transforms.h"

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "parser/ast_shift.h"
#include "parser/reference.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/a1_ref.h"

namespace formulon {
namespace parser {
namespace {

TEST(LocalSheetNeedsQuotingA1, EmptyRequiresQuotes) {
  EXPECT_TRUE(local_sheet_needs_quoting_a1(""));
}

TEST(LocalSheetNeedsQuotingA1, SimpleAsciiNoQuotes) {
  EXPECT_FALSE(local_sheet_needs_quoting_a1("Sheet1"));
}

TEST(LocalSheetNeedsQuotingA1, NumericAndCellReferenceNamesRequireQuotes) {
  EXPECT_TRUE(local_sheet_needs_quoting_a1("2026"));
  EXPECT_TRUE(local_sheet_needs_quoting_a1("S2"));
  EXPECT_FALSE(local_sheet_needs_quoting_a1("S0"));
}

TEST(LocalSheetNeedsQuotingA1, DigitLeadingNamesRequireQuotes) {
  // Excel accepts `2024!A1` on entry but always displays such a name quoted.
  EXPECT_TRUE(local_sheet_needs_quoting_a1("3S1"));
  EXPECT_TRUE(local_sheet_needs_quoting_a1("1abc"));
  EXPECT_TRUE(local_sheet_needs_quoting_a1("0"));
}

TEST(LocalSheetNeedsQuotingA1, UnderscoreAndDotAllowed) {
  EXPECT_FALSE(local_sheet_needs_quoting_a1("My_Sheet.1"));
}

TEST(LocalSheetNeedsQuotingA1, SpaceTriggersQuoting) {
  EXPECT_TRUE(local_sheet_needs_quoting_a1("Sheet 1"));
}

TEST(LocalSheetNeedsQuotingA1, HyphenTriggersQuoting) {
  EXPECT_TRUE(local_sheet_needs_quoting_a1("Sheet-1"));
}

TEST(LocalSheetNeedsQuotingA1, NonAsciiLettersStayBare) {
  // Excel displays a katakana sheet name bare; only U+3000 / U+FEFF among
  // non-ASCII characters force quoting.
  EXPECT_FALSE(local_sheet_needs_quoting_a1("\xe3\x82\xb7\xe3\x83\xbc\xe3\x83\x88"));  // "シート"
  EXPECT_TRUE(local_sheet_needs_quoting_a1("\xe3\x82\xb7\xe3\x80\x80"));               // "シ　"
}

// ---------------------------------------------------------------------------
// SheetRenameTransform
// ---------------------------------------------------------------------------

TEST(SheetRenameTransform, MatchesAndRenames) {
  SheetRenameTransform t("Sheet1", "Renamed");
  Reference r;
  r.sheet = "Sheet1";
  r.col = 0;
  r.row = 0;
  std::optional<Reference> out = t.apply(r);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->sheet, "Renamed");
  EXPECT_FALSE(out->sheet_quoted);
  EXPECT_EQ(out->col, 0u);
  EXPECT_EQ(out->row, 0u);
}

TEST(SheetRenameTransform, CaseInsensitiveMatch) {
  SheetRenameTransform t("Sheet1", "Renamed");
  Reference r;
  r.sheet = "SHEET1";
  r.col = 1;
  r.row = 1;
  std::optional<Reference> out = t.apply(r);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->sheet, "Renamed");
}

TEST(SheetRenameTransform, NonMatchingSheetIsPassThrough) {
  SheetRenameTransform t("Sheet1", "Renamed");
  Reference r;
  r.sheet = "Sheet2";
  r.col = 0;
  r.row = 0;
  std::optional<Reference> out = t.apply(r);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->sheet, "Sheet2");
  EXPECT_EQ(out->sheet_quoted, false);
}

TEST(SheetRenameTransform, EmptySheetIsPassThrough) {
  SheetRenameTransform t("Sheet1", "Renamed");
  Reference r;
  r.col = 0;
  r.row = 0;
  std::optional<Reference> out = t.apply(r);
  ASSERT_TRUE(out.has_value());
  EXPECT_TRUE(out->sheet.empty());
}

TEST(SheetRenameTransform, RenameToQuoted) {
  SheetRenameTransform t("Sheet1", "New Sheet");
  Reference r;
  r.sheet = "Sheet1";
  r.col = 0;
  r.row = 0;
  std::optional<Reference> out = t.apply(r);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->sheet, "New Sheet");
  EXPECT_TRUE(out->sheet_quoted);
}

TEST(SheetRenameTransform, RenameFromQuotedToBareDropsQuoting) {
  SheetRenameTransform t("My Sheet", "Bare");
  Reference r;
  r.sheet = "My Sheet";
  r.sheet_quoted = true;
  r.col = 0;
  r.row = 0;
  std::optional<Reference> out = t.apply(r);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->sheet, "Bare");
  EXPECT_FALSE(out->sheet_quoted);
}

TEST(SheetRenameTransform, RemapSheetHelper) {
  SheetRenameTransform t("Sheet1", "Renamed");
  EXPECT_FALSE(t.remap_sheet("").has_value());
  EXPECT_FALSE(t.remap_sheet("Other").has_value());
  std::optional<std::string_view> match = t.remap_sheet("Sheet1");
  ASSERT_TRUE(match.has_value());
  EXPECT_EQ(*match, "Renamed");
}

namespace {
Reference MakeRef(std::string_view sheet, std::uint32_t row, std::uint32_t col, bool col_abs = false,
                  bool row_abs = false) {
  Reference r;
  r.sheet = sheet;
  r.row = row;
  r.col = col;
  r.col_abs = col_abs;
  r.row_abs = row_abs;
  return r;
}
}  // namespace

TEST(RowColShiftTransform, RowInsertShiftsForward) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, /*index=*/4, /*count=*/2);
  // Row 0 (A1) is below the insert; unchanged.
  std::optional<Reference> below = t.apply(MakeRef("Sheet1", 0, 0));
  ASSERT_TRUE(below.has_value());
  EXPECT_EQ(below->row, 0U);
  // Row 4 (the insert origin) shifts forward by 2.
  std::optional<Reference> at = t.apply(MakeRef("Sheet1", 4, 0));
  ASSERT_TRUE(at.has_value());
  EXPECT_EQ(at->row, 6U);
  // Row 10 also shifts forward.
  std::optional<Reference> past = t.apply(MakeRef("Sheet1", 10, 0));
  ASSERT_TRUE(past.has_value());
  EXPECT_EQ(past->row, 12U);
}

TEST(RowColShiftTransform, RowInsertOverflowCollapsesToRef) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kInsert,
                         /*index=*/0, /*count=*/Sheet::kMaxRows - 1U);
  std::optional<Reference> overflowed = t.apply(MakeRef("Sheet1", 1, 0));
  EXPECT_FALSE(overflowed.has_value());
}

TEST(RowColShiftTransform, RowInsertStopsARangeAtTheLastRow) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, /*index=*/2, /*count=*/3);
  const Reference top = MakeRef("Sheet1", 4, 0);
  const Reference bottom = MakeRef("Sheet1", Sheet::kMaxRows - 1U, 1);
  const auto down = t.apply_range(top, bottom);
  ASSERT_TRUE(down.has_value());
  EXPECT_EQ(down->first.row, 7U);
  EXPECT_EQ(down->second.row, Sheet::kMaxRows - 1U);
  const auto reversed = t.apply_range(bottom, top);
  ASSERT_TRUE(reversed.has_value());
  EXPECT_EQ(reversed->first.row, Sheet::kMaxRows - 1U);
  EXPECT_EQ(reversed->second.row, 7U);
  EXPECT_FALSE(t.apply_range(bottom, bottom).has_value());
}

TEST(RowColShiftTransform, RowDeleteCollapsesInsideInterval) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/4, /*count=*/3);
  // Row 5 inside [4,7) collapses.
  EXPECT_FALSE(t.apply(MakeRef("Sheet1", 5, 0)).has_value());
  // Row 7 (just past the deletion) shifts to 4.
  std::optional<Reference> trailing = t.apply(MakeRef("Sheet1", 7, 0));
  ASSERT_TRUE(trailing.has_value());
  EXPECT_EQ(trailing->row, 4U);
  // Row 2 (before the deletion) is unchanged.
  std::optional<Reference> before = t.apply(MakeRef("Sheet1", 2, 0));
  ASSERT_TRUE(before.has_value());
  EXPECT_EQ(before->row, 2U);
}

TEST(RowColShiftTransform, RowDeleteShrinksRangeAtFirstEndpoint) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/0, /*count=*/1);
  const std::optional<std::pair<Reference, Reference>> out =
      t.apply_range(MakeRef("Sheet1", 0, 0), MakeRef("Sheet1", 2, 0));
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->first.row, 0U);
  EXPECT_EQ(out->second.row, 1U);
}

TEST(RowColShiftTransform, RowDeleteShrinksRangeAtLastEndpoint) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/2, /*count=*/1);
  const std::optional<std::pair<Reference, Reference>> out =
      t.apply_range(MakeRef("Sheet1", 0, 0), MakeRef("Sheet1", 2, 0));
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->first.row, 0U);
  EXPECT_EQ(out->second.row, 1U);
}

TEST(RowColShiftTransform, RowDeleteShrinksRangeThroughMiddle) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/1, /*count=*/2);
  const std::optional<std::pair<Reference, Reference>> out =
      t.apply_range(MakeRef("Sheet1", 0, 0), MakeRef("Sheet1", 4, 0));
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->first.row, 0U);
  EXPECT_EQ(out->second.row, 2U);
}

TEST(RowColShiftTransform, RowDeleteCollapsesSingletonRange) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/2, /*count=*/1);
  EXPECT_FALSE(t.apply_range(MakeRef("Sheet1", 2, 0), MakeRef("Sheet1", 2, 0)).has_value());
}

TEST(RowColShiftTransform, RowDeletePreservesReverseRangeOrientation) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/1, /*count=*/1);
  const std::optional<std::pair<Reference, Reference>> out =
      t.apply_range(MakeRef("Sheet1", 3, 0), MakeRef("Sheet1", 0, 0));
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->first.row, 2U);
  EXPECT_EQ(out->second.row, 0U);
}

TEST(RowColShiftTransform, ColDeleteShrinksRangeAtBothEndpoints) {
  RowColShiftTransform t("Sheet1", RowColAxis::kCol, RowColEdit::kDelete, /*index=*/1, /*count=*/1);
  const std::optional<std::pair<Reference, Reference>> out =
      t.apply_range(MakeRef("Sheet1", 0, 0), MakeRef("Sheet1", 0, 3));
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->first.col, 0U);
  EXPECT_EQ(out->second.col, 2U);
}

TEST(RowColShiftTransform, ColDeleteCollapsesSingletonRange) {
  RowColShiftTransform t("Sheet1", RowColAxis::kCol, RowColEdit::kDelete, /*index=*/2, /*count=*/1);
  EXPECT_FALSE(t.apply_range(MakeRef("Sheet1", 0, 2), MakeRef("Sheet1", 0, 2)).has_value());
}

TEST(RowColShiftTransform, WholeRowAndColumnRangesUseTheirRelevantAxis) {
  RowColShiftTransform row_delete("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/1, /*count=*/1);
  Reference row_first = MakeRef("Sheet1", 0, 0);
  Reference row_last = MakeRef("Sheet1", 3, 0);
  row_first.is_full_row = true;
  row_last.is_full_row = true;
  const std::optional<std::pair<Reference, Reference>> rows = row_delete.apply_range(row_first, row_last);
  ASSERT_TRUE(rows.has_value());
  EXPECT_EQ(rows->first.row, 0U);
  EXPECT_EQ(rows->second.row, 2U);

  RowColShiftTransform col_delete("Sheet1", RowColAxis::kCol, RowColEdit::kDelete, /*index=*/1, /*count=*/1);
  Reference col_first = MakeRef("Sheet1", 0, 0);
  Reference col_last = MakeRef("Sheet1", 0, 3);
  col_first.is_full_col = true;
  col_last.is_full_col = true;
  const std::optional<std::pair<Reference, Reference>> cols = col_delete.apply_range(col_first, col_last);
  ASSERT_TRUE(cols.has_value());
  EXPECT_EQ(cols->first.col, 0U);
  EXPECT_EQ(cols->second.col, 2U);
}

TEST(RowColShiftTransform, OutOfScopeOrCrossSheetRangeUsesEndpointPolicy) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/1, /*count=*/1);
  const std::optional<std::pair<Reference, Reference>> out_of_scope =
      t.apply_range(MakeRef("Other", 1, 0), MakeRef("Other", 3, 0));
  ASSERT_TRUE(out_of_scope.has_value());
  EXPECT_EQ(out_of_scope->first.row, 1U);
  EXPECT_EQ(out_of_scope->second.row, 3U);

  const std::optional<std::pair<Reference, Reference>> cross_sheet =
      t.apply_range(MakeRef("Sheet1", 1, 0), MakeRef("Other", 3, 0));
  EXPECT_FALSE(cross_sheet.has_value()) << "an in-scope deleted endpoint still poisons a cross-sheet range";
}

TEST(RowColShiftTransform, RangeDeletePreservesAbsoluteFlags) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, /*index=*/0, /*count=*/1);
  const std::optional<std::pair<Reference, Reference>> out =
      t.apply_range(MakeRef("Sheet1", 0, 0, true, true), MakeRef("Sheet1", 2, 0, true, true));
  ASSERT_TRUE(out.has_value());
  EXPECT_TRUE(out->first.col_abs);
  EXPECT_TRUE(out->first.row_abs);
  EXPECT_TRUE(out->second.col_abs);
  EXPECT_TRUE(out->second.row_abs);
}

TEST(RowColShiftTransform, ColInsertSkipsFullRowReferences) {
  RowColShiftTransform t("Sheet1", RowColAxis::kCol, RowColEdit::kInsert, /*index=*/2, /*count=*/3);
  Reference full_row = MakeRef("Sheet1", 5, 0);
  full_row.is_full_row = true;
  std::optional<Reference> result = t.apply(full_row);
  ASSERT_TRUE(result.has_value());
  // Full-row references ignore the column-axis edit entirely.
  EXPECT_EQ(result->col, 0U);
}

TEST(RowColShiftTransform, RowEditPreservesAbsoluteFlags) {
  // Excel shifts absolute references on insert / delete just like
  // relative ones — the dollar marker only matters during fill / paste,
  // not during structural edits. The transform mirrors that.
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, /*index=*/0, /*count=*/2);
  Reference abs = MakeRef("Sheet1", 5, 1, /*col_abs=*/true, /*row_abs=*/true);
  std::optional<Reference> shifted = t.apply(abs);
  ASSERT_TRUE(shifted.has_value());
  EXPECT_EQ(shifted->row, 7U);
  EXPECT_TRUE(shifted->row_abs);
  EXPECT_TRUE(shifted->col_abs);
}

TEST(RowColShiftTransform, OutOfScopeSheetIsUntouched) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, /*index=*/4, /*count=*/2);
  std::optional<Reference> other = t.apply(MakeRef("Other", 5, 0));
  ASSERT_TRUE(other.has_value());
  EXPECT_EQ(other->row, 5U);
}

TEST(RowColShiftTransform, LocalMeansTargetGatesUnqualifiedRefs) {
  // Default: local refs (sheet="") are out of scope unless the caller
  // sets `local_means_target=true`. The flag exists because the per-
  // Reference walker cannot know which sheet owns the formula it is
  // walking; the caller toggles the flag per sheet.
  RowColShiftTransform t_off("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, /*index=*/0, /*count=*/3);
  std::optional<Reference> off = t_off.apply(MakeRef("", 5, 0));
  ASSERT_TRUE(off.has_value());
  EXPECT_EQ(off->row, 5U);

  RowColShiftTransform t_on("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, /*index=*/0, /*count=*/3,
                            /*local_means_target=*/true);
  std::optional<Reference> on = t_on.apply(MakeRef("", 5, 0));
  ASSERT_TRUE(on.has_value());
  EXPECT_EQ(on->row, 8U);
}

// ---------------------------------------------------------------------------
// SheetRemovalTransform
// ---------------------------------------------------------------------------

TEST(SheetRemovalTransform, RemovesOnlyTheQualifiedTarget) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  SheetRemovalTransform t(order, /*removed_index=*/1);

  EXPECT_FALSE(t.apply(MakeRef("Beta", 0, 0)).has_value());
  EXPECT_FALSE(t.apply(MakeRef("bEtA", 0, 0)).has_value());
  EXPECT_TRUE(t.apply(MakeRef("Alpha", 0, 0)).has_value());
  EXPECT_TRUE(t.apply(MakeRef("", 0, 0)).has_value());
}

TEST(SheetRemovalTransform, RebindsOnlyListedNamesOnTheRemovedSheet) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  const SheetRemovalTransform t(order, /*removed_index=*/1, {"LN"});

  EXPECT_TRUE(t.rebinds_name_to_book("Beta", "LN"));
  EXPECT_TRUE(t.rebinds_name_to_book("bEtA", "ln"));
  EXPECT_FALSE(t.rebinds_name_to_book("Beta", "Lonely"));
  EXPECT_FALSE(t.rebinds_name_to_book("Alpha", "LN"));
  EXPECT_FALSE(SheetRemovalTransform(order, 1).rebinds_name_to_book("Beta", "LN"));
}

TEST(SheetRemovalTransform, MiddleSpanKeepsEndpoints) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  SheetRemovalTransform t(order, /*removed_index=*/1);
  const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Alpha", "Gamma");
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->begin, "Alpha");
  EXPECT_EQ(out->end, "Gamma");
}

TEST(SheetRemovalTransform, EndpointSpanMovesInward) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  {
    SheetRemovalTransform t(order, /*removed_index=*/0);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Alpha", "Gamma");
    ASSERT_TRUE(out.has_value());
    EXPECT_EQ(out->begin, "Beta");
    EXPECT_EQ(out->end, "Gamma");
  }
  {
    SheetRemovalTransform t(order, /*removed_index=*/2);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Alpha", "Gamma");
    ASSERT_TRUE(out.has_value());
    EXPECT_EQ(out->begin, "Alpha");
    EXPECT_EQ(out->end, "Beta");
  }
}

TEST(SheetRemovalTransform, ReverseSpanMovesInwardInReverseDirection) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  {
    SheetRemovalTransform t(order, /*removed_index=*/2);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Gamma", "Alpha");
    ASSERT_TRUE(out.has_value());
    EXPECT_EQ(out->begin, "Beta");
    EXPECT_EQ(out->end, "Alpha");
  }
  {
    SheetRemovalTransform t(order, /*removed_index=*/0);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Gamma", "Alpha");
    ASSERT_TRUE(out.has_value());
    EXPECT_EQ(out->begin, "Gamma");
    EXPECT_EQ(out->end, "Beta");
  }
}

TEST(SheetRemovalTransform, DegenerateAndUnresolvedSpansCollapse) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  SheetRemovalTransform remove_beta(order, /*removed_index=*/1);
  EXPECT_FALSE(remove_beta.apply_ref3d_span("Beta", "Beta").has_value());
  const std::optional<RefTransform::Ref3DSheetSpan> unaffected = remove_beta.apply_ref3d_span("Missing", "Gamma");
  ASSERT_TRUE(unaffected.has_value());
  EXPECT_EQ(unaffected->begin, "Missing");
  EXPECT_EQ(unaffected->end, "Gamma");
  EXPECT_FALSE(remove_beta.apply_ref3d_span("Beta", "Missing").has_value());
}

// A span that moves inward onto its other endpoint names one sheet, and is
// spelled as that sheet's single reference.
TEST(SheetRemovalTransform, SpanShrunkToOneSheetCollapses) {
  const std::vector<std::string_view> order = {"Alpha", "Beta", "Gamma"};
  {
    SheetRemovalTransform t(order, /*removed_index=*/2);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Beta", "Gamma");
    ASSERT_TRUE(out.has_value());
    EXPECT_EQ(out->begin, "Beta");
    EXPECT_TRUE(out->collapse);
  }
  {
    SheetRemovalTransform t(order, /*removed_index=*/1);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Beta", "Gamma");
    ASSERT_TRUE(out.has_value());
    EXPECT_EQ(out->begin, "Gamma");
    EXPECT_TRUE(out->collapse);
  }
  {
    SheetRemovalTransform t(order, /*removed_index=*/2);
    const std::optional<RefTransform::Ref3DSheetSpan> out = t.apply_ref3d_span("Alpha", "Gamma");
    ASSERT_TRUE(out.has_value());
    EXPECT_FALSE(out->collapse);
  }
}

namespace {

struct MovedSpan {
  std::string begin;
  std::string end;
  bool collapse;
};

// S1..S6 in tab order; moves the sheet at `from` to `to` and maps the span.
std::optional<MovedSpan> MoveSpan(std::uint32_t from, std::uint32_t to, std::string_view begin, std::string_view end) {
  const std::vector<std::string_view> order = {"S1", "S2", "S3", "S4", "S5", "S6"};
  const SheetMoveTransform transform(order, from, to);
  const std::optional<RefTransform::Ref3DSheetSpan> out = transform.apply_ref3d_span(begin, end);
  if (!out.has_value()) {
    return std::nullopt;
  }
  return MovedSpan{std::string(out->begin), std::string(out->end), out->collapse};
}

void ExpectSpan(const std::optional<MovedSpan>& out, std::string_view begin, std::string_view end, bool collapse) {
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->begin, begin);
  EXPECT_EQ(out->end, end);
  EXPECT_EQ(out->collapse, collapse);
}

}  // namespace

TEST(RefTransforms, SheetMoveMiddleSheetInsideSpanKeepsText) {
  ExpectSpan(MoveSpan(2, 4, "S2", "S4"), "S2", "S4", false);
  ExpectSpan(MoveSpan(2, 1, "S2", "S4"), "S2", "S4", false);
}

TEST(RefTransforms, SheetMoveSheetOutsideSpanKeepsText) {
  ExpectSpan(MoveSpan(0, 5, "S2", "S4"), "S2", "S4", false);
  ExpectSpan(MoveSpan(5, 0, "S2", "S4"), "S2", "S4", false);
  ExpectSpan(MoveSpan(0, 2, "S2", "S4"), "S2", "S4", false);
}

TEST(RefTransforms, SheetMoveFirstEndpointPastLastTakesTheFollowingSheet) {
  ExpectSpan(MoveSpan(1, 3, "S2", "S4"), "S3", "S4", false);
  ExpectSpan(MoveSpan(1, 5, "S2", "S4"), "S3", "S4", false);
}

TEST(RefTransforms, SheetMoveLastEndpointBeforeFirstTakesThePrecedingSheet) {
  ExpectSpan(MoveSpan(3, 1, "S2", "S4"), "S2", "S3", false);
  ExpectSpan(MoveSpan(3, 0, "S2", "S4"), "S2", "S3", false);
}

TEST(RefTransforms, SheetMoveFirstEndpointWithinSpanKeepsText) {
  ExpectSpan(MoveSpan(1, 2, "S2", "S4"), "S2", "S4", false);
  ExpectSpan(MoveSpan(1, 0, "S2", "S4"), "S2", "S4", false);
}

TEST(RefTransforms, SheetMoveLastEndpointWithinSpanKeepsText) {
  ExpectSpan(MoveSpan(3, 2, "S2", "S4"), "S2", "S4", false);
  ExpectSpan(MoveSpan(3, 5, "S2", "S4"), "S2", "S4", false);
}

TEST(RefTransforms, SheetMoveEndpointsBecomingEqualCollapses) {
  ExpectSpan(MoveSpan(1, 2, "S2", "S3"), "S3", "S3", true);
  ExpectSpan(MoveSpan(2, 1, "S2", "S3"), "S2", "S2", true);
}

TEST(RefTransforms, SheetMoveOfTheOnlySheetOfASameEndpointSpanCollapses) {
  const std::optional<MovedSpan> out = MoveSpan(2, 4, "S3", "S3");
  ASSERT_TRUE(out.has_value());
  EXPECT_TRUE(out->collapse);
  EXPECT_EQ(out->begin, "S3");
  ExpectSpan(MoveSpan(0, 4, "S3", "S3"), "S3", "S3", false);
}

TEST(RefTransforms, SheetMoveReversedSpanIsReadInTabOrder) {
  ExpectSpan(MoveSpan(1, 3, "S4", "S2"), "S3", "S4", false);
  ExpectSpan(MoveSpan(3, 1, "S4", "S2"), "S2", "S3", false);
  ExpectSpan(MoveSpan(2, 4, "S4", "S2"), "S4", "S2", false);
}

TEST(RefTransforms, SheetMoveUnknownEndpointLeavesTheSpan) {
  ExpectSpan(MoveSpan(1, 3, "S2", "Nope"), "S2", "Nope", false);
  ExpectSpan(MoveSpan(1, 3, "Nope", "S4"), "Nope", "S4", false);
}

TEST(RefTransforms, SheetMoveResolvesEndpointsByTheSheetNameComparison) {
  ExpectSpan(MoveSpan(1, 3, "s2", "s4"), "S3", "S4", false);
}

TEST(RefTransforms, SheetMoveLeavesOrdinaryReferencesAlone) {
  const std::vector<std::string_view> order = {"S1", "S2", "S3"};
  const SheetMoveTransform transform(order, 0, 2);
  Reference ref;
  ref.sheet = "S1";
  const std::optional<Reference> out = transform.apply(ref);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->sheet, "S1");
}

TEST(SheetRemovalTransform, CollapseFormOfEachStructuralTransform) {
  const std::vector<std::string_view> order = {"Alpha", "Beta"};
  EXPECT_EQ(RowColShiftTransform("Alpha", RowColAxis::kRow, RowColEdit::kDelete, 0, 1).collapse_form(),
            RefCollapse::kKeepSheet);
  EXPECT_EQ(SheetRemovalTransform(order, 1).collapse_form(), RefCollapse::kKeepAddress);
  EXPECT_EQ(SheetCopyTransform("Alpha", "Alpha (2)", {}).collapse_form(), RefCollapse::kKeepAddress);
  EXPECT_EQ(SheetRenameTransform("Alpha", "Beta").collapse_form(), RefCollapse::kBare);
  EXPECT_EQ(IdentityTransform().collapse_form(), RefCollapse::kBare);
}

namespace {

// The Insert / Delete Cells edits on B3:C4: rows 3:4 (0-based 2..3) along the
// row axis with band columns B:C, or columns B:C along the column axis with
// band rows 3:4.
constexpr std::uint32_t kEdgeRow = 2U;
constexpr std::uint32_t kEdgeCol = 1U;
constexpr std::uint32_t kSpan = 2U;
constexpr Band kColumnsBC{1U, 2U};
constexpr Band kRows34{2U, 3U};

RowColShiftTransform Down() {
  return RowColShiftTransform("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, kEdgeRow, kSpan, kColumnsBC);
}
RowColShiftTransform Up() {
  return RowColShiftTransform("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, kEdgeRow, kSpan, kColumnsBC);
}
RowColShiftTransform Right() {
  return RowColShiftTransform("Sheet1", RowColAxis::kCol, RowColEdit::kInsert, kEdgeCol, kSpan, kRows34);
}
RowColShiftTransform Left() {
  return RowColShiftTransform("Sheet1", RowColAxis::kCol, RowColEdit::kDelete, kEdgeCol, kSpan, kRows34);
}

Reference Cell(std::string_view a1) {
  Reference r;
  r.sheet = "Sheet1";
  EXPECT_TRUE(a1::parse_a1_ref(a1, &r.row, &r.col)) << a1;
  return r;
}

// "#REF!" for a collapsed reference, else the A1 text.
std::string Text(const std::optional<Reference>& ref) {
  return ref.has_value() ? a1::encode_a1(ref->row, ref->col) : std::string("#REF!");
}

// Applies `t` to the range `first:last` and spells the result as A1 text.
std::string Range(const RowColShiftTransform& t, std::string_view first, std::string_view last) {
  const std::optional<std::pair<Reference, Reference>> out = t.apply_range(Cell(first), Cell(last));
  if (!out.has_value()) {
    return "#REF!";
  }
  return a1::encode_a1(out->first.row, out->first.col) + ":" + a1::encode_a1(out->second.row, out->second.col);
}

}  // namespace

TEST(RowColShiftTransformBand, ACellInsideTheBandFollowsTheEdit) {
  EXPECT_EQ(Text(Down().apply(Cell("B6"))), "B8");
  EXPECT_EQ(Text(Up().apply(Cell("B6"))), "B4");
  EXPECT_EQ(Text(Right().apply(Cell("D3"))), "F3");
  EXPECT_EQ(Text(Left().apply(Cell("D3"))), "B3");
}

TEST(RowColShiftTransformBand, ACellOutsideTheBandIsUntouched) {
  EXPECT_EQ(Text(Down().apply(Cell("D3"))), "D3");
  EXPECT_EQ(Text(Up().apply(Cell("D3"))), "D3");
  EXPECT_EQ(Text(Down().apply(Cell("A6"))), "A6");
  EXPECT_EQ(Text(Right().apply(Cell("B6"))), "B6");
  EXPECT_EQ(Text(Left().apply(Cell("B6"))), "B6");
  EXPECT_EQ(Text(Left().apply(Cell("D5"))), "D5");
}

TEST(RowColShiftTransformBand, ADeletedCellInsideTheBandIsARefError) {
  EXPECT_EQ(Text(Up().apply(Cell("B3"))), "#REF!");
  EXPECT_EQ(Text(Up().apply(Cell("C4"))), "#REF!");
  EXPECT_EQ(Text(Left().apply(Cell("B3"))), "#REF!");
  EXPECT_EQ(Text(Left().apply(Cell("C4"))), "#REF!");
  EXPECT_EQ(Text(Down().apply(Cell("B3"))), "B5");
  EXPECT_EQ(Text(Right().apply(Cell("C4"))), "E4");
}

TEST(RowColShiftTransformBand, ARangeInsideTheBandMovesGrowsOrShrinks) {
  EXPECT_EQ(Range(Down(), "B6", "C6"), "B8:C8");
  EXPECT_EQ(Range(Up(), "B6", "C6"), "B4:C4");
  EXPECT_EQ(Range(Down(), "B2", "C5"), "B2:C7");
  EXPECT_EQ(Range(Up(), "B2", "C5"), "B2:C3");
  EXPECT_EQ(Range(Down(), "B3", "B10"), "B5:B12");
  EXPECT_EQ(Range(Up(), "B3", "B10"), "B3:B8");
  EXPECT_EQ(Range(Down(), "B1", "C10"), "B1:C12");
  EXPECT_EQ(Range(Up(), "B1", "C10"), "B1:C8");
  EXPECT_EQ(Range(Right(), "D3", "E4"), "F3:G4");
  EXPECT_EQ(Range(Left(), "D3", "E4"), "B3:C4");
  EXPECT_EQ(Range(Right(), "A3", "D3"), "A3:F3");
  EXPECT_EQ(Range(Left(), "A3", "D3"), "A3:B3");
  EXPECT_EQ(Range(Down(), "B3", "C4"), "B5:C6");
  EXPECT_EQ(Range(Right(), "B3", "C4"), "D3:E4");
  EXPECT_EQ(Range(Right(), "A3", "C4"), "A3:E4");
  EXPECT_EQ(Range(Right(), "B3", "D4"), "D3:F4");
  EXPECT_EQ(Range(Left(), "B3", "D4"), "B3:B4");
}

TEST(RowColShiftTransformBand, AWhollyDeletedRangeIsARefError) {
  EXPECT_EQ(Range(Up(), "B3", "C4"), "#REF!");
  EXPECT_EQ(Range(Left(), "B3", "C4"), "#REF!");
}

TEST(RowColShiftTransformBand, ARangeStraddlingTheBandIsUntouched) {
  EXPECT_EQ(Range(Down(), "A6", "C6"), "A6:C6");
  EXPECT_EQ(Range(Up(), "A6", "C6"), "A6:C6");
  EXPECT_EQ(Range(Down(), "D3", "E5"), "D3:E5");
  EXPECT_EQ(Range(Right(), "D3", "E5"), "D3:E5");
  EXPECT_EQ(Range(Left(), "D3", "E5"), "D3:E5");
  // Insert does not grow a straddler across its edge.
  EXPECT_EQ(Range(Down(), "A1", "C10"), "A1:C10");
  EXPECT_EQ(Range(Down(), "A3", "C4"), "A3:C4");
  EXPECT_EQ(Range(Down(), "B3", "D4"), "B3:D4");
}

TEST(RowColShiftTransformBand, WholeColumnsAndRowsAreUntouched) {
  Reference col_first = Cell("B1");
  Reference col_last = Cell("B1048576");
  col_first.is_full_col = true;
  col_last.is_full_col = true;
  Reference row_first = Cell("A3");
  Reference row_last = Cell("XFD3");
  row_first.is_full_row = true;
  row_last.is_full_row = true;
  const RowColShiftTransform edits[] = {Down(), Up(), Right(), Left()};
  for (const RowColShiftTransform& t : edits) {
    const auto cols = t.apply_range(col_first, col_last);
    ASSERT_TRUE(cols.has_value());
    EXPECT_EQ(cols->first.col, 1U);
    EXPECT_EQ(cols->second.col, 1U);
    EXPECT_EQ(cols->first.row, 0U);
    EXPECT_EQ(cols->second.row, Sheet::kMaxRows - 1U);
    const auto rows = t.apply_range(row_first, row_last);
    ASSERT_TRUE(rows.has_value());
    EXPECT_EQ(rows->first.row, 2U);
    EXPECT_EQ(rows->second.row, 2U);
    const auto row_cell = t.apply(row_first);
    ASSERT_TRUE(row_cell.has_value());
    EXPECT_EQ(row_cell->row, 2U);
    const auto col_cell = t.apply(col_first);
    ASSERT_TRUE(col_cell.has_value());
    EXPECT_EQ(col_cell->col, 1U);
  }
}

TEST(RowColShiftTransformBand, DeleteShrinksARangeTheBandTouchesAtOneEnd) {
  EXPECT_EQ(Range(Up(), "A3", "C4"), "A3:A4");
  EXPECT_EQ(Range(Up(), "B3", "D4"), "D3:D4");
  EXPECT_EQ(Range(Left(), "B3", "B10"), "B5:B10");
}

TEST(RowColShiftTransformBand, DeleteLeavesARangeTheBandSitsInsideOf) {
  EXPECT_EQ(Range(Left(), "B2", "C5"), "B2:C5");
  EXPECT_EQ(Range(Up(), "A3", "D3"), "A3:D3");
  EXPECT_EQ(Range(Left(), "B1", "C10"), "B1:C10");
}

TEST(RowColShiftTransformBand, DeleteShrinksARangeTheBandOverhangs) {
  // Band B:C overhangs the right end of A3:B3; that is the one-end case.
  EXPECT_EQ(Range(Up(), "A3", "B3"), "A3:A3");
}

TEST(RowColShiftTransformBand, AnotherSheetIsUntouched) {
  RowColShiftTransform t("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, kEdgeRow, kSpan, kColumnsBC);
  Reference other = Cell("B6");
  other.sheet = "Other";
  const auto out = t.apply(other);
  ASSERT_TRUE(out.has_value());
  EXPECT_EQ(out->row, 5U);
}

// ---------------------------------------------------------------------------
// MoveTransform
// ---------------------------------------------------------------------------

std::string MoveA1B2ToD5(std::string_view formula) {
  return rewrite_formula(formula, MoveTransform(0, 0, 1, 1, 4, 3)).text;
}

TEST(MoveTransform, RelativeReferenceInsideSourceMoves) {
  EXPECT_EQ(MoveA1B2ToD5("=A1*2"), "=D5*2");
}

TEST(MoveTransform, AbsoluteFlagsKeptAndCoordinatesMove) {
  EXPECT_EQ(MoveA1B2ToD5("=$A$1+A$1+$A1"), "=$D$5+D$5+$D5");
}

// ---------------------------------------------------------------------------
// CopyTransform
// ---------------------------------------------------------------------------

TEST(CopyTransform, ColumnDirectionShiftsRelativeCoordinates) {
  const CopyTransform t(0, 4);
  EXPECT_EQ(rewrite_formula("=D5*2", t).text, "=H5*2");
  EXPECT_EQ(rewrite_formula("=$D$5+D$5+$D5", t).text, "=$D$5+H$5+$D5");
}

TEST(CopyTransform, RelativeShiftRuleRowDirection) {
  const CopyTransform t(3, 0);
  EXPECT_EQ(rewrite_formula("=D5+$D5+D$5", t).text, "=D8+$D8+D$5");
}

TEST(CopyTransform, ShiftPastSheetBoundIsRefError) {
  const CopyTransform t(-10, 0);
  EXPECT_EQ(rewrite_formula("=A5", t).text, "=#REF!");
}

TEST(CopyTransform, WrappingShiftContinuesFromTheOppositeEdge) {
  const CopyTransform up(-10, -1, CopyTransform::GridEdge::kWrap);
  EXPECT_EQ(rewrite_formula("=A5+$A$5", up).text, "=XFD1048571+$A$5");
  const CopyTransform down(2, 2, CopyTransform::GridEdge::kWrap);
  EXPECT_EQ(rewrite_formula("=XFD1048576+$XFD1048576", down).text, "=B2+$XFD2");
}

// In a name body only `$` coordinates move; a band edit also needs the crosswise ones to be `$`.
TEST(RowColShiftNameBody, RelativeCoordinatesStay) {
  const RowColShiftTransform insert =
      RowColShiftTransform("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, 0, 1).for_name_body();
  EXPECT_EQ(rewrite_formula("=Sheet1!A1+Sheet1!$A1+Sheet1!A$1", insert).text, "=Sheet1!A1+Sheet1!$A1+Sheet1!A$2");
  EXPECT_EQ(rewrite_formula("=Sheet1!A1048576", insert).text, "=Sheet1!A1048576");
  EXPECT_EQ(rewrite_formula("=Sheet1!$1:$3", insert).text, "=Sheet1!$2:$4");
  EXPECT_EQ(rewrite_formula("=Sheet1!1:3", insert).text, "=Sheet1!1:3");
  const RowColShiftTransform erase =
      RowColShiftTransform("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, 1, 2).for_name_body();
  EXPECT_EQ(rewrite_formula("=Sheet1!$A$1:$B$2", erase).text, "=Sheet1!$A$1:$B$1");
  EXPECT_EQ(rewrite_formula("=Sheet1!A1:B2", erase).text, "=Sheet1!A1:B2");
  const RowColShiftTransform band =
      RowColShiftTransform("Sheet1", RowColAxis::kRow, RowColEdit::kInsert, 0, 1, Band{0, 1}).for_name_body();
  EXPECT_EQ(rewrite_formula("=Sheet1!$A$1+Sheet1!A$1", band).text, "=Sheet1!$A$2+Sheet1!A$1");
}

// ---------------------------------------------------------------------------
// RowRotationTransform
// ---------------------------------------------------------------------------

// Every table here has its header on row 1.
constexpr RotatedTable kHeaderOnRow1{0U, true};

// A table A1:B6 with its total row on row 6 shrinks two rows: rows 4..6 rotate within column B, 4 -> 5, 5 -> 6,
// 6 -> 4.
RowRotationTransform RotateRows4To6InB(bool local_means_target = true) {
  return RowRotationTransform("Sheet1", 3U, 5U, Band{1U, 1U}, RowRotation::kLastToFirst, kHeaderOnRow1,
                              local_means_target);
}

// A one-row shrink of a table A1:B6 with its total row on row 6: rows 5..6 rotate, 5 -> 6, 6 -> 5.
RowRotationTransform ShrinkRows5To6InB() {
  return RowRotationTransform("Sheet1", 4U, 5U, Band{1U, 1U}, RowRotation::kLastToFirst, kHeaderOnRow1, true);
}

// A grow of a table A1:B4 with its total row on row 4 to end on `last_row` (1-based): the total row moves down to
// `last_row` and the rows below it move up one.
RowRotationTransform GrowFromRow4InB(std::uint32_t last_row) {
  return RowRotationTransform("Sheet1", 3U, last_row - 1U, Band{1U, 1U}, RowRotation::kFirstToLast, kHeaderOnRow1,
                              true);
}

std::string Rotated(std::string_view formula, const RefTransform& t) {
  return rewrite_formula(formula, t).text;
}

// `t` applied to the pair `lhs:rhs`, spelled with qualifiers, or "#REF!".
std::string RotatedPair(const RefTransform& t, const Reference& lhs, const Reference& rhs) {
  const std::optional<std::pair<Reference, Reference>> out = t.apply_range(lhs, rhs);
  return out.has_value() ? format_a1(out->first) + ":" + format_a1(out->second) : std::string("#REF!");
}

TEST(RowRotationTransform, SingleCellsFollowThePermutation) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=B4+B5+B6", t), "=B5+B6+B4");
  EXPECT_EQ(Rotated("=$B$5+B$6+$B4", t), "=$B$6+B$4+$B5");
  EXPECT_EQ(Rotated("=Sheet1!B6", t), "=Sheet1!B4");
  EXPECT_EQ(Rotated("=B3+B7+A5+C5", t), "=B3+B7+A5+C5");
}

TEST(RowRotationTransform, RangesInsideTheDroppedRowsMoveDown) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=SUM(B4:B5)", t), "=SUM(B5:B6)");
  EXPECT_EQ(Rotated("=SUM(B5:B5)", t), "=SUM(B6:B6)");
  EXPECT_EQ(Rotated("=SUM($B$4:B4)", t), "=SUM($B$5:B5)");
}

TEST(RowRotationTransform, ShrinkRangesEndingOnTheOldTotalRowEndOnTheNewOne) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=SUM(B2:B6)", t), "=SUM(B2:B4)");
  EXPECT_EQ(Rotated("=SUM(B4:B6)", t), "=SUM(B4:B4)");
}

TEST(RowRotationTransform, ShrinkRangeEndingOnADroppedRowReachesThatRowsNewPlace) {
  EXPECT_EQ(Rotated("=SUM(B4:B5)", ShrinkRows5To6InB()), "=SUM(B4:B6)");
}

TEST(RowRotationTransform, ShrinkRangeFromTheNewTotalRowDownStays) {
  EXPECT_EQ(Rotated("=SUM(B5:B20)", ShrinkRows5To6InB()), "=SUM(B5:B20)");
}

TEST(RowRotationTransform, TablePartsMapToTheSamePartsOfTheMovedTable) {
  EXPECT_EQ(Rotated("=SUM(B1:B5)+SUM(B1:B6)", ShrinkRows5To6InB()), "=SUM(B1:B4)+SUM(B1:B5)");
  EXPECT_EQ(Rotated("=SUM(B1:B5)+SUM(B1:B6)+SUM(B2:B5)", RotateRows4To6InB()), "=SUM(B1:B3)+SUM(B1:B4)+SUM(B2:B3)");
  EXPECT_EQ(Rotated("=SUM(B1:B3)+SUM(B1:B4)", GrowFromRow4InB(5U)), "=SUM(B1:B4)+SUM(B1:B5)");
  EXPECT_EQ(Rotated("=SUM(B1:B3)+SUM(B1:B4)", GrowFromRow4InB(6U)), "=SUM(B1:B5)+SUM(B1:B6)");
}

TEST(RowRotationTransform, ARangeHeldOnTheAnchorRowAcrossTheWindowStays) {
  EXPECT_EQ(Rotated("=SUM(B4:B20)+SUM(B4:B1048576)", RotateRows4To6InB()), "=SUM(B4:B20)+SUM(B4:B1048576)");
  EXPECT_EQ(Rotated("=SUM(B1:B5)", GrowFromRow4InB(5U)), "=SUM(B1:B5)");
  EXPECT_EQ(Rotated("=SUM(B1:B6)", GrowFromRow4InB(6U)), "=SUM(B1:B6)");
}

TEST(RowRotationTransform, OtherEndpointsInTheWindowFollowTheirCells) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=SUM(B5:B20)+SUM(B6:B20)+SUM(B1:B4)", t), "=SUM(B6:B20)+SUM(B4:B20)+SUM(B1:B5)");
  const RowRotationTransform grow = GrowFromRow4InB(6U);
  EXPECT_EQ(Rotated("=SUM(B3:B5)+SUM(B4:B9)+SUM(B1:B5)+SUM(B5:B6)", grow),
            "=SUM(B3:B4)+SUM(B6:B9)+SUM(B1:B4)+SUM(B4:B5)");
}

TEST(RowRotationTransform, APairThatWouldInvertBecomesTheAnchorRow) {
  EXPECT_EQ(Rotated("=SUM(B5:B6)+SUM(B4:B6)", RotateRows4To6InB()), "=SUM(B4:B4)+SUM(B4:B4)");
  EXPECT_EQ(Rotated("=SUM(B4:B5)+SUM(B4:B6)", GrowFromRow4InB(6U)), "=SUM(B6:B6)+SUM(B6:B6)");
}

TEST(RowRotationTransform, RangesOutsideTheWindowStay) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=SUM(B2:B3)+SUM(B7:B9)", t), "=SUM(B2:B3)+SUM(B7:B9)");
}

TEST(RowRotationTransform, ShrinkRangesLeavingTheBandTakeTheDeleteThenInsert) {
  const RowRotationTransform t = RotateRows4To6InB();
  // The band reaches the range's right end only: the delete cuts column B off.
  EXPECT_EQ(Rotated("=SUM(A4:B5)", t), "=SUM(A4:A5)");
  const RowRotationTransform wide("Sheet1", 3U, 5U, Band{0U, 1U}, RowRotation::kLastToFirst, kHeaderOnRow1, true);
  EXPECT_EQ(Rotated("=SUM(A4:Z5)", wide), "=SUM(C4:Z5)");
}

TEST(RowRotationTransform, GrowSingleCellsFollowThePermutation) {
  EXPECT_EQ(Rotated("=B3+B4+B5", GrowFromRow4InB(5U)), "=B3+B5+B4");
  EXPECT_EQ(Rotated("=B4+B5+B6+B7", GrowFromRow4InB(6U)), "=B6+B4+B5+B7");
  const RowRotationTransform names =
      RowRotationTransform("Sheet1", 3U, 4U, Band{1U, 1U}, RowRotation::kFirstToLast, kHeaderOnRow1, false)
          .for_name_body();
  EXPECT_EQ(Rotated("=Sheet1!$B$3+Sheet1!$B$4+Sheet1!B4", names), "=Sheet1!$B$3+Sheet1!$B$5+Sheet1!B4");
}

TEST(RowRotationTransform, GrowRangeEndingOnTheOldTotalRowEndsOnTheNewOne) {
  EXPECT_EQ(Rotated("=SUM(B2:B4)", GrowFromRow4InB(5U)), "=SUM(B2:B5)");
}

TEST(RowRotationTransform, GrowRangeEndingOnAnAbsorbedRowStays) {
  EXPECT_EQ(Rotated("=SUM(B3:B5)", GrowFromRow4InB(5U)), "=SUM(B3:B5)");
}

TEST(RowRotationTransform, GrowRangeStartingOnAnAbsorbedRowReachesThatRowsNewPlace) {
  EXPECT_EQ(Rotated("=SUM(B5:B6)", GrowFromRow4InB(5U)), "=SUM(B4:B6)");
}

TEST(RowRotationTransform, GrowRangesLeavingTheBandStay) {
  const RowRotationTransform t("Sheet1", 3U, 4U, Band{0U, 1U}, RowRotation::kFirstToLast, kHeaderOnRow1, true);
  EXPECT_EQ(Rotated("=SUM(A4:Z5)+SUM(A5:Z5)+SUM(A2:C4)", t), "=SUM(A4:Z5)+SUM(A5:Z5)+SUM(A2:C4)");
}

TEST(RowRotationTransform, ShrinkPushesASingleLastGridRowCellOffAndRangesKeepTheirEnd) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=B1048576", t), "=#REF!");
  EXPECT_EQ(Rotated("=A1048576+SUM(B10:B1048576)", t), "=A1048576+SUM(B10:B1048576)");
  EXPECT_EQ(Rotated("=SUM(B4:B1048576)", t), "=SUM(B4:B1048576)");
  EXPECT_EQ(Rotated("=SUM(B6:B1048576)", t), "=SUM(B4:B1048576)");
}

TEST(RowRotationTransform, StraddlesBandTellsAPairAcrossTheBand) {
  const RowRotationTransform t("Sheet1", 3U, 5U, Band{1U, 2U}, RowRotation::kLastToFirst, kHeaderOnRow1, true);
  EXPECT_TRUE(t.straddles_band(0U, 1U));
  EXPECT_TRUE(t.straddles_band(2U, 3U));
  EXPECT_TRUE(t.straddles_band(0U, 3U));
  EXPECT_FALSE(t.straddles_band(1U, 2U));
  EXPECT_FALSE(t.straddles_band(2U, 2U));
  EXPECT_FALSE(t.straddles_band(0U, 0U));
  EXPECT_FALSE(t.straddles_band(3U, 5U));
}

TEST(RowRotationTransform, WholeRowsAndColumnsStay) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=SUM(5:5)+SUM(4:5)+SUM(B:B)+SUM(A:B)", t), "=SUM(5:5)+SUM(4:5)+SUM(B:B)+SUM(A:B)");
  EXPECT_EQ(Rotated("=SUM($4:$6)", t), "=SUM($4:$6)");
}

TEST(RowRotationTransform, OtherSheetsStructuredRefsAndCrossSheetPairsStay) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=Sheet2!B5+SUM(Sheet2!B4:B6)+SUM(Table1[Col])+SUM(Sheet2:Sheet3!B5)", t),
            "=Sheet2!B5+SUM(Sheet2!B4:B6)+SUM(Table1[Col])+SUM(Sheet2:Sheet3!B5)");
  const RowRotationTransform elsewhere = RotateRows4To6InB(/*local_means_target=*/false);
  EXPECT_EQ(Rotated("=B5", elsewhere), "=B5");
  EXPECT_EQ(Rotated("=Sheet1!B5", elsewhere), "=Sheet1!B6");
  Reference lhs = Cell("B5");
  Reference rhs = Cell("B6");
  lhs.sheet = "Sheet2";
  rhs.sheet = "Sheet3";
  EXPECT_EQ(RotatedPair(t, lhs, rhs), "Sheet2!B5:Sheet3!B6");
}

TEST(RowRotationTransform, EndpointFallbackUsesThePermutation) {
  const RowRotationTransform t = RotateRows4To6InB();
  Reference other = Cell("B6");
  other.sheet = "Sheet2";
  EXPECT_EQ(RotatedPair(t, Cell("B5"), other), "Sheet1!B6:Sheet2!B6");
  // The delete alone loses the endpoint the rotation moves.
  const RowColShiftTransform erase("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, 3U, 2U, Band{1U, 1U});
  EXPECT_EQ(RotatedPair(erase, Cell("B5"), other), "#REF!");
  Reference whole_col = Cell("B6");
  whole_col.is_full_col = true;
  const std::optional<std::pair<Reference, Reference>> mixed = t.apply_range(Cell("B6"), whole_col);
  ASSERT_TRUE(mixed.has_value());
  EXPECT_EQ(mixed->first.row, 3U);
  EXPECT_EQ(mixed->second.row, 5U);
  EXPECT_TRUE(mixed->second.is_full_col);
}

TEST(RowRotationTransform, NameBodiesMoveOnlyAbsoluteReferences) {
  const RowRotationTransform t = RotateRows4To6InB(/*local_means_target=*/false).for_name_body();
  EXPECT_EQ(Rotated("=Sheet1!$B$5+Sheet1!B5+Sheet1!$B5+Sheet1!B$5+Sheet1!$B$6", t),
            "=Sheet1!$B$6+Sheet1!B5+Sheet1!$B5+Sheet1!B$5+Sheet1!$B$4");
  EXPECT_EQ(Rotated("=SUM(Sheet1!$B$4:$B$5)", t), "=SUM(Sheet1!$B$5:$B$6)");
  EXPECT_EQ(Rotated("=SUM(Sheet1!$B$2:$B$6)", t), "=SUM(Sheet1!$B$2:$B$4)");
  EXPECT_EQ(Rotated("=SUM(Sheet1!B2:B6)+SUM(Sheet1!B4:B5)", t), "=SUM(Sheet1!B2:B6)+SUM(Sheet1!B4:B5)");
}

TEST(RowRotationTransform, RangeChainOperandsAndSpillRefsFollow) {
  const RowRotationTransform t = RotateRows4To6InB();
  EXPECT_EQ(Rotated("=SUM(B5:INDEX(B:B,9))", t), "=SUM(B6:INDEX(B:B,9))");
  EXPECT_EQ(Rotated("=SUM(B2:B3:B6)", t), "=SUM(B2:B3:B4)");
  EXPECT_EQ(Rotated("=SUM(B4:B5:B6)", t), "=SUM(B5:B6:B4)");
  EXPECT_EQ(Rotated("=SUM(B5#)", t), "=SUM(B6#)");
}

}  // namespace
}  // namespace parser
}  // namespace formulon
