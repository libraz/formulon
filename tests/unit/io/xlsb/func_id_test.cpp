//
// Unit tests for the MS-XLSB function-id mapping table.

#include <cstdint>
#include <string_view>

#include "gtest/gtest.h"
#include "parser/func_id_table.h"

namespace formulon {
namespace parser {
namespace {

TEST(XlsbFuncId, TableIsSortedByKindAndId) {
  for (std::size_t i = 1; i < kXlsbFuncEntryCount; ++i) {
    const XlsbFuncEntry& prev = kXlsbFuncEntries[i - 1];
    const XlsbFuncEntry& row = kXlsbFuncEntries[i];
    EXPECT_TRUE(prev.kind < row.kind || (prev.kind == row.kind && prev.id < row.id)) << "row " << i << " out of order";
  }
}

TEST(XlsbFuncId, KnownIdsResolveToExpectedNames) {
  struct Pair {
    std::uint16_t id;
    const char* name;
  };
  // Spot-checks across the classic id range. These ids are documented
  // in [MS-XLS] §2.5.198.17 (Cetab) and [MS-XLSB] §2.5.97.74.
  const Pair kCases[] = {
      {1, "IF"},      {4, "SUM"},           {7, "MAX"},        {10, "NA"},        {32, "LEN"},
      {64, "MATCH"},  {100, "CHOOSE"},      {102, "VLOOKUP"},  {148, "INDIRECT"}, {169, "COUNTA"},
      {221, "TODAY"}, {336, "CONCATENATE"}, {344, "SUBTOTAL"}, {346, "COUNTIF"},
  };
  for (const Pair& tc : kCases) {
    const XlsbFuncEntry* e = lookup_func_by_id(FuncTab::kFtab, tc.id);
    ASSERT_NE(e, nullptr) << "id " << tc.id << " missing from table";
    EXPECT_STREQ(e->name, tc.name) << "id " << tc.id;
  }
}

TEST(XlsbFuncId, Post2007BuiltinIdsResolveToExpectedNames) {
  struct Pair {
    std::uint16_t id;
    const char* name;
  };
  const Pair cases[] = {
      {214, "ASC"},     {215, "DBCS"},        {449, "EDATE"},      {450, "EOMONTH"},
      {471, "WORKDAY"}, {472, "NETWORKDAYS"}, {480, "IFERROR"},    {481, "COUNTIFS"},
      {482, "SUMIFS"},  {483, "AVERAGEIF"},   {484, "AVERAGEIFS"},
  };
  for (const Pair& tc : cases) {
    const XlsbFuncEntry* entry = lookup_func_by_id(FuncTab::kFtab, tc.id);
    ASSERT_NE(entry, nullptr) << tc.id;
    EXPECT_STREQ(entry->name, tc.name);
    const XlsbFuncEntry* by_name = lookup_func_by_name(tc.name);
    ASSERT_NE(by_name, nullptr);
    EXPECT_EQ(by_name->id, tc.id);
  }
}

TEST(XlsbFuncId, NameLookupRoundTripsIds) {
  // Each name we look up by id should also resolve back to the same id
  // by name (case-insensitive).
  const std::uint16_t kIds[] = {1, 4, 32, 64, 100, 102, 148, 169, 336, 346};
  for (std::uint16_t id : kIds) {
    const XlsbFuncEntry* by_id = lookup_func_by_id(FuncTab::kFtab, id);
    ASSERT_NE(by_id, nullptr) << "id " << id;
    const XlsbFuncEntry* by_name = lookup_func_by_name(by_id->name);
    ASSERT_NE(by_name, nullptr) << "name " << by_id->name;
    EXPECT_EQ(by_name->id, id);
  }

  // Lower-case entry must round-trip via the case-insensitive scan.
  const XlsbFuncEntry* sum_lower = lookup_func_by_name("sum");
  ASSERT_NE(sum_lower, nullptr);
  EXPECT_EQ(sum_lower->id, 4);
}

TEST(XlsbFuncId, TableCarriesTheNameExcelStores) {
  // The ja-JP UI spells `DBCS` as `JIS`, and Excel stores `DBCS` with
  // function id 215 in both containers; the table carries `DBCS` only.
  const XlsbFuncEntry* by_stored_name = lookup_func_by_name("DBCS");
  ASSERT_NE(by_stored_name, nullptr);
  EXPECT_EQ(by_stored_name->id, 215);

  const XlsbFuncEntry* by_id = lookup_func_by_id(FuncTab::kFtab, 215);
  ASSERT_NE(by_id, nullptr);
  EXPECT_STREQ(by_id->name, "DBCS");

  EXPECT_EQ(lookup_func_by_name("JIS"), nullptr);
}

TEST(XlsbFuncId, EveryRowRoundTripsByNameAndById) {
  // Nothing may make one row's name resolve to another row's id, in
  // either direction. The codec lookups see only the worksheet functions.
  for (std::size_t i = 0; i < kXlsbFuncEntryCount; ++i) {
    const XlsbFuncEntry& row = kXlsbFuncEntries[i];
    EXPECT_EQ(lookup_command_by_name(row.name), &row) << row.name;
    if (row.kind != FuncTab::kFtab || row.macro_only) {
      EXPECT_EQ(lookup_func_by_name(row.name), nullptr) << row.name;
      EXPECT_EQ(lookup_func_by_id(row.kind, row.id), row.macro_only ? nullptr : &row) << row.name;
      continue;
    }
    const XlsbFuncEntry* by_name = lookup_func_by_name(row.name);
    ASSERT_NE(by_name, nullptr) << row.name;
    EXPECT_EQ(by_name->id, row.id) << row.name;
    const XlsbFuncEntry* by_id = lookup_func_by_id(FuncTab::kFtab, row.id);
    ASSERT_NE(by_id, nullptr) << row.id;
    EXPECT_STREQ(by_id->name, row.name);
  }
}

TEST(XlsbFuncId, UnknownIdReturnsNull) {
  // 0xFFFE / 0xFFFF are sentinels we never emit; lookup must report
  // "unknown".
  EXPECT_EQ(lookup_func_by_id(FuncTab::kFtab, 0xFFFEU), nullptr);
  EXPECT_EQ(lookup_func_by_id(FuncTab::kFtab, 0xFFFFU), nullptr);
  // A gap inside the range: id 53 is the macro-only GOTO, which the codec
  // does not see.
  EXPECT_EQ(lookup_func_by_id(FuncTab::kFtab, 53U), nullptr);
}

TEST(XlsbFuncId, CommandLookupFindsMacroRowsOfBothTables) {
  struct Case {
    const char* name;
    FuncTab kind;
    std::uint16_t id;
    bool macro_only;
  };
  for (const Case& c : {Case{"goto", FuncTab::kFtab, 53U, true}, Case{"FOPEN", FuncTab::kFtab, 132U, true},
                        Case{"OPEN", FuncTab::kCetab, 1U, true}, Case{"SAVE.AS", FuncTab::kCetab, 5U, true},
                        Case{"SORT", FuncTab::kCetab, 39U, false}, Case{"FILTER", FuncTab::kCetab, 447U, false},
                        Case{"MSOCHECKS", FuncTab::kCetab, 517U, false}, Case{"SUM", FuncTab::kFtab, 4U, false}}) {
    const XlsbFuncEntry* row = lookup_command_by_name(c.name);
    ASSERT_NE(row, nullptr) << c.name;
    EXPECT_EQ(row->kind, c.kind) << c.name;
    EXPECT_EQ(row->id, c.id) << c.name;
    EXPECT_EQ(row->macro_only, c.macro_only) << c.name;
  }
  EXPECT_EQ(lookup_func_by_name("GOTO"), nullptr);
  EXPECT_EQ(lookup_func_by_name("SORT"), nullptr);
  EXPECT_EQ(lookup_command_by_name("Zzq"), nullptr);
}

TEST(XlsbFuncId, UnknownNameReturnsNull) {
  EXPECT_EQ(lookup_func_by_name(""), nullptr);
  EXPECT_EQ(lookup_func_by_name("DEFINITELY_NOT_AN_EXCEL_FUNCTION"), nullptr);
}

TEST(XlsbFuncId, ArityMetadataMatchesExpectations) {
  // IF: fixed 2..3 args.
  const XlsbFuncEntry* if_e = lookup_func_by_id(FuncTab::kFtab, 1);
  ASSERT_NE(if_e, nullptr);
  EXPECT_EQ(if_e->arg_min, 2);
  EXPECT_EQ(if_e->arg_max, 3);
  EXPECT_FALSE(if_e->variadic);

  // SUM: variadic, 0 to "any".
  const XlsbFuncEntry* sum_e = lookup_func_by_id(FuncTab::kFtab, 4);
  ASSERT_NE(sum_e, nullptr);
  EXPECT_EQ(sum_e->arg_min, 0);
  EXPECT_TRUE(sum_e->variadic);

  // VLOOKUP: 3..4, marked variadic because the optional arg makes it
  // PtgFuncVar in the wire format.
  const XlsbFuncEntry* vlookup_e = lookup_func_by_id(FuncTab::kFtab, 102);
  ASSERT_NE(vlookup_e, nullptr);
  EXPECT_EQ(vlookup_e->arg_min, 3);
  EXPECT_EQ(vlookup_e->arg_max, 4);
}

// A parameter evaluates as an array by its letter, except at the listed positions; SORTBY's by-arrays alternate with
// its sort orders past the first pair.
TEST(XlsbFuncId, ArgumentArrayContextFollowsTheLetterExceptWhereListed) {
  EXPECT_TRUE(xlsb_argument_array_context("AND", 0U));
  EXPECT_TRUE(xlsb_argument_array_context("if", 0U));
  EXPECT_FALSE(xlsb_argument_array_context("ABS", 0U));
  EXPECT_FALSE(xlsb_argument_array_context("COUNTIF", 0U));
  EXPECT_FALSE(xlsb_argument_array_context("FILTERXML", 0U));
  EXPECT_TRUE(xlsb_argument_array_context("XLOOKUP", 3U));
  EXPECT_FALSE(xlsb_argument_array_context("XLOOKUP", 4U));
  EXPECT_TRUE(xlsb_argument_array_context("GROUPBY", 6U));
  EXPECT_TRUE(xlsb_argument_array_context("SORTBY", 1U));
  EXPECT_FALSE(xlsb_argument_array_context("SORTBY", 2U));
  EXPECT_TRUE(xlsb_argument_array_context("SORTBY", 3U));
  EXPECT_FALSE(xlsb_argument_array_context("SORTBY", 4U));
  EXPECT_TRUE(xlsb_argument_array_context("SORTBY", 7U));
}

TEST(XlsbFuncId, ReferenceAndArrayResultsEndTheArrayContext) {
  for (const std::string_view name : {"IF", "index", "OFFSET", "XLOOKUP", "SEQUENCE", "TRANSPOSE", "_TRO_ALL"}) {
    EXPECT_TRUE(xlsb_result_ends_array_context(name)) << name;
  }
  for (const std::string_view name : {"ABS", "SUM", "CELL", "FILTERXML", "IFERROR", "INDE"}) {
    EXPECT_FALSE(xlsb_result_ends_array_context(name)) << name;
  }
}

}  // namespace
}  // namespace parser
}  // namespace formulon
