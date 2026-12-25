// Every entry path judges text that is not valid UTF-8 before any other refusal, so one input gets one result.

#include <cstdint>
#include <string>
#include <string_view>

#include "eval/formula_entry.h"
#include "gtest/gtest.h"
#include "parser/parse_error.h"
#include "workbook.h"

namespace formulon {
namespace {

TEST(EntryInvalidUtf8, EveryEntryPathRefusesItFirst) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  eval::EnteredSpellings spellings;
  for (const std::string_view typed : {std::string_view("=\xFF"), std::string_view("==\xFF"),
                                       std::string_view("\xEF\xBB\xBF=\xFF"), std::string_view("=Sheet9!A1+\xFF")}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 0, 0, typed, &stored, &failure),
              eval::EntryResult::kInvalidUtf8)
        << typed;
    EXPECT_EQ(eval::enter_stored_formula(wb, spellings, typed, &stored, &failure), eval::EntryResult::kInvalidUtf8)
        << typed;
    EXPECT_EQ(eval::enter_name_body(wb, spellings, typed, &stored, &failure), eval::EntryResult::kInvalidUtf8) << typed;
  }
}

}  // namespace
}  // namespace formulon
