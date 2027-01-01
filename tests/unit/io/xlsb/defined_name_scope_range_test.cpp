//
// A defined name whose scope names no sheet of the workbook: an xlsb save keeps it and writes the scope as stored,
// and a scope past INT32_MAX reads back as the workbook.

#include <cstdint>
#include <set>
#include <vector>

#include "defined_name.h"
#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

std::vector<DefinedName> RoundTripNames(const Workbook& wb) {
  auto saved = write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  if (!saved) {
    return {};
  }
  const std::vector<std::uint8_t>& bytes = saved.value().bytes;
  auto loaded = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? loaded.value().workbook.defined_names() : std::vector<DefinedName>{};
}

DefinedName Named(const char* name, std::int32_t scope) {
  DefinedName dn;
  dn.name = name;
  dn.formula = "42";
  dn.local_sheet_id = scope;
  return dn;
}

TEST(XlsbDefinedNameScopeRange, ScopePastTheSheetsIsWrittenAsStored) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({Named("Far", 7), Named("Near", 0), Named("Book", -1)});
  const std::vector<DefinedName> back = RoundTripNames(wb);
  ASSERT_EQ(back.size(), 3U);
  for (const DefinedName& dn : back) {
    if (dn.name == "Far") {
      EXPECT_EQ(dn.local_sheet_id, 7);
    } else if (dn.name == "Near") {
      EXPECT_EQ(dn.local_sheet_id, 0);
    } else {
      EXPECT_EQ(dn.name, "Book");
      EXPECT_EQ(dn.local_sheet_id, -1);
    }
  }
}

TEST(XlsbDefinedNameScopeRange, SameNameInAndOutOfRangeBothSurvive) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({Named("Rate", 5), Named("Rate", 0)});
  const std::vector<DefinedName> back = RoundTripNames(wb);
  ASSERT_EQ(back.size(), 2U);
  const std::set<std::int32_t> scopes = {back[0].local_sheet_id, back[1].local_sheet_id};
  EXPECT_EQ(scopes, (std::set<std::int32_t>{0, 5}));
}

TEST(XlsbDefinedNameScopeRange, NegativeScopeOtherThanWorkbookReadsAsWorkbook) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({Named("Odd", -2)});
  const std::vector<DefinedName> back = RoundTripNames(wb);
  ASSERT_EQ(back.size(), 1U);
  EXPECT_EQ(back[0].local_sheet_id, -1);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
