// A conditional-format rule added with an inline differential format.

#include <cstddef>
#include <cstdint>
#include <string>

#include "formulon_c_styles_test_helpers.h"
#include "styles.h"

namespace {

struct TableCounts {
  std::size_t rules = 0;
  std::size_t dxfs = 0;
  std::size_t num_fmts = 0;
};

TableCounts CountsOf(const fm_workbook_t* wb) {
  TableCounts counts;
  EXPECT_EQ(fm_sheet_get_cf_rule_count(wb, 0, &counts.rules), 0);
  EXPECT_EQ(fm_workbook_get_dxf_count(wb, &counts.dxfs), 0);
  EXPECT_EQ(fm_workbook_get_number_format_count(wb, &counts.num_fmts), 0);
  return counts;
}

// A format no table holds yet: its own fill colour and a new number-format code.
fm_dxf_t FreshFormat(uint32_t argb, const char* code) {
  fm_dxf_t dxf{};
  dxf.has_fill = 1;
  dxf.fill.pattern = 1;
  dxf.fill.foreground = RgbColor(argb);
  dxf.number_format = code;
  return dxf;
}

fm_cf_rule_t ExpressionRule(const fm_cell_rect_t* range, const fm_dxf_t* format) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = "TRUE";
  rule.ranges = range;
  rule.range_count = 1;
  rule.format = format;
  return rule;
}

// Excel takes 206 custom number formats per workbook.
void FillCustomNumFmts(fm_workbook_t* wb) {
  for (std::size_t i = 0; i < formulon::kMaxCustomNumFmts; ++i) {
    const std::string code = "0\"c" + std::to_string(i) + "\"";
    uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb, code.c_str(), &id), 0) << code;
  }
}

struct Refusal {
  const char* name;
  fm_status_t status;
  void (*shape)(fm_cf_rule_t* rule, fm_dxf_t* format, fm_cell_rect_t* range);
};

}  // namespace

TEST(FormulonCApiCfInlineFormat, ARefusedAddLeavesNoFormatBehind) {
  static const Refusal kRefusals[] = {
      {"empty ranges", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t* rule, fm_dxf_t*, fm_cell_rect_t*) { rule->range_count = 0; }},
      {"inverted range", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t*, fm_dxf_t*, fm_cell_rect_t* range) { range->first_row = 5; }},
      {"unknown type", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t* rule, fm_dxf_t*, fm_cell_rect_t*) { rule->type = 99; }},
      {"held id", FM_STATUS_ALREADY_EXISTS,
       [](fm_cf_rule_t* rule, fm_dxf_t*, fm_cell_rect_t*) { rule->id = "{3B4F1C22-0000-4000-8000-0123456789AB}"; }},
      {"bad id", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t* rule, fm_dxf_t*, fm_cell_rect_t*) { rule->id = "sales-rule"; }},
      {"formula that does not parse", 0, [](fm_cf_rule_t* rule, fm_dxf_t*, fm_cell_rect_t*) { rule->formula1 = "1+"; }},
      {"format with dxf_index", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t* rule, fm_dxf_t*, fm_cell_rect_t*) {
         rule->has_dxf_index = 1;
         rule->dxf_index = 0;
       }},
      {"font size 500", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t*, fm_dxf_t* format, fm_cell_rect_t*) {
         format->has_font = 1;
         format->font.has_size_pt = 1;
         format->font.size_pt = 500.0;
       }},
      {"bad font enum", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t*, fm_dxf_t* format, fm_cell_rect_t*) {
         format->has_font = 1;
         format->font.underline = 99;
       }},
      {"refused number-format code", FM_STATUS_INVALID_ARGUMENT,
       [](fm_cf_rule_t*, fm_dxf_t* format, fm_cell_rect_t*) { format->number_format = "0d"; }},
  };
  uint32_t colour = 0xFF102030U;
  int serial = 0;
  for (const Refusal& refusal : kRefusals) {
    SCOPED_TRACE(refusal.name);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_rect_t held_range{0, 0, 1, 1};
    fm_cf_rule_t held = ExpressionRule(&held_range, nullptr);
    held.id = "{3B4F1C22-0000-4000-8000-0123456789AB}";
    const char* held_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &held, &held_id), 0) << fm_get_last_error_message();
    fm_dxf_t base_dxf = FreshFormat(0xFF000001U, "0\"held\"");
    uint32_t base_index = 0;
    ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &base_dxf, &base_index), 0);
    const TableCounts before = CountsOf(wb.handle);

    const std::string code = "0\"fresh" + std::to_string(serial++) + "\"";
    fm_dxf_t format = FreshFormat(colour++, code.c_str());
    fm_cell_rect_t range{1, 1, 3, 3};
    fm_cf_rule_t rule = ExpressionRule(&range, &format);
    refusal.shape(&rule, &format, &range);
    const char* rule_id = nullptr;
    const fm_status_t rc = fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id);
    if (refusal.status == 0) {
      EXPECT_NE(rc, 0);  // a parser status, whichever code the parse reports
    } else {
      EXPECT_EQ(rc, refusal.status) << fm_get_last_error_message();
    }
    const TableCounts after = CountsOf(wb.handle);
    EXPECT_EQ(after.rules, before.rules);
    EXPECT_EQ(after.dxfs, before.dxfs);
    EXPECT_EQ(after.num_fmts, before.num_fmts);
  }
}

TEST(FormulonCApiCfInlineFormat, AFullNumberFormatTableRefusesTheAdd) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(FillCustomNumFmts(wb.handle));
  const TableCounts before = CountsOf(wb.handle);
  fm_dxf_t format = FreshFormat(0xFF405060U, "0\"new\"");
  fm_cell_rect_t range{0, 0, 2, 2};
  fm_cf_rule_t rule = ExpressionRule(&range, &format);
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), FM_STATUS_PRECONDITION_FAILED);
  const TableCounts after = CountsOf(wb.handle);
  EXPECT_EQ(after.rules, before.rules);
  EXPECT_EQ(after.dxfs, before.dxfs);
  EXPECT_EQ(after.num_fmts, before.num_fmts);
}

TEST(FormulonCApiCfInlineFormat, TheAddStoresTheFormatAndTheRuleAppliesIt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const TableCounts before = CountsOf(wb.handle);
  fm_dxf_t format = FreshFormat(0xFFFF0000U, "0.000\"u\"");
  fm_cell_rect_t range{0, 0, 4, 4};
  fm_cf_rule_t rule = ExpressionRule(&range, &format);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  const TableCounts after = CountsOf(wb.handle);
  EXPECT_EQ(after.rules, before.rules + 1U);
  ASSERT_EQ(after.dxfs, before.dxfs + 1U);
  EXPECT_EQ(after.num_fmts, before.num_fmts + 1U);

  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
  EXPECT_EQ(out.format, nullptr);
  ASSERT_EQ(out.has_dxf_index, 1);
  EXPECT_EQ(out.dxf_index, static_cast<uint32_t>(before.dxfs));
  fm_dxf_t stored{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, out.dxf_index, &stored), 0);
  EXPECT_EQ(stored.fill.foreground.argb, 0xFFFF0000U);
  ASSERT_NE(stored.number_format, nullptr);
  EXPECT_STREQ(stored.number_format, "0.000\"u\"");
}

TEST(FormulonCApiCfInlineFormat, AnIdenticalFormatInternsToTheSameIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_dxf_t format = FreshFormat(0xFF00FF00U, "0\"g\"");
  uint32_t existing = 0;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &format, &existing), 0);
  const TableCounts before = CountsOf(wb.handle);
  fm_cell_rect_t range{0, 0, 1, 1};
  fm_cf_rule_t rule = ExpressionRule(&range, &format);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  const TableCounts after = CountsOf(wb.handle);
  EXPECT_EQ(after.dxfs, before.dxfs);
  EXPECT_EQ(after.num_fmts, before.num_fmts);
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
  ASSERT_EQ(out.has_dxf_index, 1);
  EXPECT_EQ(out.dxf_index, existing);
}

TEST(FormulonCApiCfInlineFormat, AReadRecordAddsToAnotherSheetUnchanged) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t second = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Second", 1, &second), 0) << fm_get_last_error_message();
  fm_dxf_t format = FreshFormat(0xFF0000FFU, "0\"b\"");
  fm_cell_rect_t range{2, 2, 6, 6};
  fm_cf_rule_t rule = ExpressionRule(&range, &format);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  fm_cf_rule_t read = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &read), 0);
  ASSERT_EQ(read.format, nullptr);
  ASSERT_EQ(read.has_dxf_index, 1);
  const uint32_t dxf_index = read.dxf_index;
  const std::string formula1 = read.formula1;
  const TableCounts before = CountsOf(wb.handle);
  const char* copy_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, second, &read, &copy_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CountsOf(wb.handle).dxfs, before.dxfs);
  fm_cf_rule_t copy = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, second, 0, &copy), 0);
  ASSERT_EQ(copy.has_dxf_index, 1);
  EXPECT_EQ(copy.dxf_index, dxf_index);
  EXPECT_EQ(std::string(copy.formula1), formula1);
}
