// Stable C ABI cell XF index and mutation tests.

#include <type_traits>

#include "formulon_c_out_index.h"
#include "formulon_c_record_arg.h"
#include "formulon_c_styles_test_helpers.h"

TEST(FormulonCApiStyles, CellXfIndexDefaultsToZero) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t xf = 99;
  EXPECT_EQ(GetCellXfIndex(wb.handle, 0, 0, 0, &xf), 0);
  EXPECT_EQ(xf, 0U);
}

TEST(FormulonCApiStyles, CellXfIndexReportsWhetherACellExists) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::int32_t present = 7;
  std::uint32_t xf = 99;
  ASSERT_EQ(fm_sheet_get_cell_xf_index(wb.handle, 0, 4, 4, &present, &xf), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(xf, 0U);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 4, 1.0), 0);
  ASSERT_EQ(fm_sheet_get_cell_xf_index(wb.handle, 0, 4, 4, &present, &xf), 0);
  EXPECT_EQ(present, 1);
  EXPECT_EQ(xf, 0U);
  EXPECT_NE(fm_sheet_get_cell_xf_index(wb.handle, 0, 4, 4, nullptr, &xf), 0);
}

TEST(FormulonCApiStyles, CellXfIndexRoundTrips) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  wb.handle->workbook().mutable_styles().cell_xfs.resize(43);
  EXPECT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 5, 7, 42), 0);
  std::uint32_t xf = 0;
  EXPECT_EQ(GetCellXfIndex(wb.handle, 0, 5, 7, &xf), 0);
  EXPECT_EQ(xf, 42U);
}

TEST(FormulonCApiStyles, SetXfIndexRejectsBadSheet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // sheet 99 does not exist.
  EXPECT_NE(fm_sheet_set_cell_xf_index(wb.handle, 99, 0, 0, 1), 0);
}

TEST(FormulonCApiStyles, NullArgumentRejected) {
  std::uint32_t xf = 0;
  EXPECT_NE(GetCellXfIndex(nullptr, 0, 0, 0, &xf), 0);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_NE(GetCellXfIndex(wb.handle, 0, 0, 0, nullptr), 0);
}

TEST(FormulonCApiStyles, GetCellXfRejectsOutOfRange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t xf{};
  // A fresh workbook seeds one default xf, so index 0 resolves and index
  // 1 is the first out-of-range one.
  EXPECT_EQ(fm_workbook_get_cell_xf_at(wb.handle, 0, &xf), 0);
  EXPECT_NE(fm_workbook_get_cell_xf_at(wb.handle, 1, &xf), 0);
}

TEST(FormulonCApiStyles, CellXfGetterRecordsDiagnostics) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  auto expect_diagnostic = [](fm_status_t status, const char* field) {
    EXPECT_NE(status, 0);
    const char* message = fm_get_last_error_message();
    ASSERT_NE(message, nullptr);
    EXPECT_STRNE(message, "");
    EXPECT_EQ(std::string(message).find("fm_"), std::string::npos) << message;
    if (field != nullptr) {
      EXPECT_NE(std::string(fm_get_last_error_context()).find(field), std::string::npos) << fm_get_last_error_context();
    }
  };

  // Index 1 is past both seeded single-entry tables, so each getter takes
  // its out-of-range path and must record a diagnostic.
  fm_cell_xf_t cell_xf{};
  expect_diagnostic(fm_workbook_get_cell_xf_at(wb.handle, 1, &cell_xf), "index");
  expect_diagnostic(fm_workbook_get_cell_style_xf_at(wb.handle, 1, &cell_xf), "index");
}

TEST(FormulonCApiStyles, CellXfAdderRecordsDiagnostics) {
  auto expect_diagnostic = [](fm_status_t status, const char* field) {
    EXPECT_NE(status, 0);
    const char* message = fm_get_last_error_message();
    ASSERT_NE(message, nullptr);
    EXPECT_STRNE(message, "");
    EXPECT_EQ(std::string(message).find("fm_"), std::string::npos) << message;
    if (field != nullptr) {
      EXPECT_NE(std::string(fm_get_last_error_context()).find(field), std::string::npos) << fm_get_last_error_context();
    }
  };

  std::uint32_t index = 0;
  fm_cell_xf_t cell_xf{};
  expect_diagnostic(fm_workbook_add_cell_xf(nullptr, &cell_xf, &index), nullptr);

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  cell_xf.font_index = 1U;
  expect_diagnostic(fm_workbook_add_cell_xf(wb.handle, &cell_xf, &index), "font_index");

  cell_xf = fm_cell_xf_t{};
  cell_xf.style_xf_index = 1U;
  expect_diagnostic(fm_workbook_add_cell_xf(wb.handle, &cell_xf, &index), "style_xf_index");

  cell_xf = fm_cell_xf_t{};
  cell_xf.has_alignment = 1;
  cell_xf.alignment.has_text_rotation = 1;
  cell_xf.alignment.text_rotation = 181;
  expect_diagnostic(fm_workbook_add_cell_xf(wb.handle, &cell_xf, &index), "text_rotation");
}

TEST(FormulonCApiStyles, SetThenSaveLoadPreservesXfIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // Register the xf records the stamp below names. A `<c s="7">` against
  // a shorter `<cellXfs>` resolves to no style, so the reader falls back
  // to the default rather than handing back an index whose record
  // `fm_workbook_get_cell_xf_at` would then refuse to return.
  wb.handle->workbook().mutable_styles().cell_xfs.resize(8);
  // Distinct, referenced records, so a save keeps each at its own index.
  for (std::uint16_t xf = 1U; xf < 8U; ++xf) {
    wb.handle->workbook().mutable_styles().cell_xfs[xf].num_fmt_id = static_cast<std::uint16_t>(xf + 1U);
    EXPECT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 10U + xf, 0, xf), 0);
  }

  // Stamp xf_index = 7 on cell A1 and save.
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 3.14), 0);
  EXPECT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, 7), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  ASSERT_GT(saved.len, 0U);

  WorkbookGuard wb2;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &wb2.handle), 0);
  std::uint32_t xf = 0;
  EXPECT_EQ(GetCellXfIndex(wb2.handle, 0, 0, 0, &xf), 0);
  EXPECT_EQ(xf, 7U);
}

TEST(FormulonCApiStyles, AddCellXfDedupReturnsExistingIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font_index = 0;
  std::uint32_t fill_index = 0;
  std::uint32_t border_index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), &font_index), 0);
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  ASSERT_EQ(fm_workbook_add_border(wb.handle, record_arg(MakeThinBoxBorder()), &border_index), 0);

  fm_cell_xf_t xf{};
  xf.font_index = static_cast<uint32_t>(font_index);
  xf.fill_index = static_cast<uint32_t>(fill_index);
  xf.border_index = static_cast<uint32_t>(border_index);
  xf.num_fmt_id = 0;  // built-in General
  xf.alignment.horizontal = 1;
  xf.alignment.vertical = 2;
  xf.alignment.wrap_text = 1;

  std::uint32_t a = 0xFFFFFFFFU;
  std::uint32_t b = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &a), 0);
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &b), 0);
  EXPECT_EQ(a, b);
}

TEST(FormulonCApiStyles, AddCellXfDistinctReturnsNewIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font_index = 0;
  std::uint32_t fill_index = 0;
  std::uint32_t border_index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), &font_index), 0);
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  ASSERT_EQ(fm_workbook_add_border(wb.handle, record_arg(MakeThinBoxBorder()), &border_index), 0);

  fm_cell_xf_t xf{};
  xf.font_index = static_cast<uint32_t>(font_index);
  xf.fill_index = static_cast<uint32_t>(fill_index);
  xf.border_index = static_cast<uint32_t>(border_index);
  xf.num_fmt_id = 0;
  xf.alignment.horizontal = 1;
  xf.alignment.vertical = 2;
  xf.alignment.wrap_text = 1;

  xf.has_alignment = 1;
  xf.alignment.has_wrap_text = 1;

  std::uint32_t a = 0;
  std::uint32_t b = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &a), 0);
  // Flip wrap_text — distinct record.
  xf.alignment.wrap_text = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &b), 0);
  EXPECT_NE(a, b);
}

TEST(FormulonCApiStyles, AddCellXfGrowsTable) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font_index = 0;
  std::uint32_t fill_index = 0;
  std::uint32_t border_index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), &font_index), 0);
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  ASSERT_EQ(fm_workbook_add_border(wb.handle, record_arg(MakeThinBoxBorder()), &border_index), 0);
  std::size_t before = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &before), 0);
  fm_cell_xf_t xf{};
  xf.font_index = static_cast<uint32_t>(font_index);
  xf.fill_index = static_cast<uint32_t>(fill_index);
  xf.border_index = static_cast<uint32_t>(border_index);
  xf.num_fmt_id = 0;
  // Distinguish this record from the all-zero placeholder xf that
  // `ensure_default_cell_xf` seeds at index 0 so the caller's record is
  // guaranteed to land at a fresh index instead of deduping to it. The
  // presence flag is what makes the value part of the record.
  xf.has_alignment = 1;
  xf.alignment.wrap_text = 1;
  xf.alignment.has_wrap_text = 1;
  std::uint32_t idx = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &idx), 0);
  std::size_t after = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &after), 0);
  // Index 0 is the seeded default xf.
  EXPECT_EQ(before, 1U);
  EXPECT_EQ(after, 2U);
  EXPECT_EQ(idx, 1U);
}

TEST(FormulonCApiStyles, AddCellXfOnFreshWorkbookKeepsZeroAsDefault) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font_index = 0;
  std::uint32_t fill_index = 0;
  std::uint32_t border_index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), &font_index), 0);
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  ASSERT_EQ(fm_workbook_add_border(wb.handle, record_arg(MakeThinBoxBorder()), &border_index), 0);

  // A fresh workbook seeds Excel's reserved slots, so the caller's first
  // record lands after them: one default font, one empty border, and the
  // two fills (`none`, `gray125`) Excel always writes first.
  EXPECT_EQ(font_index, 1U);
  EXPECT_EQ(fill_index, 2U);
  EXPECT_EQ(border_index, 1U);

  fm_cell_xf_t xf{};
  xf.font_index = static_cast<uint32_t>(font_index);
  xf.fill_index = static_cast<uint32_t>(fill_index);
  xf.border_index = static_cast<uint32_t>(border_index);
  xf.num_fmt_id = 0;
  // Distinguish this record from the all-zero placeholder xf that
  // `ensure_default_cell_xf` seeds at index 0 so the caller's record is
  // guaranteed to land at a fresh index instead of deduping to it. The
  // presence flag is what makes the value part of the record.
  xf.has_alignment = 1;
  xf.alignment.wrap_text = 1;
  xf.alignment.has_wrap_text = 1;

  std::uint32_t xf_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &xf_index), 0);
  EXPECT_NE(xf_index, 0U);

  fm_cell_xf_t default_xf{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, 0, &default_xf), 0);
  EXPECT_EQ(default_xf.font_index, 0U);
  EXPECT_EQ(default_xf.fill_index, 0U);
  EXPECT_EQ(default_xf.border_index, 0U);
  EXPECT_EQ(default_xf.num_fmt_id, 0U);
  EXPECT_EQ(default_xf.alignment.wrap_text, 0);
}

TEST(FormulonCApiStyles, AddCellXfRejectsOutOfRangeIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // Empty styles table: any non-zero index is out of range.
  fm_cell_xf_t xf{};
  xf.font_index = 5;  // intentionally OOR
  xf.fill_index = 0;
  xf.border_index = 0;
  xf.num_fmt_id = 0;
  std::uint32_t idx = 0xFFFFFFFFU;
  EXPECT_NE(fm_workbook_add_cell_xf(wb.handle, &xf, &idx), 0);
}

TEST(FormulonCApiStyles, AddCellXfRejectsUnknownNumFmt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font_index = 0;
  std::uint32_t fill_index = 0;
  std::uint32_t border_index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), &font_index), 0);
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  ASSERT_EQ(fm_workbook_add_border(wb.handle, record_arg(MakeThinBoxBorder()), &border_index), 0);

  fm_cell_xf_t xf{};
  xf.font_index = static_cast<uint32_t>(font_index);
  xf.fill_index = static_cast<uint32_t>(fill_index);
  xf.border_index = static_cast<uint32_t>(border_index);
  xf.num_fmt_id = 200;  // not a registered custom and not a documented built-in
  std::uint32_t idx = 0xFFFFFFFFU;
  EXPECT_NE(fm_workbook_add_cell_xf(wb.handle, &xf, &idx), 0);
}

TEST(FormulonCApiStyles, AddNullArgumentRejected) {
  std::uint32_t idx = 0;
  std::uint32_t dxf_idx = 0;
  EXPECT_NE(fm_workbook_add_font(nullptr, record_arg(MakeArial()), &idx), 0);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_NE(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), nullptr), 0);
  uint32_t id = 0;
  EXPECT_NE(fm_workbook_add_number_format(nullptr, "General", &id), 0);
  EXPECT_NE(fm_workbook_add_number_format(wb.handle, "General", nullptr), 0);
  EXPECT_NE(fm_workbook_add_dxf(nullptr, record_arg(fm_dxf_t{}), &dxf_idx), 0);
  EXPECT_NE(fm_workbook_add_dxf(wb.handle, record_arg(fm_dxf_t{}), nullptr), 0);
}

TEST(FormulonCApiStyles, NullInputRecordRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_status_t kNull = FM_STATUS_BINDING_NULL_POINTER;
  std::uint32_t idx = 0;
  std::uint32_t xf_idx = 0;
  uint32_t argb = 0;
  int32_t resolution = 0;
  size_t merges_found = 0;
  EXPECT_EQ(fm_workbook_add_font(wb.handle, nullptr, &idx), kNull);
  EXPECT_EQ(fm_workbook_set_font(wb.handle, 0, nullptr), kNull);
  EXPECT_EQ(fm_workbook_set_default_font(wb.handle, nullptr), kNull);
  EXPECT_EQ(fm_workbook_add_fill(wb.handle, nullptr, &idx), kNull);
  EXPECT_EQ(fm_workbook_add_border(wb.handle, nullptr, &idx), kNull);
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, nullptr, &xf_idx), kNull);
  EXPECT_EQ(fm_workbook_add_cell_style_xf(wb.handle, nullptr, &xf_idx), kNull);
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, nullptr, &xf_idx), kNull);
  EXPECT_EQ(fm_workbook_resolve_color(wb.handle, nullptr, 0, &argb, &resolution), kNull);
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, nullptr, ignored_id()), kNull);
  fm_hyperlink_t hyperlink = FM_STRUCT_INIT(fm_hyperlink_t);
  const fm_cell_rect_t cell{0U, 0U, 0U, 0U};
  EXPECT_EQ(fm_sheet_set_hyperlink(nullptr, 0, &hyperlink), kNull);
  EXPECT_EQ(fm_sheet_set_hyperlink(wb.handle, 0, nullptr), kNull);
  EXPECT_EQ(fm_sheet_remove_hyperlink(nullptr, 0, &cell), kNull);
  EXPECT_EQ(fm_sheet_remove_hyperlink(wb.handle, 0, nullptr), kNull);
  EXPECT_EQ(fm_sheet_add_merge(wb.handle, 0, nullptr, nullptr), kNull);
  EXPECT_EQ(fm_sheet_remove_merge(wb.handle, 0, nullptr), kNull);
  EXPECT_EQ(fm_sheet_get_merges_in_range(wb.handle, 0, nullptr, nullptr, 0, &merges_found), kNull);
  EXPECT_EQ(fm_sheet_add_validation(wb.handle, 0, nullptr, ignored_id()), kNull);
}

namespace {

// A record that sets every apply flag, quotePrefix and an explicit
// `<protection>` child whose values differ from the schema defaults.
fm_cell_xf_t MakeFlaggedXf() {
  fm_cell_xf_t xf{};
  xf.apply_number_format = FM_TRISTATE_TRUE;
  xf.apply_font = FM_TRISTATE_TRUE;
  xf.apply_fill = FM_TRISTATE_TRUE;
  xf.apply_border = FM_TRISTATE_TRUE;
  xf.apply_alignment = FM_TRISTATE_TRUE;
  xf.apply_protection = FM_TRISTATE_TRUE;
  xf.quote_prefix = 1;
  xf.has_protection = 1;
  xf.protection = {1, 0, 1, 1};
  return xf;
}

void ExpectFlagged(const fm_cell_xf_t& xf) {
  EXPECT_EQ(xf.apply_number_format, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.apply_font, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.apply_fill, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.apply_border, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.apply_alignment, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.apply_protection, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.quote_prefix, 1);
  EXPECT_EQ(xf.has_protection, 1);
  EXPECT_EQ(xf.protection.has_locked, 1);
  EXPECT_EQ(xf.protection.locked, 0);
  EXPECT_EQ(xf.protection.has_hidden, 1);
  EXPECT_EQ(xf.protection.hidden, 1);
}

// What a reload reads for a `MakeFlaggedXf` record saved under the default style: a save writes an
// apply flag exactly when its group differs from the parent style xf, so only protection keeps one.
void ExpectSavedUnderDefaultStyle(const fm_cell_xf_t& xf) {
  EXPECT_EQ(xf.apply_number_format, FM_TRISTATE_FALSE);
  EXPECT_EQ(xf.apply_font, FM_TRISTATE_FALSE);
  EXPECT_EQ(xf.apply_fill, FM_TRISTATE_FALSE);
  EXPECT_EQ(xf.apply_border, FM_TRISTATE_FALSE);
  EXPECT_EQ(xf.apply_alignment, FM_TRISTATE_FALSE);
  EXPECT_EQ(xf.apply_protection, FM_TRISTATE_TRUE);
  EXPECT_EQ(xf.quote_prefix, 1);
  EXPECT_EQ(xf.has_protection, 1);
  EXPECT_EQ(xf.protection.has_locked, 1);
  EXPECT_EQ(xf.protection.locked, 0);
  EXPECT_EQ(xf.protection.has_hidden, 1);
  EXPECT_EQ(xf.protection.hidden, 1);
}

}  // namespace

TEST(FormulonCApiStyles, XfApplyFlagsAreWrittenAgainstTheParentStyle) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t xf_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, record_arg(MakeFlaggedXf()), &xf_index), 0);
  ASSERT_NE(xf_index, 0U);
  std::uint32_t style_xf_id = 0;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, record_arg(MakeFlaggedXf()), &style_xf_id), 0);
  // A save writes a named-style xf only when a style names it or a used cell xf inherits from it.
  fm_cell_style_t flagged{};
  flagged.name = "Flagged";
  flagged.style_xf_index = style_xf_id;
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &flagged), 0);

  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, xf_index, &got), 0);
  ExpectFlagged(got);

  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, xf_index), 0);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  EXPECT_NE(styles_xml.find("xfId=\"0\" applyProtection=\"1\" quotePrefix=\"1\""), std::string::npos) << styles_xml;
  EXPECT_EQ(styles_xml.find("applyFont=\"1\""), std::string::npos) << styles_xml;
  EXPECT_NE(styles_xml.find("<protection locked=\"0\" hidden=\"1\"/>"), std::string::npos) << styles_xml;

  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  std::uint32_t reloaded_index = 0;
  ASSERT_EQ(GetCellXfIndex(reloaded.handle, 0, 0, 0, &reloaded_index), 0);
  fm_cell_xf_t after{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(reloaded.handle, reloaded_index, &after), 0);
  ExpectSavedUnderDefaultStyle(after);
  fm_cell_xf_t style_after{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(reloaded.handle, style_xf_id, &style_after), 0);
  // A style xf writes apply flags only for excluded groups, so an all-included one keeps every group.
  EXPECT_EQ(style_after.apply_number_format, FM_TRISTATE_TRUE);
  EXPECT_EQ(style_after.apply_font, FM_TRISTATE_TRUE);
  EXPECT_EQ(style_after.apply_fill, FM_TRISTATE_TRUE);
  EXPECT_EQ(style_after.apply_border, FM_TRISTATE_TRUE);
  EXPECT_EQ(style_after.apply_alignment, FM_TRISTATE_TRUE);
  EXPECT_EQ(style_after.apply_protection, FM_TRISTATE_TRUE);
  EXPECT_EQ(style_after.has_protection, 1);
  EXPECT_EQ(style_after.protection.locked, 0);
  EXPECT_EQ(style_after.protection.hidden, 1);
}

TEST(FormulonCApiStyles, XfProtectionDistinguishesDedup) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t locked{};
  locked.has_protection = 1;
  locked.protection.has_locked = 1;
  locked.protection.locked = 1;
  fm_cell_xf_t unlocked = locked;
  unlocked.protection.locked = 0;
  std::uint32_t a = 0;
  std::uint32_t b = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &locked, &a), 0);
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &unlocked, &b), 0);
  EXPECT_NE(a, b);

  // Without the child, `protection` is ignored: the record
  // deduplicates with the default XF and reads back no protection.
  fm_cell_xf_t absent{};
  absent.protection = {1, 0, 1, 1};
  std::uint32_t c = 99;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &absent, &c), 0);
  EXPECT_EQ(c, 0U);
  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, c, &got), 0);
  EXPECT_EQ(got.has_protection, 0);
  EXPECT_EQ(got.protection.has_locked, 0);
  EXPECT_EQ(got.protection.has_hidden, 0);
}

TEST(FormulonCApiStyles, ResetXfIndexRestoresColumnInheritance) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  wb.handle->workbook().mutable_styles().cell_xfs.resize(3);
  ASSERT_EQ(fm_sheet_set_column_xf_index(wb.handle, 0, 0, 0, 1), 0);

  fm_effective_style_info_t style = FM_STRUCT_INIT(fm_effective_style_info_t);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, 2), 0);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 0, 0, &style), 0);
  EXPECT_EQ(style.source, 0);
  EXPECT_EQ(style.xf_index, 2U);

  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 0, 0), 0);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 0, 0, &style), 0);
  EXPECT_EQ(style.source, 2);
  EXPECT_EQ(style.xf_index, 1U);

  // A direct Normal assignment is not the same state as a cleared one.
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, 0), 0);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 0, 0, &style), 0);
  EXPECT_EQ(style.source, 0);
  EXPECT_EQ(style.xf_index, 0U);

  // The cleared cell follows a later column restyle.
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 0, 0), 0);
  ASSERT_EQ(fm_sheet_set_column_xf_index(wb.handle, 0, 0, 0, 2), 0);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 0, 0, &style), 0);
  EXPECT_EQ(style.source, 2);
  EXPECT_EQ(style.xf_index, 2U);
}

TEST(FormulonCApiStyles, ResetXfIndexRestoresRowAndDefaultInheritance) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  wb.handle->workbook().mutable_styles().cell_xfs.resize(3);
  ASSERT_EQ(fm_sheet_set_row_xf_index(wb.handle, 0, 4, 4, 1), 0);
  fm_effective_style_info_t style = FM_STRUCT_INIT(fm_effective_style_info_t);

  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 4, 3, 2), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 4, 3), 0);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 4, 3, &style), 0);
  EXPECT_EQ(style.source, 1);
  EXPECT_EQ(style.xf_index, 1U);

  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 7, 3, 2), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 7, 3), 0);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 7, 3, &style), 0);
  EXPECT_EQ(style.source, 3);
  EXPECT_EQ(style.xf_index, 0U);
}

TEST(FormulonCApiStyles, ResetXfIndexKeepsValueAndFormula) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  wb.handle->workbook().mutable_styles().cell_xfs.resize(3);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1*2"), 0);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, 2), 0);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 1, 2), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 0, 0), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 0, 1), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  const formulon::Sheet& sheet = wb.handle->workbook().sheet(0);
  ASSERT_NE(sheet.cell_at(0, 0), nullptr);
  EXPECT_EQ(sheet.cell_at(0, 0)->cached_value.as_number(), 5.0);
  ASSERT_NE(sheet.cell_at(0, 1), nullptr);
  EXPECT_EQ(sheet.cell_at(0, 1)->formula_text, "=A1*2");
  EXPECT_EQ(sheet.cell_at(0, 1)->cached_value.as_number(), 10.0);
  // A value cell owns its style, so a cleared one is a cell-sourced Normal.
  fm_effective_style_info_t style = FM_STRUCT_INIT(fm_effective_style_info_t);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 0, 0, &style), 0);
  EXPECT_EQ(style.source, 0);
  EXPECT_EQ(style.xf_index, 0U);
}

TEST(FormulonCApiStyles, ResetXfIndexOnAbsentCellIsNoOp) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 9, 9), 0);
  EXPECT_EQ(wb.handle->workbook().sheet(0).cell_at(9, 9), nullptr);
}

TEST(FormulonCApiStyles, ResetXfIndexRejectsBadArguments) {
  EXPECT_EQ(fm_sheet_reset_cell_xf_index(nullptr, 0, 0, 0),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const auto invalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 99, 0, 0), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, formulon::Sheet::kMaxRows, 0), invalid);
}

TEST(FormulonCApiStyles, ResetCellKeepsInheritanceAcrossSaveLoad) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  wb.handle->workbook().mutable_styles().cell_xfs.resize(3);
  // Distinct records, so a save keeps each at its own index.
  for (std::uint16_t xf = 1U; xf < 3U; ++xf) {
    wb.handle->workbook().mutable_styles().cell_xfs[xf].num_fmt_id = static_cast<std::uint16_t>(xf + 1U);
  }
  ASSERT_EQ(fm_sheet_set_column_xf_index(wb.handle, 0, 0, 0, 1), 0);
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, 2), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb.handle, 0, 0, 0), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  fm_effective_style_info_t style = FM_STRUCT_INIT(fm_effective_style_info_t);
  ASSERT_EQ(fm_sheet_get_effective_style(reloaded.handle, 0, 0, 0, &style), 0);
  EXPECT_EQ(style.source, 2);
  EXPECT_EQ(style.xf_index, 1U);
}

TEST(FormulonCApiStyles, AddCellXfDoesNotReuseARecordWithUnmodelledAttributes) {
  // A loaded record that differs from the request only in an attribute the
  // model does not represent must not be handed back as a match.
  for (const bool pivot_button : {true, false}) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    auto& xfs = wb.handle->workbook().mutable_styles().cell_xfs;
    formulon::CellXf loaded = xfs[0];
    loaded.num_fmt_id = 2U;
    loaded.apply_number_format = true;
    loaded.extra_attrs = pivot_button ? " pivotButton=\"1\"" : "";
    xfs.push_back(loaded);
    fm_cell_xf_t request{};
    ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, 1U, &request), 0);
    std::uint32_t index = 99U;
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &request, &index), 0) << fm_get_last_error_message();
    if (pivot_button) {
      EXPECT_EQ(index, 2U);
      EXPECT_TRUE(xfs[index].extra_attrs.empty());
    } else {
      EXPECT_EQ(index, 1U);
    }
  }
}

TEST(FormulonCApiStyles, SetCellXfOverwritesTheSlotInPlace) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t fill_index = 0;
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  fm_cell_xf_t xf{};
  xf.fill_index = static_cast<uint32_t>(fill_index);
  std::uint32_t xf_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &xf_index), 0);
  std::size_t count_before = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &count_before), 0);

  fm_cell_xf_t read{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, xf_index, &read), 0);
  read.has_alignment = 1;
  read.alignment.has_wrap_text = 1;
  read.alignment.wrap_text = 1;
  ASSERT_EQ(fm_workbook_set_cell_xf(wb.handle, xf_index, &read), 0) << fm_get_last_error_message();

  fm_cell_xf_t after{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, xf_index, &after), 0);
  EXPECT_EQ(after.alignment.wrap_text, 1);
  EXPECT_EQ(after.fill_index, static_cast<uint32_t>(fill_index));
  std::size_t count_after = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &count_after), 0);
  EXPECT_EQ(count_after, count_before);

  EXPECT_EQ(fm_workbook_set_cell_xf(wb.handle, static_cast<uint32_t>(count_after), &read),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  read.fill_index = 0xFFFFU;
  EXPECT_EQ(fm_workbook_set_cell_xf(wb.handle, xf_index, &read), FM_STATUS_INDEX_OUT_OF_RANGE);
}

TEST(FormulonCApiCellStyleXfSet, RoundTripsGetSet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font_index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, record_arg(MakeArial()), &font_index), 0);
  fm_cell_xf_t base{};
  std::uint32_t xf_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &base, &xf_index), 0) << fm_get_last_error_message();
  std::size_t count_before = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &count_before), 0);

  fm_cell_xf_t record{};
  record.font_index = font_index;
  record.num_fmt_id = 14U;
  record.apply_font = FM_TRISTATE_TRUE;
  ASSERT_EQ(fm_workbook_set_cell_style_xf(wb.handle, xf_index, &record), 0) << fm_get_last_error_message();

  fm_cell_xf_t read{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, xf_index, &read), 0);
  EXPECT_EQ(read.font_index, font_index);
  EXPECT_EQ(read.num_fmt_id, 14U);
  EXPECT_EQ(read.apply_font, FM_TRISTATE_TRUE);
  std::size_t count_after = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &count_after), 0);
  EXPECT_EQ(count_after, count_before);
}

namespace {

void ExpectApplyFlags(const fm_cell_xf_t& xf, std::int32_t fill, std::int32_t others) {
  EXPECT_EQ(xf.apply_number_format, others);
  EXPECT_EQ(xf.apply_font, others);
  EXPECT_EQ(xf.apply_fill, fill);
  EXPECT_EQ(xf.apply_border, others);
  EXPECT_EQ(xf.apply_alignment, others);
  EXPECT_EQ(xf.apply_protection, others);
}

}  // namespace

TEST(FormulonCApiStyleApplyFlags, DefaultIncludesEveryGroupOnAStyleXf) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t record{};
  record.num_fmt_id = 2U;
  std::uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &record, &index), 0) << fm_get_last_error_message();
  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, index, &got), 0);
  ExpectApplyFlags(got, FM_TRISTATE_TRUE, FM_TRISTATE_TRUE);

  record.apply_fill = FM_TRISTATE_FALSE;
  std::uint32_t without_fill = 0;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &record, &without_fill), 0) << fm_get_last_error_message();
  EXPECT_NE(without_fill, index);
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, without_fill, &got), 0);
  ExpectApplyFlags(got, FM_TRISTATE_FALSE, FM_TRISTATE_TRUE);
}

TEST(FormulonCApiStyleApplyFlags, DefaultAppliesNoGroupOnACellXf) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t record{};
  record.num_fmt_id = 2U;
  std::uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &index), 0) << fm_get_last_error_message();
  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, index, &got), 0);
  ExpectApplyFlags(got, FM_TRISTATE_FALSE, FM_TRISTATE_FALSE);
}

TEST(FormulonCApiStyleApplyFlags, ValuesOutsideTheTristateAreRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_xf_t plain{};
  std::uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &plain, &index), 0);
  for (const std::int32_t bad : {-1, 3}) {
    SCOPED_TRACE(bad);
    fm_cell_xf_t record{};
    record.apply_font = bad;
    std::uint32_t out = 99U;
    EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &out), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(fm_workbook_set_cell_xf(wb.handle, index, &record), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &record, &out), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(fm_workbook_set_cell_style_xf(wb.handle, 0U, &record), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(out, 99U);
  }
}

TEST(FormulonCApiCellStyleXfSet, PastEndIsIndexOutOfRange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &count), 0);
  const fm_cell_xf_t record{};
  EXPECT_EQ(fm_workbook_set_cell_style_xf(wb.handle, static_cast<std::uint32_t>(count), &record),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_cell_style_xf(wb.handle, 0U, nullptr), FM_STATUS_BINDING_NULL_POINTER);
}

TEST(FormulonCApiStyleIndexWidth, FontFillBorderIndicesAreUint32) {
  static_assert(std::is_same_v<decltype(&fm_workbook_add_font),
                               fm_status_t (*)(fm_workbook_t*, const fm_font_t*, std::uint32_t*)>);
  static_assert(std::is_same_v<decltype(&fm_workbook_add_fill),
                               fm_status_t (*)(fm_workbook_t*, const fm_fill_t*, std::uint32_t*)>);
  static_assert(std::is_same_v<decltype(&fm_workbook_add_border),
                               fm_status_t (*)(fm_workbook_t*, const fm_border_t*, std::uint32_t*)>);
  static_assert(std::is_same_v<decltype(&fm_workbook_get_font_at),
                               fm_status_t (*)(const fm_workbook_t*, std::uint32_t, fm_font_t*)>);
  static_assert(std::is_same_v<decltype(&fm_workbook_set_border),
                               fm_status_t (*)(fm_workbook_t*, std::uint32_t, const fm_border_t*)>);
  static_assert(std::is_same_v<decltype(fm_cell_xf_t::num_fmt_id), std::uint32_t>);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t fill_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_fill(wb.handle, record_arg(MakeRedFill()), &fill_index), 0);
  fm_fill_t read{};
  EXPECT_EQ(fm_workbook_get_fill_at(wb.handle, fill_index, &read), 0);
}

TEST(FormulonCApiStyleIndexWidth, NumFmtIdAboveUint16IsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t xf{};
  // 65536 would truncate to the built-in General id 0.
  xf.num_fmt_id = 65536U;
  std::uint32_t index = 0xFFFFFFFFU;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(index, 0xFFFFFFFFU);
  EXPECT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT);
}
