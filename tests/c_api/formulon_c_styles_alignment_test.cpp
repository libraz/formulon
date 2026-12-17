// Stable C ABI alignment and presence-flag tests.

#include "formulon_c_styles_test_helpers.h"

TEST(FormulonCApiStyles, CellXfAlignmentEnumsValidateRangesBeforeMutation) {
  const fm_status_t kInvalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  const auto expect_rejected = [](fm_status_t status, fm_status_t expected, const char* field) {
    EXPECT_EQ(status, expected);
    const std::string message = fm_get_last_error_message();
    EXPECT_FALSE(message.empty());
    EXPECT_EQ(message.find("fm_"), std::string::npos) << message;
    EXPECT_NE(std::string(fm_get_last_error_context()).find(field), std::string::npos) << fm_get_last_error_context();
  };

  // The upper boundary of each ordinal is accepted.
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_xf_t record{};
    record.has_alignment = 1;
    record.alignment.horizontal = 7;  // distributed
    record.alignment.has_horizontal = 1;
    record.alignment.vertical = 4;  // distributed
    record.alignment.has_vertical = 1;
    std::uint32_t index = 0;
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &index), 0);
  }

  // The presence flag decides whether a value is read at all, so an
  // out-of-range ordinal on an omitted attribute is ignored rather than
  // rejected: the record it describes has no such attribute to be invalid.
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_xf_t record{};
    record.alignment.horizontal = 8;
    record.alignment.vertical = 5;
    std::uint32_t index = 0xAABBCCDDU;
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &index), 0);
    EXPECT_NE(index, 0xAABBCCDDU);
    fm_cell_xf_t got{};
    ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, index, &got), 0);
    EXPECT_EQ(got.alignment.horizontal, 0);
    EXPECT_EQ(got.alignment.vertical, 2);
  }

  // Every add shape validates before it creates default roots or changes the
  // output index. Keep each case isolated so the size checks cover all paths.
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_xf_t record{};
    record.has_alignment = 1;
    record.alignment.horizontal = 8;
    record.alignment.has_horizontal = 1;
    std::uint32_t index = 0xAABBCCDDU;
    const std::size_t before = wb.handle->workbook().styles().cell_xfs.size();
    expect_rejected(fm_workbook_add_cell_xf(wb.handle, &record, &index), kInvalid, "horizontal");
    EXPECT_EQ(index, 0xAABBCCDDU);
    EXPECT_EQ(wb.handle->workbook().styles().cell_xfs.size(), before);
  }
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_xf_t record{};
    record.has_alignment = 1;
    record.alignment.vertical = 5;
    record.alignment.has_vertical = 1;
    std::uint32_t index = 0xAABBCCDDU;
    const std::size_t before = wb.handle->workbook().styles().cell_style_xfs.size();
    expect_rejected(fm_workbook_add_cell_style_xf(wb.handle, &record, &index), kInvalid, "vertical");
    EXPECT_EQ(index, 0xAABBCCDDU);
    EXPECT_EQ(wb.handle->workbook().styles().cell_style_xfs.size(), before);
  }
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_xf_t record{};
    record.has_alignment = 1;
    record.alignment.horizontal = 8;
    record.alignment.has_horizontal = 1;
    uint32_t indices[] = {0xAABBCCDDU};
    fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
    batch.cell_xfs = &record;
    batch.cell_xf_count = 1U;
    batch.cell_xf_indices = indices;
    const std::size_t before = wb.handle->workbook().styles().cell_xfs.size();
    expect_rejected(fm_workbook_add_batch(wb.handle, &batch), kInvalid, "horizontal");
    EXPECT_EQ(indices[0], 0xAABBCCDDU);
    EXPECT_EQ(wb.handle->workbook().styles().cell_xfs.size(), before);
  }
  // A batch record naming a `<cellStyleXfs>` entry that does not exist is
  // rejected rather than emitted as a dangling `xfId`.
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_xf_t record{};
    record.style_xf_index = 3U;
    uint32_t indices[] = {0xAABBCCDDU};
    fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
    batch.cell_xfs = &record;
    batch.cell_xf_count = 1U;
    batch.cell_xf_indices = indices;
    expect_rejected(fm_workbook_add_batch(wb.handle, &batch), FM_STATUS_INDEX_OUT_OF_RANGE, "style_xf_index");
    EXPECT_EQ(indices[0], 0xAABBCCDDU);
  }
}

TEST(FormulonCApiStyles, AddBatchEmitsAlignmentOnlyForFlaggedAttributes) {
  const auto batch_xf_alignment = [](const fm_cell_xf_t& record) {
    WorkbookGuard wb;
    EXPECT_EQ(fm_workbook_create_default(&wb.handle), 0);
    uint32_t xf_indices[] = {0xDEADBEEFU};
    fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
    batch.cell_xfs = &record;
    batch.cell_xf_count = 1U;
    batch.cell_xf_indices = xf_indices;
    EXPECT_EQ(fm_workbook_add_batch(wb.handle, &batch), 0) << fm_get_last_error_message();
    fm_cell_xf_t got{};
    EXPECT_EQ(fm_workbook_get_cell_xf_at(wb.handle, xf_indices[0], &got), 0);
    return got;
  };

  // The pre-collapse caller shape: a value with no presence flag.
  fm_cell_xf_t inferred{};
  inferred.alignment.horizontal = 3;  // center-continuous
  const fm_cell_xf_t without_flag = batch_xf_alignment(inferred);
  EXPECT_EQ(without_flag.has_alignment, 0);
  EXPECT_EQ(without_flag.alignment.has_horizontal, 0);
  EXPECT_EQ(without_flag.alignment.horizontal, 0);

  // The same value, now declared present, is the post-collapse spelling.
  fm_cell_xf_t flagged{};
  flagged.has_alignment = 1;
  flagged.alignment.horizontal = 3;
  flagged.alignment.has_horizontal = 1;
  const fm_cell_xf_t with_flag = batch_xf_alignment(flagged);
  EXPECT_EQ(with_flag.has_alignment, 1);
  EXPECT_EQ(with_flag.alignment.has_horizontal, 1);
  EXPECT_EQ(with_flag.alignment.horizontal, 3);
}

TEST(FormulonCApiStyles, ZeroInitializedCellXfUsesDefaultAlignment) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_xf_t record{};
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &index), 0);
  EXPECT_EQ(index, 0U);

  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, index, &got), 0);
  EXPECT_EQ(got.alignment.horizontal, 0);
  EXPECT_EQ(got.alignment.vertical, 2);
  EXPECT_EQ(got.alignment.wrap_text, 0);
  EXPECT_EQ(got.alignment.justify_last_line, 0);
  EXPECT_EQ(got.has_alignment, 0);
  EXPECT_EQ(got.alignment.has_horizontal, 0);
  EXPECT_EQ(got.alignment.has_vertical, 0);
  EXPECT_EQ(got.alignment.has_wrap_text, 0);
  EXPECT_EQ(got.alignment.has_justify_last_line, 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  const std::size_t cell_xfs_begin = styles_xml.find("<cellXfs");
  const std::size_t cell_xfs_end = styles_xml.find("</cellXfs>", cell_xfs_begin);
  ASSERT_NE(cell_xfs_begin, std::string::npos);
  ASSERT_NE(cell_xfs_end, std::string::npos);
  EXPECT_EQ(styles_xml.substr(cell_xfs_begin, cell_xfs_end - cell_xfs_begin).find("<alignment"), std::string::npos);
}

TEST(FormulonCApiStyles, CellXfIgnoresPoisonForOmittedAlignmentAttributes) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_xf_t poison{};
  poison.alignment.horizontal = 0xFFU;
  poison.alignment.vertical = 0xFFU;
  poison.alignment.wrap_text = 7;
  poison.alignment.justify_last_line = 9;

  std::uint32_t omitted_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &poison, &omitted_index), 0);
  EXPECT_EQ(omitted_index, 0U);

  poison.has_alignment = 1;
  std::uint32_t explicit_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &poison, &explicit_index), 0);

  fm_cell_xf_t empty{};
  empty.has_alignment = 1;
  std::uint32_t empty_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &empty, &empty_index), 0);
  EXPECT_EQ(empty_index, explicit_index);

  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, explicit_index, &got), 0);
  EXPECT_EQ(got.alignment.horizontal, 0);
  EXPECT_EQ(got.alignment.vertical, 2);
  EXPECT_EQ(got.alignment.wrap_text, 0);
  EXPECT_EQ(got.alignment.justify_last_line, 0);
  EXPECT_EQ(got.has_alignment, 1);
  EXPECT_EQ(got.alignment.has_horizontal, 0);
  EXPECT_EQ(got.alignment.has_vertical, 0);
  EXPECT_EQ(got.alignment.has_wrap_text, 0);
  EXPECT_EQ(got.alignment.has_justify_last_line, 0);

  // A save drops unreferenced cell xfs.
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0U, 0U, explicit_index), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  const std::size_t cell_xfs_begin = styles_xml.find("<cellXfs");
  const std::size_t cell_xfs_end = styles_xml.find("</cellXfs>", cell_xfs_begin);
  ASSERT_NE(cell_xfs_begin, std::string::npos);
  ASSERT_NE(cell_xfs_end, std::string::npos);
  const std::string cell_xfs = styles_xml.substr(cell_xfs_begin, cell_xfs_end - cell_xfs_begin);
  EXPECT_NE(cell_xfs.find("<alignment/>"), std::string::npos);
}

TEST(FormulonCApiStyles, CellXfExplicitTopAlignmentRemainsPresent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_xf_t record{};
  record.has_alignment = 1;
  record.alignment.vertical = 0;  // top
  record.alignment.has_vertical = 1;
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &index), 0);

  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, index, &got), 0);
  EXPECT_EQ(got.alignment.vertical, 0);
  EXPECT_EQ(got.alignment.has_vertical, 1);

  // A save drops unreferenced cell xfs.
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0U, 0U, index), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  const std::size_t cell_xfs_begin = styles_xml.find("<cellXfs");
  const std::size_t cell_xfs_end = styles_xml.find("</cellXfs>", cell_xfs_begin);
  ASSERT_NE(cell_xfs_begin, std::string::npos);
  ASSERT_NE(cell_xfs_end, std::string::npos);
  EXPECT_NE(styles_xml.substr(cell_xfs_begin, cell_xfs_end - cell_xfs_begin).find("<alignment vertical=\"top\"/>"),
            std::string::npos);
}

TEST(FormulonCApiStyles, ZeroInitializedCellStyleXfUsesDefaultAlignment) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_xf_t record{};
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &record, &index), 0);

  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, index, &got), 0);
  EXPECT_EQ(got.alignment.horizontal, 0);
  EXPECT_EQ(got.alignment.vertical, 2);
  EXPECT_EQ(got.alignment.wrap_text, 0);
  EXPECT_EQ(got.alignment.justify_last_line, 0);
  EXPECT_EQ(got.has_alignment, 0);
  EXPECT_EQ(got.alignment.has_vertical, 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  const std::size_t style_xfs_begin = styles_xml.find("<cellStyleXfs");
  const std::size_t style_xfs_end = styles_xml.find("</cellStyleXfs>", style_xfs_begin);
  ASSERT_NE(style_xfs_begin, std::string::npos);
  ASSERT_NE(style_xfs_end, std::string::npos);
  EXPECT_EQ(styles_xml.substr(style_xfs_begin, style_xfs_end - style_xfs_begin).find("<alignment"), std::string::npos);
}

TEST(FormulonCApiStyles, CellXfVerticalAlignZeroIsExplicitTopOnlyWithItsPresenceFlag) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // Without the presence flag, `vertical` is not read at all: the record
  // describes an omitted attribute and canonicalizes to the model default.
  fm_cell_xf_t omitted{};
  omitted.alignment.vertical = 0;  // top
  std::uint32_t omitted_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &omitted, &omitted_index), 0);
  fm_cell_xf_t got_omitted{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, omitted_index, &got_omitted), 0);
  EXPECT_EQ(got_omitted.alignment.vertical, 2);  // bottom
  EXPECT_EQ(got_omitted.alignment.has_vertical, 0);

  fm_cell_xf_t explicit_top{};
  explicit_top.has_alignment = 1;
  explicit_top.alignment.vertical = 0;  // top
  explicit_top.alignment.has_vertical = 1;
  std::uint32_t explicit_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &explicit_top, &explicit_index), 0);
  EXPECT_NE(explicit_index, omitted_index);

  fm_cell_xf_t got_explicit{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, explicit_index, &got_explicit), 0);
  EXPECT_EQ(got_explicit.alignment.vertical, 0);
  EXPECT_EQ(got_explicit.alignment.has_vertical, 1);

  // A save drops unreferenced cell xfs.
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0U, 0U, explicit_index), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  const std::size_t cell_xfs_begin = styles_xml.find("<cellXfs");
  const std::size_t cell_xfs_end = styles_xml.find("</cellXfs>", cell_xfs_begin);
  ASSERT_NE(cell_xfs_begin, std::string::npos);
  ASSERT_NE(cell_xfs_end, std::string::npos);
  EXPECT_NE(styles_xml.substr(cell_xfs_begin, cell_xfs_end - cell_xfs_begin).find("<alignment vertical=\"top\"/>"),
            std::string::npos);
}

TEST(FormulonCApiStyles, CellXfPreservesOptionalAlignmentAndPresence) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_xf_t xf{};
  xf.alignment.vertical = 2;
  xf.alignment.justify_last_line = 1;
  xf.style_xf_index = 0;
  xf.has_alignment = 1;
  xf.alignment.has_text_rotation = 1;
  xf.alignment.text_rotation = 255;
  xf.alignment.has_indent = 1;
  xf.alignment.indent = 7;
  xf.alignment.has_relative_indent = 1;
  xf.alignment.relative_indent = -3;
  xf.alignment.has_shrink_to_fit = 1;
  xf.alignment.shrink_to_fit = 0;
  xf.alignment.has_reading_order = 1;
  xf.alignment.reading_order = 2;
  xf.alignment.has_horizontal = 1;
  xf.alignment.has_vertical = 1;
  xf.alignment.has_wrap_text = 1;
  xf.alignment.has_justify_last_line = 1;

  std::uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), 0);
  std::uint32_t duplicate = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &duplicate), 0);
  EXPECT_EQ(duplicate, index);

  fm_cell_xf_t reread{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, index, &reread), 0);
  EXPECT_EQ(reread.alignment.justify_last_line, 1);
  EXPECT_EQ(reread.style_xf_index, 0U);
  EXPECT_EQ(reread.has_alignment, 1);
  EXPECT_EQ(reread.alignment.has_text_rotation, 1);
  EXPECT_EQ(reread.alignment.text_rotation, 255);
  EXPECT_EQ(reread.alignment.has_indent, 1);
  EXPECT_EQ(reread.alignment.indent, 7);
  EXPECT_EQ(reread.alignment.has_relative_indent, 1);
  EXPECT_EQ(reread.alignment.relative_indent, -3);
  EXPECT_EQ(reread.alignment.has_shrink_to_fit, 1);
  EXPECT_EQ(reread.alignment.shrink_to_fit, 0);
  EXPECT_EQ(reread.alignment.has_reading_order, 1);
  EXPECT_EQ(reread.alignment.reading_order, 2U);
  EXPECT_EQ(reread.alignment.has_horizontal, 1);
  EXPECT_EQ(reread.alignment.has_vertical, 1);
  EXPECT_EQ(reread.alignment.has_wrap_text, 1);
  EXPECT_EQ(reread.alignment.has_justify_last_line, 1);

  // Presence is part of the dedup key: explicit zero / false differs from
  // an omitted attribute even when the effective value is the same.
  fm_cell_xf_t absent = xf;
  absent.alignment.has_text_rotation = 0;
  absent.alignment.has_indent = 0;
  absent.alignment.has_relative_indent = 0;
  absent.alignment.has_shrink_to_fit = 0;
  absent.alignment.has_reading_order = 0;
  std::uint32_t absent_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &absent, &absent_index), 0);
  EXPECT_NE(absent_index, index);
}

TEST(FormulonCApiStyles, CellXfRejectsInvalidExcelAlignmentRanges) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t xf{};
  std::uint32_t index = 0;

  xf.has_alignment = 1;
  xf.alignment.has_text_rotation = 1;
  for (const std::int32_t rotation : {181, 254, 256, -1, INT32_MIN}) {
    xf.alignment.text_rotation = rotation;
    EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT) << rotation;
  }
  xf.alignment.text_rotation = 255;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), 0);

  xf.alignment.has_text_rotation = 0;
  xf.alignment.has_indent = 1;
  for (const std::int32_t indent : {256, -1, INT32_MIN}) {
    xf.alignment.indent = indent;
    EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT) << indent;
  }
  xf.alignment.indent = 255;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), 0);

  xf.alignment.has_indent = 0;
  xf.alignment.has_reading_order = 1;
  xf.alignment.reading_order = 3;
  EXPECT_NE(fm_workbook_add_cell_xf(wb.handle, &xf, &index), 0);
}

TEST(FormulonCApiStyles, CellXfPresenceFlagsDistinguishExplicitDefaults) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_xf_t explicit_defaults{};
  explicit_defaults.alignment.vertical = 2;
  explicit_defaults.has_alignment = 1;
  explicit_defaults.alignment.has_horizontal = 1;
  explicit_defaults.alignment.has_vertical = 1;
  explicit_defaults.alignment.has_wrap_text = 1;
  explicit_defaults.alignment.has_justify_last_line = 1;
  std::uint32_t explicit_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &explicit_defaults, &explicit_index), 0);

  fm_cell_xf_t omitted_defaults = explicit_defaults;
  omitted_defaults.alignment.has_horizontal = 0;
  omitted_defaults.alignment.has_vertical = 0;
  omitted_defaults.alignment.has_wrap_text = 0;
  omitted_defaults.alignment.has_justify_last_line = 0;
  std::uint32_t omitted_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &omitted_defaults, &omitted_index), 0);
  EXPECT_NE(explicit_index, omitted_index);

  fm_cell_xf_t reread{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, explicit_index, &reread), 0);
  EXPECT_EQ(reread.alignment.has_horizontal, 1);
  EXPECT_EQ(reread.alignment.has_vertical, 1);
  EXPECT_EQ(reread.alignment.has_wrap_text, 1);
  EXPECT_EQ(reread.alignment.has_justify_last_line, 1);
}

TEST(FormulonCApiStyles, CellStyleXfRoundTripsOptionalAlignment) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t style{};
  style.has_alignment = 1;
  style.alignment.has_text_rotation = 1;
  style.alignment.text_rotation = 0;
  style.alignment.has_relative_indent = 1;
  style.alignment.relative_indent = -2;
  style.alignment.has_shrink_to_fit = 1;
  style.alignment.shrink_to_fit = false;
  std::uint32_t style_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &style, &style_index), 0);

  fm_cell_xf_t reread{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, style_index, &reread), 0);
  EXPECT_EQ(reread.alignment.has_text_rotation, 1);
  EXPECT_EQ(reread.alignment.text_rotation, 0);
  EXPECT_EQ(reread.alignment.has_relative_indent, 1);
  EXPECT_EQ(reread.alignment.relative_indent, -2);
  EXPECT_EQ(reread.alignment.has_shrink_to_fit, 1);
  EXPECT_EQ(reread.alignment.shrink_to_fit, 0);
}
