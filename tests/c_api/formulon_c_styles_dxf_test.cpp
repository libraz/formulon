// Stable C ABI differential-format tests.

#include "formulon_c_styles_test_helpers.h"

TEST(FormulonCApiStyles, DifferentialFormatGetterExposesCfDxfTable) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::StylesTable& styles = wb.handle->workbook().mutable_styles();
  formulon::DifferentialFormat dxf;
  dxf.has_font = true;
  dxf.font.bold = true;
  dxf.font.color_argb = 0xFFFF0000U;
  dxf.has_fill = true;
  dxf.fill.pattern = 1;
  dxf.fill.fg_argb = 0xFFFFFF00U;
  dxf.has_border = true;
  dxf.border.left.style = 1;
  dxf.border.left.color_argb = 0xFF000000U;
  dxf.has_num_fmt = true;
  dxf.num_fmt_id = 164;
  dxf.num_fmt_code = "0.00";
  styles.dxfs.push_back(dxf);

  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &count), 0);
  EXPECT_EQ(count, 1U);

  fm_dxf_t out{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, 0, &out), 0);
  EXPECT_EQ(out.has_font, 1);
  EXPECT_EQ(out.font.bold, 1);
  EXPECT_EQ(out.font.color.argb, 0xFFFF0000U);
  EXPECT_EQ(out.has_fill, 1);
  EXPECT_EQ(out.fill.pattern, 1);
  EXPECT_EQ(out.fill.foreground.argb, 0xFFFFFF00U);
  EXPECT_EQ(out.has_border, 1);
  EXPECT_EQ(out.border.left.style, 1);
  EXPECT_EQ(out.border.left.color.argb, 0xFF000000U);
  ASSERT_NE(out.number_format, nullptr);
  EXPECT_STREQ(out.number_format, "0.00");

  EXPECT_NE(fm_workbook_get_dxf_at(wb.handle, 1, &out), 0);
}

TEST(FormulonCApiStyles, AddDxfDedupsAndReadsBack) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font.name = "Arial";
  dxf.font.size_pt = 12.0;
  dxf.font.bold = 1;
  dxf.font.color = RgbColor(0xFFFF0000U);
  dxf.has_fill = 1;
  dxf.fill.pattern = 1;
  dxf.fill.foreground = RgbColor(0xFFFFFF00U);
  dxf.number_format = "0.00";

  std::uint32_t a = 0xFFFFFFFFU;
  std::uint32_t b = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &a), 0);
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &b), 0);
  EXPECT_EQ(a, b);

  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &count), 0);
  EXPECT_EQ(count, 1U);

  fm_dxf_t out{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, a, &out), 0);
  EXPECT_EQ(out.has_font, 1);
  EXPECT_STREQ(out.font.name, "Arial");
  EXPECT_EQ(out.font.bold, 1);
  EXPECT_EQ(out.font.color.argb, 0xFFFF0000U);
  EXPECT_EQ(out.has_fill, 1);
  EXPECT_EQ(out.fill.pattern, 1);
  EXPECT_EQ(out.fill.foreground.argb, 0xFFFFFF00U);
  ASSERT_NE(out.number_format, nullptr);
  EXPECT_STREQ(out.number_format, "0.00");
}

TEST(FormulonCApiStyles, DxfNumberFormatIsNullWhenTheDxfHasNone) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font.bold = 1;
  dxf.font.has_bold = 1;
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), 0);
  fm_dxf_t out{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, index, &out), 0);
  EXPECT_EQ(out.number_format, nullptr);
}

TEST(FormulonCApiStyles, DxfNumberFormatSurvivesSaveAndReload) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_dxf_t dxf{};
  dxf.number_format = "0.000%";
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), 0);

  BufferGuard saved;
  UseEveryDxf(wb.handle);
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  fm_dxf_t out{};
  ASSERT_EQ(fm_workbook_get_dxf_at(reloaded.handle, index, &out), 0);
  ASSERT_NE(out.number_format, nullptr);
  EXPECT_STREQ(out.number_format, "0.000%");
}

TEST(FormulonCApiStyles, DxfFontRoundTripsVerticalAlignmentThroughOoxml) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font.name = "Calibri";
  dxf.font.size_pt = 9.0;
  dxf.font.color = RgbColor(0xFF112233U);
  dxf.font.vert_align = 1;  // superscript
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), 0);

  const std::string xml = formulon::io::write_styles(wb.handle->workbook().styles());
  EXPECT_NE(xml.find("<vertAlign val=\"superscript\"/>"), std::string::npos);

  fm_dxf_t loaded{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, index, &loaded), 0);
  EXPECT_EQ(loaded.font.vert_align, 1);

  std::size_t count_before = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &count_before), 0);
  std::uint32_t reindex = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &loaded, &reindex), 0);
  EXPECT_EQ(reindex, index);
  std::size_t count_after = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &count_after), 0);
  EXPECT_EQ(count_after, count_before);
}

namespace {

// The alignment `DxfAlignmentAndProtectionPreserveIdentityThroughOoxml` adds: centred, wrapping, nothing else stated.
void ExpectCenteredWrap(const fm_dxf_t& dxf) {
  ASSERT_EQ(dxf.has_alignment, 1);
  EXPECT_EQ(dxf.alignment.has_horizontal, 1);
  EXPECT_EQ(dxf.alignment.horizontal, FM_HORIZONTAL_ALIGN_CENTER);
  EXPECT_EQ(dxf.alignment.has_wrap_text, 1);
  EXPECT_EQ(dxf.alignment.wrap_text, 1);
  EXPECT_EQ(dxf.alignment.has_vertical, 0);
  EXPECT_EQ(dxf.alignment.vertical, FM_VERTICAL_ALIGN_BOTTOM);
  EXPECT_EQ(dxf.alignment.has_indent, 0);
}

// The protection the same test adds: unlocked and hidden, both stated.
void ExpectUnlockedHidden(const fm_dxf_t& dxf) {
  ASSERT_EQ(dxf.has_protection, 1);
  EXPECT_EQ(dxf.protection.has_locked, 1);
  EXPECT_EQ(dxf.protection.locked, 0);
  EXPECT_EQ(dxf.protection.has_hidden, 1);
  EXPECT_EQ(dxf.protection.hidden, 1);
}

}  // namespace

TEST(FormulonCApiStyles, DxfAlignmentAndProtectionPreserveIdentityThroughOoxml) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_dxf_t alignment{};
  alignment.has_alignment = 1;
  alignment.alignment.has_horizontal = 1;
  alignment.alignment.horizontal = FM_HORIZONTAL_ALIGN_CENTER;
  alignment.alignment.has_wrap_text = 1;
  alignment.alignment.wrap_text = 1;
  fm_dxf_t protection{};
  protection.has_protection = 1;
  protection.protection = {1, 0, 1, 1};

  std::uint32_t alignment_index = 0xFFFFFFFFU;
  std::uint32_t protection_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &alignment, &alignment_index), 0);
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &protection, &protection_index), 0);
  EXPECT_NE(alignment_index, protection_index);

  fm_dxf_t got_alignment{};
  fm_dxf_t got_protection{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, alignment_index, &got_alignment), 0);
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, protection_index, &got_protection), 0);
  ExpectCenteredWrap(got_alignment);
  EXPECT_EQ(got_alignment.has_protection, 0);
  EXPECT_EQ(got_protection.has_alignment, 0);
  ExpectUnlockedHidden(got_protection);

  std::uint32_t alignment_again = 0xFFFFFFFFU;
  std::uint32_t protection_again = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &got_alignment, &alignment_again), 0);
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &got_protection, &protection_again), 0);
  EXPECT_EQ(alignment_again, alignment_index);
  EXPECT_EQ(protection_again, protection_index);

  const std::string before_save = formulon::io::write_styles(wb.handle->workbook().styles());
  EXPECT_NE(before_save.find("<alignment horizontal=\"center\" wrapText=\"1\"/>"), std::string::npos);
  EXPECT_NE(before_save.find("<protection locked=\"0\" hidden=\"1\"/>"), std::string::npos);

  BufferGuard saved;
  UseEveryDxf(wb.handle);
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  ASSERT_GT(saved.len, 0U);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);

  fm_dxf_t reloaded_alignment{};
  fm_dxf_t reloaded_protection{};
  ASSERT_EQ(fm_workbook_get_dxf_at(reloaded.handle, alignment_index, &reloaded_alignment), 0);
  ASSERT_EQ(fm_workbook_get_dxf_at(reloaded.handle, protection_index, &reloaded_protection), 0);
  ExpectCenteredWrap(reloaded_alignment);
  EXPECT_EQ(reloaded_alignment.has_protection, 0);
  EXPECT_EQ(reloaded_protection.has_alignment, 0);
  ExpectUnlockedHidden(reloaded_protection);

  std::uint32_t reloaded_alignment_again = 0xFFFFFFFFU;
  std::uint32_t reloaded_protection_again = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(reloaded.handle, &reloaded_alignment, &reloaded_alignment_again), 0);
  ASSERT_EQ(fm_workbook_add_dxf(reloaded.handle, &reloaded_protection, &reloaded_protection_again), 0);
  EXPECT_EQ(reloaded_alignment_again, alignment_index);
  EXPECT_EQ(reloaded_protection_again, protection_index);

  const std::string after_load = formulon::io::write_styles(reloaded.handle->workbook().styles());
  EXPECT_NE(after_load.find("<alignment horizontal=\"center\" wrapText=\"1\"/>"), std::string::npos);
  EXPECT_NE(after_load.find("<protection locked=\"0\" hidden=\"1\"/>"), std::string::npos);
}

TEST(FormulonCApiStyles, DxfStoredAlignmentReadsTypedAndDedupsByWhatItStates) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::DifferentialFormat reordered;
  reordered.alignment_xml = "<alignment wrapText=\"true\" horizontal=\"center\"/>";
  formulon::DifferentialFormat out_of_range;
  out_of_range.alignment_xml = "<alignment horizontal=\"right\" indent=\"300\"/>";
  formulon::DifferentialFormat empty;
  empty.alignment_xml = "<alignment/>";
  auto& dxfs = wb.handle->workbook().mutable_styles().dxfs;
  const auto base = static_cast<std::uint32_t>(dxfs.size());
  dxfs.push_back(reordered);
  dxfs.push_back(out_of_range);
  dxfs.push_back(empty);

  // Attribute order and the boolean's lexical form do not make a different record.
  fm_dxf_t got{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, base, &got), 0);
  ExpectCenteredWrap(got);
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &got, &index), 0);
  EXPECT_EQ(index, base);

  // A stored value outside its range reads as omitted, and the record it reads as is a new one.
  fm_dxf_t partial{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, base + 1U, &partial), 0);
  ASSERT_EQ(partial.has_alignment, 1);
  EXPECT_EQ(partial.alignment.has_horizontal, 1);
  EXPECT_EQ(partial.alignment.horizontal, FM_HORIZONTAL_ALIGN_RIGHT);
  EXPECT_EQ(partial.alignment.has_indent, 0);
  EXPECT_EQ(partial.alignment.indent, 0);
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &partial, &index), 0);
  EXPECT_EQ(index, base + 3U);

  // An empty element is a stated alignment that states nothing.
  fm_dxf_t bare{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, base + 2U, &bare), 0);
  EXPECT_EQ(bare.has_alignment, 1);
  EXPECT_EQ(bare.alignment.has_horizontal, 0);
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &bare, &index), 0);
  EXPECT_EQ(index, base + 2U);
}

TEST(FormulonCApiStyles, DxfRefusesAStatedAlignmentOutsideItsRange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t before = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &before), 0);
  fm_dxf_t record{};
  record.has_alignment = 1;
  record.alignment.has_text_rotation = 1;
  std::uint32_t index = 0xFFFFFFFFU;
  for (const std::int32_t rotation : {181, -1, INT32_MIN}) {
    record.alignment.text_rotation = rotation;
    EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &record, &index), FM_STATUS_INVALID_ARGUMENT) << rotation;
    EXPECT_EQ(index, 0xFFFFFFFFU);
  }
  record.alignment.text_rotation = 0;
  record.alignment.has_text_rotation = 0;
  record.alignment.has_indent = 1;
  for (const std::int32_t indent : {256, -1, INT32_MIN}) {
    record.alignment.indent = indent;
    EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &record, &index), FM_STATUS_INVALID_ARGUMENT) << indent;
    EXPECT_EQ(index, 0xFFFFFFFFU);
  }
  record.alignment.has_indent = 0;
  record.alignment.has_text_rotation = 1;
  record.alignment.text_rotation = 181;
  for (const int32_t order : {3, -1}) {
    fm_dxf_t reading{};
    reading.has_alignment = 1;
    reading.alignment.has_reading_order = 1;
    reading.alignment.reading_order = order;
    EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &reading, &index), FM_STATUS_INVALID_ARGUMENT) << order;
    // A value whose flag is 0 is not read.
    reading.alignment.has_reading_order = 0;
    std::uint32_t ignored = 0;
    EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &reading, &ignored), 0) << order;
  }
  EXPECT_EQ(index, 0xFFFFFFFFU);
  // Ignored while `has_alignment` leaves the alignment out.
  record.has_alignment = 0;
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &record, &index), 0);
  fm_dxf_t got{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, index, &got), 0);
  EXPECT_EQ(got.has_alignment, 0);
  std::size_t after = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &after), 0);
  EXPECT_EQ(after, before + 2U);  // the empty alignment and the omitted one
}

TEST(FormulonCApiStyles, DxfAlignmentStatingEveryAttributeReadsBackAsTheSameRecord) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_dxf_t record{};
  record.has_alignment = 1;
  fm_alignment_t& a = record.alignment;
  a.has_horizontal = 1;
  a.horizontal = FM_HORIZONTAL_ALIGN_GENERAL;  // a stated default stays stated
  a.has_vertical = 1;
  a.vertical = FM_VERTICAL_ALIGN_DISTRIBUTED;
  a.has_wrap_text = 1;
  a.has_shrink_to_fit = 1;
  a.shrink_to_fit = 1;
  a.has_indent = 1;
  a.indent = 255;
  a.has_text_rotation = 1;
  a.text_rotation = 255;
  a.has_reading_order = 1;
  a.reading_order = FM_READING_ORDER_RIGHT_TO_LEFT;
  a.has_justify_last_line = 1;
  a.justify_last_line = 1;
  a.has_relative_indent = 1;
  a.relative_indent = -4;
  std::uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &record, &index), 0);
  fm_dxf_t got{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, index, &got), 0);
  ASSERT_EQ(got.has_alignment, 1);
  EXPECT_EQ(std::memcmp(&got.alignment, &record.alignment, sizeof(fm_alignment_t)), 0);
  std::uint32_t again = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &got, &again), 0);
  EXPECT_EQ(again, index);
}

TEST(FormulonCApiStyles, DxfFontDistinguishesAnExplicitBoldOffFromAnAbsentToggle) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::DifferentialFormat stored;
  stored.has_font = true;
  stored.font.has_bold = true;  // `<b val="0"/>`: switch bold off
  stored.font.bold = false;
  wb.handle->workbook().mutable_styles().dxfs.push_back(stored);

  // A rule that leaves bold alone must not fold onto the switch-it-off one.
  fm_dxf_t leave_bold_alone{};
  leave_bold_alone.has_font = 1;
  leave_bold_alone.font.name = "";
  leave_bold_alone.font.size_pt = 11.0;
  leave_bold_alone.font.color = RgbColor(0xFF000000U);
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &leave_bold_alone, &index), 0);
  EXPECT_NE(index, 0U);

  const std::string xml = formulon::io::write_styles(wb.handle->workbook().styles());
  EXPECT_NE(xml.find("<b val=\"0\"/>"), std::string::npos);
}

TEST(FormulonCApiStyles, DxfFontWithoutSizeRoundTripsAndCellFontKeepsSize) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font.name = "";
  dxf.font.size_pt = 11.0;
  dxf.font.has_bold = 1;
  dxf.font.bold = 1;
  dxf.font.color = RgbColor(0xFF000000U);
  ASSERT_EQ(dxf.font.has_size_pt, 0);
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), 0);

  fm_dxf_t loaded{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, index, &loaded), 0);
  EXPECT_EQ(loaded.font.has_size_pt, 0);
  // A differential font that names no face reads NULL, as the record's own doc states.
  EXPECT_EQ(loaded.font.name, nullptr);

  // The dxf is the only font-bearing entry that may omit the size.
  const std::string dxf_xml = formulon::io::write_styles(wb.handle->workbook().styles());
  const std::size_t dxfs_pos = dxf_xml.find("<dxfs");
  ASSERT_NE(dxfs_pos, std::string::npos);
  EXPECT_EQ(dxf_xml.find("<sz", dxfs_pos), std::string::npos);

  // With the flag set the dxf writes its size.
  dxf.font.has_size_pt = 1;
  dxf.font.size_pt = 13.0;
  std::uint32_t sized = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &sized), 0);
  EXPECT_NE(sized, index);
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, sized, &loaded), 0);
  EXPECT_EQ(loaded.font.has_size_pt, 1);

  // A cell font keeps a stated size.
  fm_font_t cell{};
  cell.name = "Arial";
  cell.has_size_pt = 1;
  cell.size_pt = 14.0;
  cell.color = RgbColor(0xFF000000U);
  std::uint32_t font_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, &cell, &font_index), 0);
  fm_font_t font_out{};
  ASSERT_EQ(fm_workbook_get_font_at(wb.handle, font_index, &font_out), 0);
  EXPECT_EQ(font_out.has_size_pt, 1);
  EXPECT_EQ(font_out.size_pt, 14.0);
  const std::string xml = formulon::io::write_styles(wb.handle->workbook().styles());
  const std::size_t fonts_end = xml.find("</fonts>");
  ASSERT_NE(fonts_end, std::string::npos);
  EXPECT_NE(xml.rfind("<sz val=\"14\"/>", fonts_end), std::string::npos);
}

TEST(FormulonCApiStyles, SetDxfOverwritesTheSlotInPlace) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_dxf_t dxf{};
  dxf.has_fill = 1;
  dxf.fill.pattern = 1;
  dxf.fill.foreground = RgbColor(0xFFFFFF00U);
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), 0);

  fm_dxf_t replacement{};
  replacement.has_font = 1;
  replacement.font.bold = 1;
  replacement.number_format = "0.00";
  ASSERT_EQ(fm_workbook_set_dxf(wb.handle, index, &replacement), 0) << fm_get_last_error_message();

  fm_dxf_t out{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, index, &out), 0);
  EXPECT_EQ(out.has_font, 1);
  EXPECT_EQ(out.font.bold, 1);
  EXPECT_EQ(out.has_fill, 0);
  ASSERT_NE(out.number_format, nullptr);
  EXPECT_STREQ(out.number_format, "0.00");
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &count), 0);
  EXPECT_EQ(count, 1U);

  EXPECT_EQ(fm_workbook_set_dxf(wb.handle, 1U, &replacement), FM_STATUS_INDEX_OUT_OF_RANGE);
}

TEST(FormulonCApiStyles, DxfFlagsOutsideZeroOrOneAreRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t index = 0;

  constexpr std::int32_t fm_dxf_t::*kPresence[] = {&fm_dxf_t::has_font, &fm_dxf_t::has_fill, &fm_dxf_t::has_border,
                                                   &fm_dxf_t::has_alignment, &fm_dxf_t::has_protection};
  for (const auto presence : kPresence) {
    fm_dxf_t bad{};
    bad.*presence = 2;
    EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &bad, &index), FM_STATUS_INVALID_ARGUMENT);
  }
  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font.bold = 2;
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), FM_STATUS_INVALID_ARGUMENT);
  dxf.font.bold = 1;
  dxf.has_protection = 1;
  dxf.protection.has_hidden = 1;
  dxf.protection.hidden = 2;
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), FM_STATUS_INVALID_ARGUMENT);
  std::size_t count = 1;
  ASSERT_EQ(fm_workbook_get_dxf_count(wb.handle, &count), 0);
  EXPECT_EQ(count, 0U);

  dxf.protection.hidden = 1;
  dxf.alignment.wrap_text = 7;  // under `has_alignment` 0
  dxf.fill.has_gradient = 7;    // under `has_fill` 0
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &index), 0) << fm_get_last_error_message();
}
