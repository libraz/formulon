// Stable C ABI number-format tests.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <string_view>
#include <utility>

#include "formulon_c_styles_test_helpers.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"

TEST(FormulonCApiStyles, BuiltinNumFmtResolves) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* s = nullptr;
  EXPECT_EQ(fm_workbook_get_number_format(wb.handle, 0, &present, &s), 0);
  ASSERT_NE(s, nullptr);
  EXPECT_STREQ(s, "General");
  EXPECT_EQ(fm_workbook_get_number_format(wb.handle, 14, &present, &s), 0);
  ASSERT_NE(s, nullptr);
  EXPECT_STREQ(s, "m/d/yy");
}

// A code selects the built-in id Excel reads it as: the en-US code in every locale, never the locale's rendering.
TEST(FormulonCApiStyles, AddNumberFormatSelectsTheIdExcelReadsItAs) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  uint32_t id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "m/d/yy", &id), 0);
  EXPECT_EQ(id, 14U);
  const char* s = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &s), 0);
  EXPECT_STREQ(s, "m/d/yy");

  // The ECMA-376 spelling is not the profile's code, so it is a custom format.
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "mm-dd-yy", &id), 0);
  EXPECT_GE(id, 164U);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &s), 0);
  EXPECT_STREQ(s, "mm-dd-yy");

  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "m/d/yy", &id), 0);
  EXPECT_EQ(id, 14U);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "yyyy/m/d", &id), 0);
  EXPECT_GE(id, 164U);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &s), 0);
  EXPECT_STREQ(s, "yyyy/m/d");
}

TEST(FormulonCApiStyles, LocaleOnlyBuiltinNumFmtReadsAsTheProfileReadsIt) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* s = nullptr;
  // Under en-US the East Asian date ids read as the short date.
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 31, &present, &s), 0);
  EXPECT_STREQ(s, "m/d/yy");

  // ja-JP reads its ids in its own spelling, not as it renders them, and id 57 as id 27.
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 31, &present, &s), 0);
  EXPECT_STREQ(s, "m\"月\"d\"日\"yy\"年\"");
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 57, &present, &s), 0);
  EXPECT_STREQ(s, "[$-411]m.d.ge");
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14, &present, &s), 0);
  EXPECT_STREQ(s, "m/d/yy");

  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-zh_CN"), 0);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 57, &present, &s), 0);
  EXPECT_STREQ(s, "yy\"年\"m\"月\"");

  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-th_TH"), 0);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 59, &present, &s), 0);
  EXPECT_STREQ(s, "t0");
}

TEST(FormulonCApiStyles, CustomNumFmtOverridingBuiltinIdWins) {
  int32_t present = 0;
  // A file may define a custom <numFmt> whose numFmtId collides with a
  // built-in slot; Excel honours the file's definition. Parse a production-
  // shaped styles.xml and install the resulting table rather than manually
  // constructing the record.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtOverrideStyles(wb.handle));

  const char* s = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14, &present, &s), 0);
  ASSERT_NE(s, nullptr);
  EXPECT_STREQ(s, "yyyy");
}

TEST(FormulonCApiStyles, AddNumFmtUsesEffectiveBuiltinMapping) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtOverrideStyles(wb.handle));

  const char* resolved = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14U, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "yyyy");

  uint32_t override_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "yyyy", &override_id), 0);
  EXPECT_EQ(override_id, 14U);

  uint32_t builtin_code_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "mm-dd-yy", &builtin_code_id), 0);
  EXPECT_GE(builtin_code_id, 164U);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, builtin_code_id, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "mm-dd-yy");

  uint32_t builtin_code_again = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "mm-dd-yy", &builtin_code_again), 0);
  EXPECT_EQ(builtin_code_again, builtin_code_id);
}

TEST(FormulonCApiStyles, AddBatchNumFmtUsesEffectiveBuiltinMapping) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtOverrideStyles(wb.handle));

  const char* const codes[] = {"General", "yyyy", "mm-dd-yy", "mm-dd-yy"};
  uint32_t ids[] = {0xFFFFU, 0xFFFFU, 0xFFFFU, 0xFFFFU};
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.num_fmt_codes = codes;
  batch.num_fmt_count = 4U;
  batch.num_fmt_ids = ids;

  ASSERT_EQ(fm_workbook_add_batch(wb.handle, &batch), 0);
  EXPECT_EQ(ids[0], 0U);
  EXPECT_EQ(ids[1], 14U);
  EXPECT_GE(ids[2], 164U);
  EXPECT_EQ(ids[3], ids[2]);
  for (size_t i = 0; i < 4U; ++i) {
    const char* resolved = nullptr;
    ASSERT_EQ(fm_workbook_get_number_format(wb.handle, ids[i], &present, &resolved), 0);
    ASSERT_NE(resolved, nullptr);
    EXPECT_STREQ(resolved, codes[i]);
  }
}

TEST(FormulonCApiStyles, InvalidCustomNumFmtStringIndexDoesNotShadowBuiltin) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtOverrideStyles(wb.handle));

  auto& styles = wb.handle->workbook().mutable_styles();
  ASSERT_EQ(styles.num_fmts.size(), 1U);
  styles.num_fmts[0].format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());

  const char* resolved = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14U, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "m/d/yy");

  uint32_t id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "m/d/yy", &id), 0);
  EXPECT_EQ(id, 14U);
}

TEST(FormulonCApiStyles, DuplicateNumFmtFirstValidRecordWins) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtDuplicateStyles(wb.handle));

  const char* resolved = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14U, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "yyyy");

  uint32_t first_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "yyyy", &first_id), 0);
  EXPECT_EQ(first_id, 14U);

  uint32_t shadowed_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "dd/mm/yyyy", &shadowed_id), 0);
  EXPECT_GE(shadowed_id, 164U);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, shadowed_id, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "dd/mm/yyyy");
}

TEST(FormulonCApiStyles, DuplicateNumFmtInvalidFirstThenValidRecordWins) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtDuplicateStyles(wb.handle));

  auto& styles = wb.handle->workbook().mutable_styles();
  ASSERT_EQ(styles.num_fmts.size(), 2U);
  styles.num_fmts[0].format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());

  const char* resolved = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14U, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "dd/mm/yyyy");

  uint32_t valid_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "dd/mm/yyyy", &valid_id), 0);
  EXPECT_EQ(valid_id, 14U);

  uint32_t invalid_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "yyyy", &invalid_id), 0);
  EXPECT_GE(invalid_id, 164U);
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, invalid_id, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "yyyy");
}

TEST(FormulonCApiStyles, DuplicateNumFmtAllInvalidRecordsFallBackToBuiltin) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadNumFmtDuplicateStyles(wb.handle));

  auto& styles = wb.handle->workbook().mutable_styles();
  ASSERT_EQ(styles.num_fmts.size(), 2U);
  const std::uint32_t invalid_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  for (auto& record : styles.num_fmts) {
    record.format_string_index = invalid_index;
  }

  const char* resolved = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 14U, &present, &resolved), 0);
  ASSERT_NE(resolved, nullptr);
  EXPECT_STREQ(resolved, "m/d/yy");

  uint32_t builtin_id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "m/d/yy", &builtin_id), 0);
  EXPECT_EQ(builtin_id, 14U);
}

TEST(FormulonCApiStyles, UnknownNumFmtIdIsAbsent) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* s = nullptr;
  // A built-in slot no locale assigns a code is absent rather than an empty
  // string.
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 82, &present, &s), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(s, nullptr);
  EXPECT_EQ(fm_workbook_get_number_format(wb.handle, 82, nullptr, &s),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  // Id 5 is reserved in ECMA-376 but reads as the currency code Excel reads it as.
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 5, &present, &s), 0);
  EXPECT_EQ(present, 1);
  EXPECT_STREQ(s, "$#,##0_);($#,##0)");
}

namespace {

// 0、 0。 0％ and a date code ending in 、, as UTF-8.
constexpr char kJaComma[] = "0\xE3\x80\x81";
constexpr char kJaStop[] = "0\xE3\x80\x82";
constexpr char kFullPercent[] = "0\xEF\xBC\x85";
constexpr char kDateWithJaComma[] = "yyyy/mm/dd\xE3\x80\x81";

std::string NumFmtCode(fm_workbook_t* wb, uint32_t id) {
  int32_t present = 0;
  const char* code = nullptr;
  EXPECT_EQ(fm_workbook_get_number_format(wb, id, &present, &code), 0);
  return present == 1 && code != nullptr ? std::string(code) : std::string();
}

}  // namespace

TEST(FormulonCApiStyles, AddNumFmtReadsTheCodeAsTypedInTheProfileLocale) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  uint32_t id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, kJaComma, &id), 0);
  EXPECT_EQ(NumFmtCode(wb.handle, id), "0,");
  uint32_t ascii = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0,", &ascii), 0);
  EXPECT_EQ(ascii, id);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, kFullPercent, &id), 0);
  EXPECT_EQ(id, 9U);
  // A date section narrows too.
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, kDateWithJaComma, &id), 0);
  EXPECT_EQ(NumFmtCode(wb.handle, id), "yyyy/mm/dd,");

  // en-US narrows neither.
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-en_US"), 0);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, kFullPercent, &id), 0);
  EXPECT_EQ(NumFmtCode(wb.handle, id), kFullPercent);
}

TEST(FormulonCApiStyles, AddBatchNumFmtReadsTheCodeAsTyped) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  const char* const codes[] = {kFullPercent, kJaStop, "0."};
  uint32_t ids[] = {0xFFFFU, 0xFFFFU, 0xFFFFU};
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.num_fmt_codes = codes;
  batch.num_fmt_count = 3U;
  batch.num_fmt_ids = ids;
  ASSERT_EQ(fm_workbook_add_batch(wb.handle, &batch), 0);
  EXPECT_EQ(ids[0], 9U);
  EXPECT_EQ(NumFmtCode(wb.handle, ids[1]), "0.");
  EXPECT_EQ(ids[2], ids[1]);
}

TEST(FormulonCApiStyles, DxfNumFmtReadsTheCodeAsTyped) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  fm_dxf_t dxf{};
  dxf.number_format = kFullPercent;
  uint32_t dxf_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &dxf_index), 0);
  fm_dxf_t got{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, dxf_index, &got), 0);
  ASSERT_NE(got.number_format, nullptr);
  EXPECT_STREQ(got.number_format, "0%");
}

TEST(FormulonCApiStyles, AddNumFmtBuiltinReturnsBuiltinId) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  uint32_t id = 0xFFFFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "General", &id), 0);
  EXPECT_EQ(id, 0U);
  // Adding a built-in must not create a custom entry.
  std::size_t font_count = 7;  // unrelated, just ensure other tables untouched
  EXPECT_EQ(fm_workbook_get_font_count(wb.handle, &font_count), 0);
  EXPECT_EQ(font_count, 1U);  // the seeded default only
}

TEST(FormulonCApiStyles, AddNumFmtCustomReturnsCustomId) {
  int32_t present = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  uint32_t id = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "\"USD\" #,##0", &id), 0);
  EXPECT_GE(id, 164U);
  // Resolves through the read-side getter.
  const char* s = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &s), 0);
  ASSERT_NE(s, nullptr);
  EXPECT_STREQ(s, "\"USD\" #,##0");
}

TEST(FormulonCApiStyles, AddNumFmtCustomDedup) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  uint32_t a = 0;
  uint32_t b = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "\"USD\" #,##0", &a), 0);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "\"USD\" #,##0", &b), 0);
  EXPECT_EQ(a, b);
}

// Codes a save writes alike share one record: `d,` is saved as `d\,`.
TEST(FormulonCApiStyles, AddNumFmtReusesACodeSavedAlike) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  uint32_t a = 0;
  uint32_t b = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "d\\,", &a), 0);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "d,", &b), 0);
  EXPECT_EQ(a, b);
}

// A record read from a file resolves like an added one; a save maps every use of its id.
TEST(FormulonCApiStyles, AddNumFmtReusesALoadedCustom) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(
      wb.handle,
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<numFmts count=\"1\"><numFmt numFmtId=\"200\" formatCode=\"0.000\"/></numFmts>"
      "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
      "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>"
      "<fill><patternFill patternType=\"gray125\"/></fill></fills>"
      "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
      "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
      "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>"
      "</styleSheet>"));
  uint32_t a = 0;
  uint32_t b = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.000", &a), 0);
  EXPECT_EQ(a, 200U);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.000", &b), 0);
  EXPECT_EQ(b, a);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), 1U);

  // A cell formatted through the setter holds the loaded id, which a save renumbers with the record.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.5), 0);
  fm_cell_rect_t rect{0, 0, 0, 0};
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = "0.000";
  ASSERT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), 0);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  std::uint32_t xf = 0;
  ASSERT_EQ(GetCellXfIndex(reloaded.handle, 0, 0, 0, &xf), 0);
  const formulon::StylesTable& styles = reloaded.handle->workbook().styles();
  ASSERT_LT(xf, styles.cell_xfs.size());
  EXPECT_EQ(styles.cell_xfs[xf].num_fmt_id, 164U);
  EXPECT_EQ(NumFmtCode(reloaded.handle, 164U), "0.000");
  EXPECT_EQ(styles.num_fmts.size(), 1U);
}

TEST(FormulonCApiStyles, AddNumFmtExhaustionReturnsPreconditionWithoutMutation) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  auto& styles = wb.handle->workbook().mutable_styles();
  formulon::NumFmtRecord max_record;
  max_record.id = 65535U;
  max_record.format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  styles.num_fmt_strings.emplace_back("existing");
  styles.num_fmts.push_back(max_record);
  const std::size_t strings_before = styles.num_fmt_strings.size();
  const std::size_t records_before = styles.num_fmts.size();
  uint32_t out = 0xBEEFU;
  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0\"new\"", &out),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kPreconditionFailed));
  EXPECT_EQ(out, 0xBEEFU);
  EXPECT_EQ(styles.num_fmt_strings.size(), strings_before);
  EXPECT_EQ(styles.num_fmts.size(), records_before);
}

TEST(FormulonCApiStyles, AddBatchNumFmtExhaustionIsTransactional) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  auto& styles = wb.handle->workbook().mutable_styles();
  formulon::NumFmtRecord max_record;
  max_record.id = 65535U;
  max_record.format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  styles.num_fmt_strings.emplace_back("existing");
  styles.num_fmts.push_back(max_record);
  const std::string before_xml = formulon::io::write_styles(styles);
  const char* codes[] = {"first", "second"};
  uint32_t ids[] = {0xAAAAU, 0xBBBBU};
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.num_fmt_codes = codes;
  batch.num_fmt_count = 2U;
  batch.num_fmt_ids = ids;
  EXPECT_EQ(fm_workbook_add_batch(wb.handle, &batch),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kPreconditionFailed));
  EXPECT_EQ(ids[0], 0xAAAAU);
  EXPECT_EQ(ids[1], 0xBBBBU);
  EXPECT_EQ(formulon::io::write_styles(styles), before_xml);
}

namespace {

constexpr fm_status_t kPrecondition = FM_STATUS_PRECONDITION_FAILED;

// Registers `count` distinct custom codes: `0,` first, then `0"c<n>"`.
void FillCustomNumFmts(fm_workbook_t* wb, std::size_t count) {
  for (std::size_t i = 0; i < count; ++i) {
    const std::string code = i == 0 ? std::string("0,") : "0\"c" + std::to_string(i) + "\"";
    uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb, code.c_str(), &id), 0) << code;
  }
}

// A minimal styles part declaring `num_fmts`.
std::string StylesWithNumFmts(const std::string& num_fmts) {
  return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
         "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><numFmts>" +
         num_fmts +
         "</numFmts><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
         "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>"
         "<fill><patternFill patternType=\"gray125\"/></fill></fills>"
         "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
         "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs></styleSheet>";
}

}  // namespace

// Excel takes 206 custom number formats per workbook and refuses a new one past them.
TEST(FormulonCApiStyles, AddNumFmtRefusesANewCodePastTheCustomCap) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(FillCustomNumFmts(wb.handle, formulon::kMaxCustomNumFmts));
  const auto& styles = wb.handle->workbook().styles();
  ASSERT_EQ(styles.num_fmts.size(), formulon::kMaxCustomNumFmts);
  uint32_t out = 0xBEEFU;
  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0\"new\"", &out), kPrecondition);
  EXPECT_EQ(out, 0xBEEFU);
  EXPECT_EQ(styles.num_fmts.size(), formulon::kMaxCustomNumFmts);
  // A registered code and a built-in still resolve.
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0\"c1\"", &out), 0);
  EXPECT_GE(out, 164U);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.00", &out), 0);
  EXPECT_EQ(out, 2U);
  // A code typed in the profile's locale that reads as a registered one resolves too.
  uint32_t comma = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0,", &comma), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, kJaComma, &out), 0);
  EXPECT_EQ(out, comma);
  EXPECT_EQ(styles.num_fmts.size(), formulon::kMaxCustomNumFmts);
}

TEST(FormulonCApiStyles, AddBatchNumFmtAtTheCustomCapIsTransactional) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(FillCustomNumFmts(wb.handle, formulon::kMaxCustomNumFmts - 1U));
  const std::string before_xml = formulon::io::write_styles(wb.handle->workbook().styles());
  // The first code takes the last place; the second is refused, so neither lands.
  const char* codes[] = {"0\"b1\"", "0\"b2\""};
  uint32_t ids[] = {0xAAAAU, 0xBBBBU};
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.num_fmt_codes = codes;
  batch.num_fmt_count = 2U;
  batch.num_fmt_ids = ids;
  EXPECT_EQ(fm_workbook_add_batch(wb.handle, &batch), kPrecondition);
  EXPECT_EQ(ids[0], 0xAAAAU);
  EXPECT_EQ(ids[1], 0xBBBBU);
  EXPECT_EQ(formulon::io::write_styles(wb.handle->workbook().styles()), before_xml);
}

TEST(FormulonCApiStyles, EverySetterRefusesANewNumFmtPastTheCustomCap) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(FillCustomNumFmts(wb.handle, formulon::kMaxCustomNumFmts));
  fm_dxf_t dxf{};
  dxf.number_format = "0\"dxf\"";
  uint32_t dxf_index = 0xFFFFFFFFU;
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &dxf_index), kPrecondition);
  EXPECT_EQ(dxf_index, 0xFFFFFFFFU);
  EXPECT_TRUE(wb.handle->workbook().styles().dxfs.empty());

  fm_cell_rect_t rect{0, 0, 0, 0};
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = "0\"cell\"";
  const std::size_t xfs_before = wb.handle->workbook().styles().cell_xfs.size();
  EXPECT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), kPrecondition);
  EXPECT_EQ(wb.handle->workbook().styles().cell_xfs.size(), xfs_before);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), formulon::kMaxCustomNumFmts);
}

// A loaded book over the cap keeps every code; only a new append is refused.
TEST(FormulonCApiStyles, LoadedBookOverTheCustomCapKeepsItsCodes) {
  std::string num_fmts;
  constexpr std::size_t kLoaded = formulon::kMaxCustomNumFmts + 4U;
  for (std::size_t i = 0; i < kLoaded; ++i) {
    num_fmts += "<numFmt numFmtId=\"" + std::to_string(164U + i) + "\" formatCode=\"0&quot;f" + std::to_string(i) +
                "&quot;\"/>";
  }
  const std::string xml = StylesWithNumFmts(num_fmts);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(wb.handle, xml.c_str()));
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), kLoaded);
  EXPECT_EQ(NumFmtCode(wb.handle, 164U + kLoaded - 1U), "0\"f" + std::to_string(kLoaded - 1U) + "\"");
  uint32_t out = 0xBEEFU;
  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0\"new\"", &out), kPrecondition);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), kLoaded);
}

// A loaded code handed back to a setter past the cap resolves to its record: the workbook already holds it.
TEST(FormulonCApiStyles, LoadedCodePassedBackPastTheCustomCapIsTaken) {
  std::string num_fmts;
  for (std::size_t i = 0; i < formulon::kMaxCustomNumFmts; ++i) {
    num_fmts += "<numFmt numFmtId=\"" + std::to_string(164U + i) + "\" formatCode=\"0&quot;f" + std::to_string(i) +
                "&quot;\"/>";
  }
  const std::string xml = StylesWithNumFmts(num_fmts);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(wb.handle, xml.c_str()));
  uint32_t out = 0xBEEFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0\"f3\"", &out), 0);
  EXPECT_EQ(out, 167U);

  fm_dxf_t dxf{};
  dxf.number_format = "0\"f4\"";
  uint32_t dxf_index = 0xFFFFFFFFU;
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &dxf_index), 0);

  fm_cell_rect_t rect{0, 0, 0, 0};
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = "0\"f5\"";
  EXPECT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), 0);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), formulon::kMaxCustomNumFmts);

  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0\"new\"", &out), kPrecondition);
}

TEST(FormulonCApiStyles, AddBatchNumFmtRefusedCodeIsTransactional) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::string before_xml = formulon::io::write_styles(wb.handle->workbook().styles());
  const char* codes[] = {"0\"b1\"", "0d"};
  uint32_t ids[] = {0xAAAAU, 0xBBBBU};
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.num_fmt_codes = codes;
  batch.num_fmt_count = 2U;
  batch.num_fmt_ids = ids;
  EXPECT_EQ(fm_workbook_add_batch(wb.handle, &batch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ids[0], 0xAAAAU);
  EXPECT_EQ(ids[1], 0xBBBBU);
  EXPECT_EQ(formulon::io::write_styles(wb.handle->workbook().styles()), before_xml);
}

// The entry grammar judges a code before the table's count does.
TEST(FormulonCApiStyles, ARefusedCodeAtTheCustomCapIsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(FillCustomNumFmts(wb.handle, formulon::kMaxCustomNumFmts));
  uint32_t out = 0xBEEFU;
  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0d", &out), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(out, 0xBEEFU);
}

// A code Excel's entry refuses, read from a file, resolves to its record from every setter.
TEST(FormulonCApiStyles, LoadedCodeTheEntryRefusesResolvesToItsRecord) {
  const std::string xml = StylesWithNumFmts("<numFmt numFmtId=\"164\" formatCode=\"0d\"/>");
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(wb.handle, xml.c_str()));
  uint32_t out = 0xBEEFU;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0d", &out), 0);
  EXPECT_EQ(out, 164U);

  fm_dxf_t dxf{};
  dxf.number_format = "0d";
  uint32_t dxf_index = 0xFFFFFFFFU;
  EXPECT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &dxf_index), 0);

  fm_cell_rect_t rect{0, 0, 0, 0};
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = "0d";
  EXPECT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), 0);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), 1U);

  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "d0", &out), FM_STATUS_INVALID_ARGUMENT);
}

// A stored override of a built-in id is not a custom format and leaves the cap to the custom codes.
TEST(FormulonCApiStyles, BuiltinOverrideDoesNotCountTowardTheCustomCap) {
  const std::string xml = StylesWithNumFmts("<numFmt numFmtId=\"5\" formatCode=\"0.0&quot;o&quot;\"/>");
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(wb.handle, xml.c_str()));
  for (std::size_t i = 0; i < formulon::kMaxCustomNumFmts; ++i) {
    const std::string code = "0\"c" + std::to_string(i) + "\"";
    uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, code.c_str(), &id), 0) << code;
  }
  uint32_t out = 0xBEEFU;
  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0\"new\"", &out), kPrecondition);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), formulon::kMaxCustomNumFmts + 1U);
}

namespace {

// Where a test plants a number-format id that no record declares.
enum class NumFmtReferent { kCellXf, kCellStyleXf, kDxf, kPivotField, kPivotDataField, kPivotCacheField };

// Declares custom id 164, then makes `referent` name `id` without a record for it.
void plant_num_fmt_referent(formulon::Workbook& wb, NumFmtReferent referent, std::uint32_t id) {
  auto& styles = wb.mutable_styles();
  formulon::NumFmtRecord record;
  record.id = 164U;
  record.format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  styles.num_fmt_strings.emplace_back("0.0\"declared\"");
  styles.num_fmts.push_back(record);
  switch (referent) {
    case NumFmtReferent::kCellXf: {
      formulon::CellXf xf;
      xf.num_fmt_id = static_cast<std::uint16_t>(id);
      styles.cell_xfs.push_back(xf);
      break;
    }
    case NumFmtReferent::kCellStyleXf: {
      formulon::CellXf xf;
      xf.num_fmt_id = static_cast<std::uint16_t>(id);
      styles.cell_style_xfs.push_back(xf);
      break;
    }
    case NumFmtReferent::kDxf: {
      formulon::DifferentialFormat dxf;
      dxf.has_num_fmt = true;
      dxf.num_fmt_id = static_cast<std::uint16_t>(id);
      styles.dxfs.push_back(dxf);
      break;
    }
    case NumFmtReferent::kPivotField:
    case NumFmtReferent::kPivotDataField: {
      auto table = std::make_unique<formulon::pivot::PivotTable>();
      if (referent == NumFmtReferent::kPivotField) {
        table->mutable_fields().emplace_back().number_format = std::to_string(id);
      } else {
        table->mutable_data_fields().emplace_back().number_format = std::to_string(id);
      }
      wb.sheet(0).mutable_pivot_tables().push_back(std::move(table));
      break;
    }
    case NumFmtReferent::kPivotCacheField: {
      auto cache = std::make_unique<formulon::pivot::PivotCache>();
      cache->mutable_fields().emplace_back().num_fmt_id = id;
      wb.add_pivot_cache(std::move(cache));
      break;
    }
  }
}

constexpr NumFmtReferent kNumFmtReferents[] = {
    NumFmtReferent::kCellXf,     NumFmtReferent::kCellStyleXf,    NumFmtReferent::kDxf,
    NumFmtReferent::kPivotField, NumFmtReferent::kPivotDataField, NumFmtReferent::kPivotCacheField};

}  // namespace

TEST(FormulonCApiStyles, AddNumFmtSkipsAnIdOnlyAReferentUses) {
  for (const NumFmtReferent referent : kNumFmtReferents) {
    SCOPED_TRACE(static_cast<int>(referent));
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    plant_num_fmt_referent(wb.handle->workbook(), referent, 165U);
    uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.00\"new\"", &id), 0) << fm_get_last_error_message();
    EXPECT_EQ(id, 166U);
  }
}

TEST(FormulonCApiStyles, AddBatchNumFmtSkipsAnIdOnlyAReferentUses) {
  for (const NumFmtReferent referent : kNumFmtReferents) {
    SCOPED_TRACE(static_cast<int>(referent));
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    plant_num_fmt_referent(wb.handle->workbook(), referent, 165U);
    const char* codes[] = {"0.00\"first\"", "0.00\"second\""};
    uint32_t ids[] = {0U, 0U};
    fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
    batch.num_fmt_codes = codes;
    batch.num_fmt_count = 2U;
    batch.num_fmt_ids = ids;
    ASSERT_EQ(fm_workbook_add_batch(wb.handle, &batch), 0) << fm_get_last_error_message();
    EXPECT_EQ(ids[0], 166U);
    EXPECT_EQ(ids[1], 167U);
  }
}

TEST(FormulonCApiStyles, AddNumFmtIgnoresIdsThatNameNoFormat) {
  // A dxf that sets no number format and a pivot cache id beyond the 16-bit space reserve nothing.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::Workbook& book = wb.handle->workbook();
  plant_num_fmt_referent(book, NumFmtReferent::kPivotCacheField, 70000U);
  formulon::DifferentialFormat dxf;
  dxf.num_fmt_id = 200U;
  book.mutable_styles().dxfs.push_back(dxf);
  uint32_t id = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.00\"new\"", &id), 0) << fm_get_last_error_message();
  EXPECT_EQ(id, 165U);
}

TEST(FormulonCApiNumberFormatList, ListsDeclaredFormatsInIdOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t count = 99;
  ASSERT_EQ(fm_workbook_get_number_format_count(wb.handle, &count), 0);
  const std::size_t base = count;
  std::uint32_t first = 0;
  std::uint32_t second = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.000\"kg\"", &first), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "#,##0.0000", &second), 0) << fm_get_last_error_message();
  ASSERT_LT(first, second);
  // A built-in code is not declared, so it does not join the list.
  std::uint32_t builtin = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.00", &builtin), 0);
  EXPECT_LT(builtin, 164U);
  ASSERT_EQ(fm_workbook_get_number_format_count(wb.handle, &count), 0);
  ASSERT_EQ(count, base + 2U);

  std::uint32_t previous = 0;
  bool saw_first = false;
  bool saw_second = false;
  for (std::size_t i = 0; i < count; ++i) {
    fm_number_format_info_t info = FM_STRUCT_INIT(fm_number_format_info_t);
    ASSERT_EQ(fm_workbook_get_number_format_at(wb.handle, i, &info), 0) << fm_get_last_error_message();
    ASSERT_NE(info.number_format, nullptr);
    if (i > 0) {
      EXPECT_GT(info.num_fmt_id, previous);
    }
    previous = info.num_fmt_id;
    if (info.num_fmt_id == first) {
      EXPECT_STREQ(info.number_format, "0.000\"kg\"");
      saw_first = true;
    }
    if (info.num_fmt_id == second) {
      EXPECT_STREQ(info.number_format, "#,##0.0000");
      saw_second = true;
    }
  }
  EXPECT_TRUE(saw_first);
  EXPECT_TRUE(saw_second);
  fm_number_format_info_t past = FM_STRUCT_INIT(fm_number_format_info_t);
  EXPECT_EQ(fm_workbook_get_number_format_at(wb.handle, count, &past), FM_STATUS_INDEX_OUT_OF_RANGE);
}

namespace {

// Formats A1 of a fresh `profile` book, holding 5, with `code` through the cell setter.
void FormatA1(WorkbookGuard& wb, const char* profile, const char* code) {
  ASSERT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 5.0), 0);
  fm_cell_rect_t rect{0, 0, 0, 0};
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = code;
  ASSERT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), 0) << fm_get_last_error_message();
}

// The code A1's format is saved with, as `wb`'s xlsx save holds it once loaded again.
std::string SavedA1Code(fm_workbook_t* wb) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  std::uint32_t xf = 0;
  EXPECT_EQ(GetCellXfIndex(reloaded.handle, 0, 0, 0, &xf), 0);
  const formulon::StylesTable& styles = reloaded.handle->workbook().styles();
  if (xf >= styles.cell_xfs.size()) {
    return std::string();
  }
  for (const formulon::NumFmtRecord& record : styles.num_fmts) {
    if (record.id == styles.cell_xfs[xf].num_fmt_id) {
      return std::string(formulon::num_fmt_record_code(styles, record).value_or(std::string_view()));
    }
  }
  return NumFmtCode(reloaded.handle, styles.cell_xfs[xf].num_fmt_id);
}

}  // namespace

// A bare `$` or `＄`, or a quote holding only one, is the locale currency: it reads back as `$` and renders and
// saves as the quoted locale symbol, as Excel does.
TEST(FormulonCApiStyles, CurrencySignReadsBackAsEnteredAndSavesTheLocaleSymbol) {
  WorkbookGuard wb;
  ASSERT_NO_FATAL_FAILURE(FormatA1(wb, "mac-365-ja_JP", "$0"));
  std::uint32_t id = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "$0", &id), 0);
  EXPECT_EQ(NumFmtCode(wb.handle, id), "$0");
  for (const char* typed : {"\"$\"0", "＄0", "\"＄\"0"}) {
    std::uint32_t again = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, typed, &again), 0) << typed;
    EXPECT_EQ(again, id) << typed;
  }
  const char* text = nullptr;
  int32_t status = 0;
  ASSERT_EQ(fm_sheet_get_display_text(wb.handle, 0, 0, 0, &text, &status), 0);
  EXPECT_STREQ(text, "¥5");
  fm_effective_style_info_t style = FM_STRUCT_INIT(fm_effective_style_info_t);
  ASSERT_EQ(fm_sheet_get_effective_style(wb.handle, 0, 0, 0, &style), 0);
  EXPECT_STREQ(style.number_format, "$0");
  EXPECT_EQ(SavedA1Code(wb.handle), "\"¥\"0");
  // A save leaves the read-back view as entered.
  EXPECT_EQ(NumFmtCode(wb.handle, id), "$0");
}

TEST(FormulonCApiStyles, CurrencySignSavesEachLocalesSymbol) {
  const std::pair<const char*, const char*> rows[] = {
      {"mac-365-ja_JP", "\"¥\"0"}, {"mac-365-en_US", "\"$\"0"},  {"mac-365-de_DE", "\"€\"0"},
      {"mac-365-fr_FR", "\"€\"0"}, {"mac-365-zh_CN", "\"¥\"0"},  {"mac-365-ko_KR", "\"₩\"0"},
      {"mac-365-th_TH", "\"฿\"0"}, {"mac-365-ru_RU", "\"₽\"0"},  {"mac-365-zh_TW", "\"$\"0"},
      {"mac-365-it_IT", "\"€\"0"}, {"mac-365-es_ES", "\"€\"0"},  {"mac-365-nl_NL", "\"€\"0"},
      {"mac-365-es_MX", "\"$\"0"}, {"mac-365-pt_BR", "\"R$\"0"},
  };
  for (const auto& [profile, saved] : rows) {
    WorkbookGuard wb;
    ASSERT_NO_FATAL_FAILURE(FormatA1(wb, profile, "$0"));
    EXPECT_EQ(SavedA1Code(wb.handle), saved) << profile;
  }
}

// Each currency sign is read on its own; the rest of the code saves as it would without one.
TEST(FormulonCApiStyles, EachCurrencySignSavesTheSymbol) {
  const std::pair<const char*, const char*> rows[] = {
      {"$$0", "\"¥\"\"¥\"0"},
      {"$0;-$0", "\"¥\"0;\\-\"¥\"0"},
  };
  for (const auto& [typed, saved] : rows) {
    WorkbookGuard wb;
    ASSERT_NO_FATAL_FAILURE(FormatA1(wb, "mac-365-ja_JP", typed));
    EXPECT_EQ(SavedA1Code(wb.handle), saved) << typed;
  }
}

// A `$` escaped, after `_` or `*`, bracketed or in longer quoted text is not the currency.
TEST(FormulonCApiStyles, CurrencySignInOtherTokensIsKeptAsTyped) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
  std::uint32_t currency = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "$0", &currency), 0);
  for (const char* typed : {"\"US$\"0", "\"$ \"0", "\"$$\"0", "_$0", "*$0", "\\$0", "[$$-409]0"}) {
    std::uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, typed, &id), 0) << typed;
    EXPECT_NE(id, currency) << typed;
    EXPECT_EQ(NumFmtCode(wb.handle, id), typed) << typed;
  }
}

// An unclosed quote is no currency sign: the code is refused as typed, a held symbol code notwithstanding.
TEST(FormulonCApiStyles, UnclosedQuoteHoldingTheSignIsRefused) {
  for (const bool held : {false, true}) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
    std::uint32_t literal = 0;
    if (held) {
      ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0\"¥\"", &literal), 0);
    }
    std::uint32_t out = 0xBEEFU;
    EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0\"$x", &out), FM_STATUS_INVALID_ARGUMENT) << held;
    EXPECT_EQ(out, 0xBEEFU) << held;
  }
}

// The currency `$0` and a held literal `"¥"0` are two codes, in either order, as Excel keeps them.
TEST(FormulonCApiStyles, CurrencyCodeAndTheSymbolLiteralAreTwoIds) {
  for (const bool literal_first : {true, false}) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
    std::uint32_t literal = 0;
    std::uint32_t currency = 0;
    if (literal_first) {
      ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "\"¥\"0", &literal), 0);
    }
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "$0", &currency), 0);
    if (!literal_first) {
      ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "\"¥\"0", &literal), 0);
    }
    EXPECT_NE(literal, currency) << literal_first;
    EXPECT_EQ(NumFmtCode(wb.handle, literal), "\"¥\"0");
    EXPECT_EQ(NumFmtCode(wb.handle, currency), "$0");
  }
}

// ja-JP entry reads `￥` as `\`, which escapes the character after it.
TEST(FormulonCApiStyles, JaEntryReadsFullwidthYenAsBackslash) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
  std::uint32_t yen = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "￥$0", &yen), 0);
  EXPECT_EQ(NumFmtCode(wb.handle, yen), "\\$0");
  std::uint32_t escaped = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "\\$0", &escaped), 0);
  EXPECT_EQ(escaped, yen);
}

// Under ja-JP a typed `0￥` reads as `0\`, an escape with nothing after it, and is refused also when the book holds
// a file-written `0￥`.
TEST(FormulonCApiStyles, JaTypedTrailingYenIsRefusedOverAHeldOne) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
  ASSERT_NO_FATAL_FAILURE(
      LoadParsedStyles(wb.handle, StylesWithNumFmts("<numFmt numFmtId=\"164\" formatCode=\"0￥\"/>").c_str()));
  ASSERT_EQ(NumFmtCode(wb.handle, 164U), "0￥");
  std::uint32_t out = 0xBEEFU;
  EXPECT_EQ(fm_workbook_add_number_format(wb.handle, "0￥", &out), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(out, 0xBEEFU);
}

// Under ja-JP `￥` escapes the `#` after it, so the comma that follows is literal text, saved `\,`, as Excel does.
TEST(FormulonCApiStyles, JaYenBeforeAGroupedCodeKeepsTheCommaLiteral) {
  const std::pair<const char*, const char*> rows[] = {
      {"￥#,##0", "\\#\\,##0"},
      {"￥#,##0;￥-#,##0", "\\#\\,##0;\\-#,##0"},
  };
  for (const auto& [typed, saved] : rows) {
    WorkbookGuard wb;
    ASSERT_NO_FATAL_FAILURE(FormatA1(wb, "mac-365-ja_JP", typed));
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 45356.0), 0);
    const char* text = nullptr;
    int32_t status = 0;
    ASSERT_EQ(fm_sheet_get_display_text(wb.handle, 0, 0, 0, &text, &status), 0);
    EXPECT_STREQ(text, "#,45356") << typed;
    EXPECT_EQ(SavedA1Code(wb.handle), saved) << typed;
  }
}

// A currency code takes the built-in whose en-US code it is, its `"$"` spelling included; one matching only the
// locale's rendering of a built-in is a custom code, read back as Excel's NumberFormat spells it.
TEST(FormulonCApiStyles, CurrencyCodeTakesTheBuiltinWhoseCodeItIs) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
  for (const char* typed : {"$#,##0_);($#,##0)", "\"$\"#,##0_);\\(\"$\"#,##0\\)"}) {
    std::uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, typed, &id), 0) << typed;
    EXPECT_EQ(id, 5U) << typed;
  }
  std::uint32_t id = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "$#,##0;$\\-#,##0", &id), 0);
  EXPECT_GE(id, 164U);
  EXPECT_EQ(NumFmtCode(wb.handle, id), "$#,##0;$-#,##0");
}

// A differential format set with a currency code reads it back as entered and holds the symbol it renders with.
TEST(FormulonCApiStyles, DxfCurrencyCodeReadsBackAsEntered) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
  fm_dxf_t dxf{};
  dxf.number_format = "$0";
  uint32_t dxf_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &dxf_index), 0);
  fm_dxf_t got{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, dxf_index, &got), 0);
  ASSERT_NE(got.number_format, nullptr);
  EXPECT_STREQ(got.number_format, "$0");
  const formulon::StylesTable& styles = wb.handle->workbook().styles();
  ASSERT_LT(dxf_index, styles.dxfs.size());
  EXPECT_EQ(styles.dxfs[dxf_index].num_fmt_code, "\"¥\"0");
}

// A batch reuses a held code a save writes alike, and a code it added itself, as the single add does.
TEST(FormulonCApiStyles, AddBatchNumFmtReusesACodeSavedAlike) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t held = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "d,", &held), 0);
  const char* const codes[] = {"d\\,", "h,", "h\\,", "$0", "\"$\"0"};
  uint32_t ids[] = {0xFFFFU, 0xFFFFU, 0xFFFFU, 0xFFFFU, 0xFFFFU};
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.num_fmt_codes = codes;
  batch.num_fmt_count = 5U;
  batch.num_fmt_ids = ids;
  ASSERT_EQ(fm_workbook_add_batch(wb.handle, &batch), 0);
  EXPECT_EQ(ids[0], held);
  EXPECT_EQ(ids[2], ids[1]);
  EXPECT_EQ(ids[4], ids[3]);
  EXPECT_EQ(NumFmtCode(wb.handle, ids[3]), "$0");
}

// Excel's id 37 is `#,##0_);(#,##0)` in these locales, so reading it back and adding it selects 37.
TEST(FormulonCApiStyles, Id37ReadsTheCodeThatSelectsIt) {
  for (const char* profile :
       {"mac-365-fr_FR", "mac-365-zh_CN", "mac-365-ko_KR", "mac-365-th_TH", "mac-365-zh_TW", "mac-365-nl_NL"}) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0);
    const std::string code = NumFmtCode(wb.handle, 37U);
    EXPECT_EQ(code, "#,##0_);(#,##0)") << profile;
    std::uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, code.c_str(), &id), 0) << profile;
    EXPECT_EQ(id, 37U) << profile;
  }
}

namespace {

// A styles part holding the file-written codes `$0` (164), `"$"0` (165), `\$0` (166) and `#,##0$` (170), with cell
// formats 1..4 on them in that order.
constexpr char kHeldDollarStyles[] =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
    "<numFmts count=\"4\"><numFmt numFmtId=\"164\" formatCode=\"$0\"/>"
    "<numFmt numFmtId=\"165\" formatCode=\"&quot;$&quot;0\"/><numFmt numFmtId=\"166\" formatCode=\"\\$0\"/>"
    "<numFmt numFmtId=\"170\" formatCode=\"#,##0$\"/></numFmts>"
    "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>"
    "<fill><patternFill patternType=\"gray125\"/></fill></fills>"
    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
    "<cellXfs count=\"5\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
    "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"166\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"170\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>"
    "</styleSheet>";

// The number-format id of the cell at `row` in column A of a loaded book.
std::uint32_t LoadedCellNumFmtId(fm_workbook_t* wb, std::uint32_t row) {
  std::uint32_t xf = 0;
  EXPECT_EQ(GetCellXfIndex(wb, 0, row, 0, &xf), 0);
  const formulon::StylesTable& styles = wb->workbook().styles();
  return xf < styles.cell_xfs.size() ? styles.cell_xfs[xf].num_fmt_id : 0U;
}

}  // namespace

// A file-written bare `$` is a literal `$` in every locale, as Excel reads it: `$0` shows `$45356` and saves as `\$0`,
// sharing one record with a held `\$0` where both are held (measured outside ja-JP); a held `"$"0` keeps its own
// record, and `#,##0$` saves as `#,##0\$`.
TEST(FormulonCApiStyles, HeldBareDollarIsALiteralInEveryLocale) {
  const std::pair<const char*, const char*> rows[] = {
      {"mac-365-ja_JP", "45,356$"}, {"mac-365-en_US", "45,356$"}, {"mac-365-de_DE", "45.356$"},
      {"mac-365-fr_FR", "45 356$"}, {"mac-365-zh_CN", "45,356$"}, {"mac-365-ko_KR", "45,356$"},
      {"mac-365-th_TH", "45,356$"}, {"mac-365-ru_RU", "45 356$"}, {"mac-365-zh_TW", "45,356$"},
      {"mac-365-it_IT", "45.356$"}, {"mac-365-es_ES", "45.356$"}, {"mac-365-nl_NL", "45.356$"},
      {"mac-365-es_MX", "45,356$"}, {"mac-365-pt_BR", "45.356$"},
  };
  for (const auto& [profile, grouped] : rows) {
    SCOPED_TRACE(profile);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0);
    ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(wb.handle, kHeldDollarStyles));
    for (std::uint32_t row = 0; row < 4U; ++row) {
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, row, 0, 45356.0), 0);
      ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, row, 0, row + 1U), 0);
    }
    const std::string shown[] = {"$45356", "$45356", "$45356", grouped};
    for (std::uint32_t row = 0; row < 4U; ++row) {
      const char* text = nullptr;
      int32_t status = 0;
      ASSERT_EQ(fm_sheet_get_display_text(wb.handle, 0, row, 0, &text, &status), 0);
      EXPECT_EQ(std::string(text), shown[row]) << row;
    }
    for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
      SCOPED_TRACE(format);
      BufferGuard saved;
      ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0);
      WorkbookGuard reloaded;
      ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
      const std::uint32_t dollar = LoadedCellNumFmtId(reloaded.handle, 0);
      const std::uint32_t quoted = LoadedCellNumFmtId(reloaded.handle, 1);
      EXPECT_EQ(NumFmtCode(reloaded.handle, dollar), "\\$0");
      EXPECT_EQ(NumFmtCode(reloaded.handle, LoadedCellNumFmtId(reloaded.handle, 2)), "\\$0");
      EXPECT_NE(quoted, dollar);
      EXPECT_EQ(NumFmtCode(reloaded.handle, quoted), "\"$\"0");
      EXPECT_EQ(NumFmtCode(reloaded.handle, LoadedCellNumFmtId(reloaded.handle, 3)), "#,##0\\$");
      if (std::string(profile) != "mac-365-ja_JP") {
        EXPECT_EQ(LoadedCellNumFmtId(reloaded.handle, 2), dollar);
        EXPECT_EQ(reloaded.handle->workbook().styles().num_fmts.size(), 3U);
      }
    }
  }
}

// Range.NumberFormat reads a custom code without the `\` before T J c f x + - ( ) > { | and keeps it before b Y : and
// `,`, in en-US and de-DE alike (Mac Excel 16.118); the saved formatCode keeps every `\`, and the code reads the same
// once loaded.
TEST(FormulonCApiStyles, NumFmtReadsBackAsExcelSpellsItAndSavesAsEntered) {
  const std::pair<const char*, const char*> rows[] = {
      {"0\\T", "0T"},           {"0\\J", "0J"},       {"0\\c", "0c"},   {"0\\f", "0f"},       {"0\\x", "0x"},
      {"0\\+", "0+"},           {"0\\)", "0)"},       {"0\\b", "0\\b"}, {"0\\Y", "0\\Y"},     {"0\\,0", "0\\,0"},
      {"0\"\\T\"", "0\"\\T\""}, {"0\\-", "0-"},       {"0\\(", "0("},   {"yyyy\\T", "yyyyT"}, {"0\\>", "0>"},
      {"yyyy\\{", "yyyy{"},     {"yyyy\\|", "yyyy|"}, {"0\\:", "0\\:"},
  };
  for (const char* profile : {"mac-365-en_US", "mac-365-de_DE"}) {
    SCOPED_TRACE(profile);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0);
    std::uint32_t row = 0;
    for (const auto& [entered, read] : rows) {
      SCOPED_TRACE(entered);
      uint32_t id = 0;
      ASSERT_EQ(fm_workbook_add_number_format(wb.handle, entered, &id), 0) << fm_get_last_error_message();
      EXPECT_EQ(NumFmtCode(wb.handle, id), read);
      uint32_t again = 0;
      ASSERT_EQ(fm_workbook_add_number_format(wb.handle, entered, &again), 0);
      EXPECT_EQ(again, id);
      fm_cell_xf_t xf{};
      xf.num_fmt_id = id;
      xf.apply_number_format = FM_TRISTATE_TRUE;
      std::uint32_t xf_index = 0;
      ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &xf_index), 0);
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, row, 0, 1.0), 0);
      ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, row, 0, xf_index), 0);
      ++row;
    }
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
    const std::string styles_xml = ExtractStylesXml(saved);
    EXPECT_NE(styles_xml.find("formatCode=\"0\\T\""), std::string::npos) << styles_xml;
    EXPECT_NE(styles_xml.find("formatCode=\"0\\x\""), std::string::npos) << styles_xml;
    for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
      SCOPED_TRACE(format);
      BufferGuard bytes;
      ASSERT_EQ(fm_workbook_save(wb.handle, format, &bytes.data, &bytes.len), 0);
      WorkbookGuard reloaded;
      ASSERT_EQ(fm_workbook_load(bytes.data, bytes.len, nullptr, &reloaded.handle), 0);
      for (std::uint32_t r = 0; r < row; ++r) {
        EXPECT_EQ(NumFmtCode(reloaded.handle, LoadedCellNumFmtId(reloaded.handle, r)), rows[r].second) << rows[r].first;
      }
    }
  }
}

// Excel saves `0<` as `0\<` and reads both back as `0<`, so the two entries share one id and one saved code
// (Mac Excel ja-JP).
TEST(FormulonCApiStyles, NumFmtEntriesThatSaveAlikeShareAnId) {
  for (const auto& [first, second] : {std::pair<const char*, const char*>{"0\\<", "0<"}, {"0<", "0\\<"}}) {
    SCOPED_TRACE(first);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile("mac-365-ja_JP", &wb.handle), 0);
    uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, first, &id), 0) << fm_get_last_error_message();
    EXPECT_EQ(NumFmtCode(wb.handle, id), "0<");
    uint32_t again = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, second, &again), 0) << fm_get_last_error_message();
    EXPECT_EQ(again, id);
    fm_cell_xf_t xf{};
    xf.num_fmt_id = id;
    xf.apply_number_format = FM_TRISTATE_TRUE;
    std::uint32_t xf_index = 0;
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &xf_index), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);
    ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, 0, 0, xf_index), 0);
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
    const std::string styles_xml = ExtractStylesXml(saved);
    const std::size_t at = styles_xml.find("formatCode=\"0\\&lt;\"");
    ASSERT_NE(at, std::string::npos) << styles_xml;
    EXPECT_EQ(styles_xml.find("formatCode=\"0\\&lt;\"", at + 1U), std::string::npos) << styles_xml;
    EXPECT_EQ(styles_xml.find("formatCode=\"0&lt;\""), std::string::npos) << styles_xml;
  }
}
