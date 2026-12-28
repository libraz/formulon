//
// Stable C ABI tests for the named-cell-style surface
// (`fm_workbook_get_cell_style_count` / `fm_workbook_get_cell_style_at` and
// the parallel `fm_workbook_get_cell_style_xf_at*` accessors). The actual
// reader/writer round-trip lives in the integration suite; these tests
// exercise the boundary's null / range guards and the empty-workbook
// behaviour.

#include <cstdint>
#include <cstring>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "io/xlsb/record.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"

namespace {

static_assert(sizeof(fm_cell_style_t) == (sizeof(void*) == 4U ? 24U : 32U), "fm_cell_style_t ABI layout changed");

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
constexpr fm_status_t kNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

/// `builtin_id` for a custom style, which carries no `builtinId`.
constexpr int32_t kCustomStyle = -1;

fm_cell_style_t StyleRecord(const char* name, uint32_t xf_id, int32_t builtin_id) {
  fm_cell_style_t record{};
  record.name = name;
  record.style_xf_index = xf_id;
  record.has_builtin_id = builtin_id != kCustomStyle ? 1 : 0;
  record.builtin_id = builtin_id != kCustomStyle ? builtin_id : 0;
  return record;
}

/// Returns the index of the named style, or `UINT32_MAX` when absent.
uint32_t FindStyle(fm_workbook_t* wb, const char* name, fm_cell_style_t* out) {
  std::size_t count = 0;
  EXPECT_EQ(fm_workbook_get_cell_style_count(wb, &count), 0);
  for (uint32_t i = 0; i < count; ++i) {
    EXPECT_EQ(fm_workbook_get_cell_style_at(wb, i, out), 0);
    if (std::strcmp(out->name, name) == 0) {
      return i;
    }
  }
  return UINT32_MAX;
}

/// Adds a named-style xf distinct from Normal's (a bold font and a date format).
uint32_t AddBoldDateStyleXf(fm_workbook_t* wb, std::uint32_t* out_font) {
  fm_font_t font{};
  font.name = "Calibri";
  font.size_pt = 11.0;
  font.has_size_pt = 1;
  font.bold = 1;
  font.has_bold = 1;
  EXPECT_EQ(fm_workbook_add_font(wb, &font, out_font), 0);
  fm_cell_xf_t xf{};
  xf.font_index = static_cast<uint32_t>(*out_font);
  xf.num_fmt_id = 14;
  std::uint32_t xf_id = 0;
  EXPECT_EQ(fm_workbook_add_cell_style_xf(wb, &xf, &xf_id), 0);
  return static_cast<uint32_t>(xf_id);
}

constexpr std::uint16_t kBrtStyle = 48;
// BrtStyle: ixf (u32), grbitObj1 (u16), iStyBuiltIn (u8), iLevel (u8), then the name.
constexpr std::size_t kBrtStyleBuiltinOffset = 6;
constexpr std::size_t kBrtStyleLevelOffset = 7;
constexpr std::int32_t kGoodBuiltin = 26;
constexpr std::int32_t kRowLevel = 1;
constexpr std::int32_t kSavedLevel = 1;

/// A workbook carrying a changed `Good` and a `RowLevel_2` at `kSavedLevel`, saved as `format`.
std::vector<std::uint8_t> SaveLevelAndGoodStyles(int32_t format) {
  WorkbookGuard wb;
  EXPECT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_style_t good = StyleRecord("Good", 0U, kGoodBuiltin);
  good.custom_builtin = 1;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &good), 0);
  fm_cell_style_t level = StyleRecord("RowLevel_2", 0U, kRowLevel);
  level.outline_level = kSavedLevel;
  level.custom_builtin = 1;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &level), 0);
  std::uint8_t* data = nullptr;
  std::size_t len = 0;
  EXPECT_EQ(fm_workbook_save(wb.handle, format, &data, &len), 0);
  std::vector<std::uint8_t> bytes(data, data + len);
  fm_buffer_destroy(data);
  return bytes;
}

/// `text` with its one `from` replaced by `to`.
std::string ReplaceOnce(std::string text, const std::string& from, const std::string& to) {
  const std::size_t at = text.find(from);
  EXPECT_NE(at, std::string::npos) << from;
  EXPECT_EQ(text.find(from, at + 1U), std::string::npos) << from;
  if (at != std::string::npos) {
    text.replace(at, from.size(), to);
  }
  return text;
}

/// The saved xlsx with `Good` storing builtinId `builtin` and `RowLevel_2` storing iLevel `level`.
std::vector<std::uint8_t> XlsxWithStoredStyles(const std::vector<std::uint8_t>& pkg, int builtin, int level) {
  std::string styles;
  EXPECT_TRUE(formulon::test::extract_part(formulon::test::span_of(pkg), "xl/styles.xml", &styles));
  styles = ReplaceOnce(styles, "builtinId=\"" + std::to_string(kGoodBuiltin) + "\"",
                       "builtinId=\"" + std::to_string(builtin) + "\"");
  styles =
      ReplaceOnce(styles, "iLevel=\"" + std::to_string(kSavedLevel) + "\"", "iLevel=\"" + std::to_string(level) + "\"");
  return formulon::test::replace_part(formulon::test::span_of(pkg), "xl/styles.xml", styles);
}

/// The saved xlsb with `Good` storing iStyBuiltIn `builtin` and `RowLevel_2` storing iLevel `level`.
std::vector<std::uint8_t> XlsbWithStoredStyles(const std::vector<std::uint8_t>& pkg, std::uint8_t builtin,
                                               std::uint8_t level) {
  std::string styles;
  EXPECT_TRUE(formulon::test::extract_part(formulon::test::span_of(pkg), "xl/styles.bin", &styles));
  std::vector<std::uint8_t> bytes(styles.begin(), styles.end());
  int rewritten = 0;
  for (const auto& record : formulon::io::xlsb::split_records(bytes)) {
    if (record.type != kBrtStyle || record.payload.size <= kBrtStyleLevelOffset) {
      continue;
    }
    const std::size_t at = static_cast<std::size_t>(record.payload.data - bytes.data());
    if (record.payload.data[kBrtStyleBuiltinOffset] == kGoodBuiltin) {
      bytes[at + kBrtStyleBuiltinOffset] = builtin;
      ++rewritten;
    } else if (record.payload.data[kBrtStyleBuiltinOffset] == kRowLevel &&
               record.payload.data[kBrtStyleLevelOffset] == kSavedLevel) {
      bytes[at + kBrtStyleLevelOffset] = level;
      ++rewritten;
    }
  }
  EXPECT_EQ(rewritten, 2);
  return formulon::test::replace_part(formulon::test::span_of(pkg), "xl/styles.bin",
                                      std::string(bytes.begin(), bytes.end()));
}

/// Reads style `name`, hands it back to `fm_workbook_set_cell_style`, and expects it to read back unchanged.
void ExpectStyleSurvivesItsOwnRoundTrip(fm_workbook_t* wb, const char* name) {
  int32_t present = 0;
  fm_cell_style_t read{};
  ASSERT_EQ(fm_workbook_get_cell_style(wb, name, &present, &read), 0);
  ASSERT_EQ(present, 1) << name;
  const std::string kept_name = read.name;
  read.name = kept_name.c_str();
  EXPECT_EQ(fm_workbook_set_cell_style(wb, &read), 0) << name << ": " << fm_get_last_error_message();
  fm_cell_style_t reread{};
  ASSERT_EQ(fm_workbook_get_cell_style(wb, name, &present, &reread), 0);
  EXPECT_EQ(reread.has_builtin_id, read.has_builtin_id) << name;
  EXPECT_EQ(reread.builtin_id, read.builtin_id) << name;
  EXPECT_EQ(reread.outline_level, read.outline_level) << name;
}

}  // namespace

TEST(FormulonCApiNamedStyles, FreshWorkbookHasSeededNormalStyle) {
  // A new workbook seeds Excel's minimum style table, which includes the
  // `Normal` named style and its `<cellStyleXfs>` entry. Before that seed
  // the pair existed only in the serialized document, so a caller could not
  // reference it without a save/load cycle.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t cs_count = 99;
  std::size_t cs_xf_count = 99;
  EXPECT_EQ(fm_workbook_get_cell_style_count(wb.handle, &cs_count), 0);
  EXPECT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &cs_xf_count), 0);
  EXPECT_EQ(cs_count, 1U);
  EXPECT_EQ(cs_xf_count, 1U);

  fm_cell_style_t normal{};
  ASSERT_EQ(fm_workbook_get_cell_style_at(wb.handle, 0, &normal), 0);
  ASSERT_NE(normal.name, nullptr);
  EXPECT_STREQ(normal.name, "Normal");
  EXPECT_EQ(normal.has_builtin_id, 1);
  EXPECT_EQ(normal.builtin_id, 0);
}

TEST(FormulonCApiNamedStyles, IndexOutOfRangeReturnsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_style_t cs{};
  fm_cell_xf_t xf{};
  // Index 0 is the seeded `Normal` style; index 1 is past both tables.
  EXPECT_EQ(fm_workbook_get_cell_style_at(wb.handle, 1, &cs),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIndexOutOfRange));
  EXPECT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, 1, &xf),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIndexOutOfRange));
}

TEST(FormulonCApiNamedStyles, NullArgsReturnBindingNullPointer) {
  fm_cell_style_t cs{};
  fm_cell_xf_t xf{};
  std::size_t count = 0;
  EXPECT_EQ(fm_workbook_get_cell_style_count(nullptr, &count),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_cell_style_xf_count(nullptr, &count),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_cell_style_at(nullptr, 0, &cs),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_cell_style_xf_at(nullptr, 0, &xf),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_workbook_get_cell_style_count(wb.handle, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_cell_style_at(wb.handle, 0, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, 0, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
}

TEST(FormulonCApiNamedStyles, RoundTripPreservesSeededNamedStyles) {
  // The seeded `Normal` pair must survive a save/load cycle unchanged -
  // the writer must not duplicate it while synthesizing its own default.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  std::size_t live_cs_count = 99;
  std::size_t live_cs_xf_count = 99;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &live_cs_count), 0);
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &live_cs_xf_count), 0);
  EXPECT_EQ(live_cs_count, 1U);
  EXPECT_EQ(live_cs_xf_count, 1U);

  uint8_t* saved_data = nullptr;
  size_t saved_len = 0;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved_data, &saved_len), 0);

  WorkbookGuard wb2;
  ASSERT_EQ(fm_workbook_load(saved_data, saved_len, nullptr, &wb2.handle), 0);
  fm_buffer_destroy(saved_data);

  std::size_t cs_count = 99;
  std::size_t cs_xf_count = 99;
  EXPECT_EQ(fm_workbook_get_cell_style_count(wb2.handle, &cs_count), 0);
  EXPECT_EQ(fm_workbook_get_cell_style_xf_count(wb2.handle, &cs_xf_count), 0);
  EXPECT_EQ(cs_count, 1U);
  EXPECT_EQ(cs_xf_count, 1U);

  fm_cell_style_t normal{};
  ASSERT_EQ(fm_workbook_get_cell_style_at(wb2.handle, 0, &normal), 0);
  ASSERT_NE(normal.name, nullptr);
  EXPECT_STREQ(normal.name, "Normal");
  EXPECT_EQ(normal.style_xf_index, 0U);
  EXPECT_EQ(normal.builtin_id, 0);
  EXPECT_EQ(normal.outline_level, 0);
  EXPECT_EQ(normal.hidden, 0);
  EXPECT_EQ(normal.custom_builtin, 0);

  fm_cell_xf_t normal_xf{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb2.handle, 0, &normal_xf), 0);
  EXPECT_EQ(normal_xf.font_index, 0U);
  EXPECT_EQ(normal_xf.fill_index, 0U);
  EXPECT_EQ(normal_xf.border_index, 0U);
  EXPECT_EQ(normal_xf.num_fmt_id, 0U);
  EXPECT_EQ(normal_xf.alignment.horizontal, 0);
  EXPECT_EQ(normal_xf.alignment.vertical, 2);
  EXPECT_EQ(normal_xf.alignment.wrap_text, 0);
}

TEST(FormulonCApiNamedStyles, BuiltinId53RoundTrips) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font = 0;
  const uint32_t xf_id = AddBoldDateStyleXf(wb.handle, &font);
  // Marked changed so the save keeps it although no cell uses it.
  fm_cell_style_t record = StyleRecord("Explanatory Text", xf_id, 53U);
  record.custom_builtin = 1;
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);

  uint8_t* saved_data = nullptr;
  size_t saved_len = 0;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved_data, &saved_len), 0);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved_data, saved_len, nullptr, &loaded.handle), 0);
  fm_buffer_destroy(saved_data);

  fm_cell_style_t reread{};
  ASSERT_NE(FindStyle(loaded.handle, "Explanatory Text", &reread), UINT32_MAX);
  EXPECT_EQ(reread.builtin_id, 53);
}

TEST(FormulonCApiNamedStyles, SetCellStyleCarriesEveryFieldAndReplacesByName) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font = 0;
  const uint32_t xf_id = AddBoldDateStyleXf(wb.handle, &font);
  fm_cell_style_t record = StyleRecord("RowLevel_4", xf_id, 1U);
  record.outline_level = 3;
  record.hidden = 1;
  record.custom_builtin = 1;
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);

  uint8_t* saved_data = nullptr;
  size_t saved_len = 0;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved_data, &saved_len), 0);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved_data, saved_len, nullptr, &loaded.handle), 0);
  fm_buffer_destroy(saved_data);
  fm_cell_style_t reread{};
  ASSERT_NE(FindStyle(loaded.handle, "RowLevel_4", &reread), UINT32_MAX);
  EXPECT_EQ(reread.style_xf_index, xf_id);
  EXPECT_EQ(reread.builtin_id, 1);
  EXPECT_EQ(reread.outline_level, 3);
  EXPECT_EQ(reread.hidden, 1);
  EXPECT_EQ(reread.custom_builtin, 1);

  // Setting the same name again updates the style in place instead of appending;
  // a built-in keeps its id and outline level, everything else comes from the record.
  std::size_t before = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &before), 0);
  const fm_cell_style_t replacement = StyleRecord("RowLevel_4", 0U, kCustomStyle);
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &replacement), 0);
  std::size_t after = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &after), 0);
  EXPECT_EQ(after, before);
  ASSERT_NE(FindStyle(wb.handle, "RowLevel_4", &reread), UINT32_MAX);
  EXPECT_EQ(reread.style_xf_index, 0U);
  EXPECT_EQ(reread.has_builtin_id, 1);
  EXPECT_EQ(reread.builtin_id, 1);
  EXPECT_EQ(reread.outline_level, 3);
  EXPECT_EQ(reread.hidden, 0);
  EXPECT_EQ(reread.custom_builtin, 0);
}

TEST(FormulonCApiNamedStyles, SetCellStyleRejectsInvalidRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_style_t record = StyleRecord("Styled", 0U, kCustomStyle);
  EXPECT_EQ(fm_workbook_set_cell_style(nullptr, &record), kNullPointer);
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, nullptr), kNullPointer);
  record.name = nullptr;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), kNullPointer);
  record.name = "";
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), kInvalidArgument);

  record = StyleRecord("Styled", 1U, kCustomStyle);
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIndexOutOfRange));
  for (const std::int32_t builtin_id : {54, -2, INT32_MIN}) {
    record = StyleRecord("Styled", 0U, 16U);
    record.builtin_id = builtin_id;
    EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), kInvalidArgument) << builtin_id;
  }
  record = StyleRecord("Styled", 0U, 53U);
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);

  // An outline level belongs to RowLevel_n / ColLevel_n only, and stops at 6.
  record = StyleRecord("ColLevel_7", 0U, 2U);
  record.outline_level = 6;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);
  record.outline_level = 7;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), kInvalidArgument);
  for (const std::int32_t level : {-1, INT32_MIN}) {
    record = StyleRecord("ColLevel_7", 0U, 2U);
    record.outline_level = level;
    EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), kInvalidArgument) << level;
  }
  record = StyleRecord("Heading 1", 0U, 16U);
  record.outline_level = 1;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), kInvalidArgument);
  record.outline_level = 0;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);
}

TEST(FormulonCApiNamedStyles, RemoveCellStyleRepointsXfs) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t bold = 0;
  const uint32_t xf_id = AddBoldDateStyleXf(wb.handle, &bold);
  const fm_cell_style_t record = StyleRecord("Dated", xf_id, kCustomStyle);
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);

  // The font is the cell's own (apply_font); the number format is inherited.
  fm_cell_xf_t cell_xf{};
  cell_xf.style_xf_index = xf_id;
  cell_xf.font_index = static_cast<uint32_t>(bold);
  cell_xf.num_fmt_id = 14;
  cell_xf.apply_font = FM_TRISTATE_TRUE;
  std::uint32_t cell_xf_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &cell_xf, &cell_xf_index), 0);

  std::size_t xf_count = 0;
  std::size_t style_xf_count = 0;
  std::size_t style_count = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &xf_count), 0);
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &style_xf_count), 0);
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &style_count), 0);

  ASSERT_EQ(fm_workbook_remove_cell_style(wb.handle, "Dated"), 0);

  fm_cell_xf_t reread{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, cell_xf_index, &reread), 0);
  EXPECT_EQ(reread.style_xf_index, 0U);
  EXPECT_EQ(reread.font_index, bold);
  EXPECT_EQ(reread.num_fmt_id, 0U);
  EXPECT_EQ(reread.apply_font, FM_TRISTATE_TRUE);
  EXPECT_EQ(reread.apply_number_format, FM_TRISTATE_FALSE);

  // Neither xf table is compacted; only the cellStyle record is gone.
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &count), 0);
  EXPECT_EQ(count, xf_count);
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &count), 0);
  EXPECT_EQ(count, style_xf_count);
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &count), 0);
  EXPECT_EQ(count, style_count - 1U);
  fm_cell_style_t found{};
  EXPECT_EQ(FindStyle(wb.handle, "Dated", &found), UINT32_MAX);
}

TEST(FormulonCApiNamedStyles, RemoveCellStyleKeepsXfsOfASharedStyleXf) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t bold = 0;
  const uint32_t xf_id = AddBoldDateStyleXf(wb.handle, &bold);
  const fm_cell_style_t first = StyleRecord("First", xf_id, kCustomStyle);
  const fm_cell_style_t second = StyleRecord("Second", xf_id, kCustomStyle);
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &first), 0);
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &second), 0);
  fm_cell_xf_t cell_xf{};
  cell_xf.style_xf_index = xf_id;
  cell_xf.font_index = static_cast<uint32_t>(bold);
  cell_xf.num_fmt_id = 14;
  std::uint32_t cell_xf_index = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &cell_xf, &cell_xf_index), 0);

  ASSERT_EQ(fm_workbook_remove_cell_style(wb.handle, "First"), 0);
  fm_cell_xf_t reread{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, cell_xf_index, &reread), 0);
  EXPECT_EQ(reread.style_xf_index, xf_id);
  EXPECT_EQ(reread.num_fmt_id, 14U);
}

TEST(FormulonCApiNamedStyles, RemoveCellStyleRejectsNormalAndUnknownNames) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_workbook_remove_cell_style(wb.handle, "Normal"), kInvalidArgument);
  EXPECT_EQ(fm_workbook_remove_cell_style(wb.handle, "Missing"), FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_workbook_remove_cell_style(nullptr, "Normal"), kNullPointer);
  EXPECT_EQ(fm_workbook_remove_cell_style(wb.handle, nullptr), kNullPointer);
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &count), 0);
  EXPECT_EQ(count, 1U);
}

TEST(FormulonCApiNamedStyles, CellStyleXfIndexPastTheEndNamesTheParameter) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_xf_count(wb.handle, &count), 0);
  fm_cell_xf_t xf{};
  EXPECT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, static_cast<uint32_t>(count), &xf),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIndexOutOfRange));
  EXPECT_NE(std::strstr(fm_get_last_error_context(), "cell_style_xf_index="), nullptr) << fm_get_last_error_context();
}

TEST(FormulonCApiNamedStyles, NamesCompareWithUnicodeCaseFolding) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t font = 0;
  const uint32_t xf_id = AddBoldDateStyleXf(wb.handle, &font);
  const fm_cell_style_t record = StyleRecord("\xC3\x84pfel", xf_id, kCustomStyle);  // "Äpfel"
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);
  std::size_t count_before = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &count_before), 0);

  int32_t present = 0;
  fm_cell_style_t read{};
  ASSERT_EQ(fm_workbook_get_cell_style(wb.handle, "\xC3\xA4pfel", &present, &read), 0);  // "äpfel"
  EXPECT_EQ(present, 1);
  EXPECT_STREQ(read.name, "\xC3\x84pfel");

  // Setting under the other case replaces the style instead of adding one.
  const fm_cell_style_t again = StyleRecord("\xC3\xA4pfel", xf_id, kCustomStyle);
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &again), 0);
  std::size_t count_after = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &count_after), 0);
  EXPECT_EQ(count_after, count_before);

  ASSERT_EQ(fm_workbook_remove_cell_style(wb.handle, "\xC3\x84PFEL"), 0);
  ASSERT_EQ(fm_workbook_get_cell_style(wb.handle, "\xC3\xA4pfel", &present, &read), 0);
  EXPECT_EQ(present, 0);
}

TEST(FormulonCApiCellStyleOutlineLevel, RoundTripsOutlineLevel) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_style_t record = StyleRecord("ColLevel_5", 0U, 2U);
  record.outline_level = 4;
  ASSERT_EQ(fm_workbook_set_cell_style(wb.handle, &record), 0);
  int32_t present = 0;
  fm_cell_style_t read{};
  ASSERT_EQ(fm_workbook_get_cell_style(wb.handle, "ColLevel_5", &present, &read), 0);
  ASSERT_EQ(present, 1);
  EXPECT_EQ(read.outline_level, 4);
  EXPECT_EQ(read.builtin_id, 2);
}

TEST(FormulonCApiNamedStyles, AStyleAFileStoresPastTheSettableRangeSurvivesItsOwnRoundTrip) {
  const std::vector<std::uint8_t> xlsx = SaveLevelAndGoodStyles(FM_WORKBOOK_FORMAT_XLSX);
  const std::vector<std::uint8_t> xlsb = SaveLevelAndGoodStyles(FM_WORKBOOK_FORMAT_XLSB);
  for (const int stored : {60, 254}) {
    const int level = stored == 60 ? 9 : 200;
    for (const std::vector<std::uint8_t>& bytes :
         {XlsxWithStoredStyles(xlsx, stored, level),
          XlsbWithStoredStyles(xlsb, static_cast<std::uint8_t>(stored), static_cast<std::uint8_t>(level))}) {
      WorkbookGuard wb;
      ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << stored;
      ExpectStyleSurvivesItsOwnRoundTrip(wb.handle, "Good");
      ExpectStyleSurvivesItsOwnRoundTrip(wb.handle, "RowLevel_2");
    }
  }
}

TEST(FormulonCApiNamedStyles, HasBuiltinIdOutsideZeroOrOneIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t before = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &before), 0);
  fm_cell_style_t record{};
  record.name = "Mine";
  record.has_builtin_id = 2;
  EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), FM_STATUS_INVALID_ARGUMENT);
  std::size_t after = 0;
  ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &after), 0);
  EXPECT_EQ(after, before);
}
