// The AM/PM names a cell writes for built-in time ids 18 and 19.

#include <cstdint>
#include <string>

#include "formulon_c_styles_test_helpers.h"

namespace {

constexpr double kMorning = 45356.25;
constexpr double kEvening = 45356.75;

// Styles whose cell formats 1 and 2 show ids 18 and 19, with no record of the book's own on either id.
constexpr const char* kTimeIdStyles =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
    "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>"
    "<fill><patternFill patternType=\"gray125\"/></fill></fills>"
    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
    "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
    "<xf numFmtId=\"18\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"19\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>"
    "</styleSheet>";

// The text A1 shows holding `value` on cell format `xf`.
std::string Shown(fm_workbook_t* wb, double value, std::uint32_t xf) {
  EXPECT_EQ(fm_sheet_set_number(wb, 0, 0, 0, value), 0);
  EXPECT_EQ(fm_sheet_set_cell_xf_index(wb, 0, 0, 0, xf), 0);
  const char* text = nullptr;
  int32_t status = 0;
  EXPECT_EQ(fm_sheet_get_display_text(wb, 0, 0, 0, &text, &status), 0);
  return text != nullptr ? std::string(text) : std::string();
}

}  // namespace

// es-MX writes `am` / `pm` for ids 18 and 19 where es-ES and en-US write their marker names, as Mac Excel does; the
// win-365 row follows the Mac rule.
TEST(FormulonCApiBuiltinTimeMeridiem, BuiltinTimeIdsWriteTheLocalesNames) {
  struct Row {
    const char* profile;
    const char* am18;
    const char* pm18;
    const char* am19;
    const char* pm19;
  };
  const Row rows[] = {
      {"mac-365-es_MX", "6:00 am", "6:00 pm", "6:00:00 am", "6:00:00 pm"},
      {"win-365-es_MX", "6:00 am", "6:00 pm", "6:00:00 am", "6:00:00 pm"},
      {"mac-365-es_ES", "6:00 a.\u202Fm.", "6:00 p.\u202Fm.", "6:00:00 a.\u202Fm.", "6:00:00 p.\u202Fm."},
      {"mac-365-en_US", "6:00 AM", "6:00 PM", "6:00:00 AM", "6:00:00 PM"},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.profile);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile(row.profile, &wb.handle), 0);
    ASSERT_NO_FATAL_FAILURE(LoadParsedStyles(wb.handle, kTimeIdStyles));
    EXPECT_EQ(Shown(wb.handle, kMorning, 1U), row.am18);
    EXPECT_EQ(Shown(wb.handle, kEvening, 1U), row.pm18);
    EXPECT_EQ(Shown(wb.handle, kMorning, 2U), row.am19);
    EXPECT_EQ(Shown(wb.handle, kEvening, 2U), row.pm19);
  }
}
