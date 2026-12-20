//
// fm_sheet_is_cell_stale: a formula cell whose value has not been computed
// since its inputs changed, under manual (or automatic-except-tables)
// calculation; always 0 under automatic. Excel's rule (Mac-measured): an edit
// leaves the formulas that read it stale, and every volatile with its
// dependents; a full recalc clears them all.

#include <cstdint>
#include <cstring>
#include <string>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"

namespace {

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

struct BufferGuard {
  uint8_t* data = nullptr;
  size_t len = 0;
  ~BufferGuard() { fm_buffer_destroy(data); }
  BufferGuard() = default;
  BufferGuard(const BufferGuard&) = delete;
  BufferGuard& operator=(const BufferGuard&) = delete;
};

bool Stale(const fm_workbook_t* wb, std::uint32_t row, std::uint32_t col, std::size_t sheet = 0) {
  int32_t stale = -1;
  EXPECT_EQ(fm_sheet_is_cell_stale(wb, sheet, row, col, &stale), FM_STATUS_OK);
  return stale == 1;
}

// A1 = 1, B1 = A1, C1 = B1, D1 = 1+1, recalculated, in manual mode.
void ManualChain(WorkbookGuard& wb) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 1.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0U, 1U, "=A1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0U, 2U, "=B1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0U, 3U, "=1+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
}

// The bytes of the ManualChain workbook after an edit of A1: B1 and C1 stale, D1 clean.
void SaveStaleChain(BufferGuard& saved) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_workbook_set_calc_on_save(wb.handle, 0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 2.0), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK);
}

std::string ProfileOf(const fm_workbook_t* wb) {
  const char* id = nullptr;
  EXPECT_EQ(fm_workbook_get_profile_id(wb, &id), FM_STATUS_OK);
  return id != nullptr ? id : "";
}

}  // namespace

// An edit leaves every formula that reads it, directly or through others, stale.
TEST(FormulonCApiCellStale, AnEditMarksTheFormulasThatReadIt) {
  WorkbookGuard wb;
  ManualChain(wb);
  EXPECT_FALSE(Stale(wb.handle, 0U, 1U));
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 2.0), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 0U, 0U));  // the edited value is not a formula
  EXPECT_TRUE(Stale(wb.handle, 0U, 1U));
  EXPECT_TRUE(Stale(wb.handle, 0U, 2U));
  EXPECT_FALSE(Stale(wb.handle, 0U, 3U));  // reads nothing that changed
}

// Any edit, even one nothing reads, leaves every volatile and the formulas reading one stale.
TEST(FormulonCApiCellStale, AnyEditLeavesVolatilesAndTheirDependentsStale) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1U, 0U, "=NOW()"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1U, 1U, "=A2+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1U, 2U, "=B2*2"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 1U, 0U));
  EXPECT_FALSE(Stale(wb.handle, 1U, 2U));
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5U, 5U, 9.0), FM_STATUS_OK);  // unrelated edit
  EXPECT_TRUE(Stale(wb.handle, 1U, 0U));
  EXPECT_TRUE(Stale(wb.handle, 1U, 1U));
  EXPECT_TRUE(Stale(wb.handle, 1U, 2U));
  EXPECT_FALSE(Stale(wb.handle, 0U, 1U));  // reads neither the edit nor a volatile
  EXPECT_FALSE(Stale(wb.handle, 0U, 3U));
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 1U, 0U));
  EXPECT_FALSE(Stale(wb.handle, 1U, 2U));
}

// A loaded manual-mode workbook reports the formulas its file marks for recalculation (ca), which a save writes on
// the stale ones, until its first recalc.
TEST(FormulonCApiCellStale, ALoadedManualBookReportsTheFormulasItsFileMarks) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_workbook_set_calc_on_save(wb.handle, 0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 2.0), FM_STATUS_OK);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), FM_STATUS_OK);
  EXPECT_TRUE(Stale(loaded.handle, 0U, 1U));
  EXPECT_TRUE(Stale(loaded.handle, 0U, 2U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 3U));
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(loaded.handle, 0U, 1U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 2U));
}

// A workbook saved fully calculated opens with nothing stale.
TEST(FormulonCApiCellStale, ALoadedCalculatedManualBookIsNotStale) {
  WorkbookGuard wb;
  ManualChain(wb);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(loaded.handle, 0U, 1U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 3U));
}

// A reader of a volatile that its file leaves unmarked opens current, beside the marked volatile and its marked
// reader; a recalc clears them.
TEST(FormulonCApiCellStale, ALoadedUnmarkedReaderOfAVolatileOpensCurrent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0U, 0U, "=1+0*NOW()"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0U, 1U, "=A1+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0U, 2U, "=IF(FALSE,A1,1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), FM_STATUS_OK);
  EXPECT_TRUE(Stale(loaded.handle, 0U, 0U));
  EXPECT_TRUE(Stale(loaded.handle, 0U, 1U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 2U));
  // An unrelated edit leaves the unmarked reader current; the marked ones stay stale.
  ASSERT_EQ(fm_sheet_set_number(loaded.handle, 0, 5U, 5U, 9.0), FM_STATUS_OK);
  EXPECT_TRUE(Stale(loaded.handle, 0U, 0U));
  EXPECT_TRUE(Stale(loaded.handle, 0U, 1U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 2U));
  ASSERT_EQ(fm_workbook_recalc(loaded.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(loaded.handle, 0U, 0U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 1U));
  EXPECT_FALSE(Stale(loaded.handle, 0U, 2U));
}

// A recalc clears what it computed: a viewport recalc its closure, a full recalc everything.
TEST(FormulonCApiCellStale, ARecalcClearsWhatItComputed) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 9U, 0U, "=A1*10"), FM_STATUS_OK);  // A10, far from the viewport
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 2.0), FM_STATUS_OK);
  const fm_cell_rect_t viewport{0U, 0U, 0U, 2U};  // A1:C1
  ASSERT_EQ(fm_sheet_recalc_viewport(wb.handle, 0, &viewport, nullptr), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 0U, 1U));
  EXPECT_FALSE(Stale(wb.handle, 0U, 2U));
  EXPECT_TRUE(Stale(wb.handle, 9U, 0U));
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 9U, 0U));
}

// A formula entered in manual mode is not computed on entry, so it is stale.
TEST(FormulonCApiCellStale, AFormulaEnteredInManualModeIsStale) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2U, 0U, "=A1+1"), FM_STATUS_OK);
  EXPECT_TRUE(Stale(wb.handle, 2U, 0U));
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 2U, 0U));
}

TEST(FormulonCApiCellStale, AutomaticCalculationIsNeverStale) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 2.0), FM_STATUS_OK);
  ASSERT_TRUE(Stale(wb.handle, 0U, 1U));
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 0U, 1U));
}

// A spill member is not a formula cell; its anchor carries the state.
TEST(FormulonCApiCellStale, ASpillMemberReadsNotStale) {
  WorkbookGuard wb;
  ManualChain(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4U, 0U, "=SEQUENCE(3)+A1"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 2.0), FM_STATUS_OK);
  EXPECT_TRUE(Stale(wb.handle, 4U, 0U));
  EXPECT_FALSE(Stale(wb.handle, 5U, 0U));
}

TEST(FormulonCApiCellStale, BoundaryArguments) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  int32_t stale = -1;
  EXPECT_EQ(fm_sheet_is_cell_stale(nullptr, 0, 0U, 0U, &stale), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_is_cell_stale(wb.handle, 0, 0U, 0U, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_is_cell_stale(wb.handle, 4, 0U, 0U, &stale), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_is_cell_stale(wb.handle, 0, 1048576U, 0U, &stale), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_sheet_is_cell_stale(wb.handle, 0, 0U, 16384U, &stale), FM_STATUS_INVALID_ARGUMENT);
  ASSERT_EQ(fm_sheet_is_cell_stale(wb.handle, 0, 7U, 7U, &stale), FM_STATUS_OK);
  EXPECT_EQ(stale, 0);  // an empty cell
}

// A profile given at load is assigned without dirtying anything: the stale set is the one the default load has.
TEST(FormulonCApiCellStale, ALoadProfileKeepsTheStaleSetAndIsAssigned) {
  BufferGuard saved;
  SaveStaleChain(saved);
  WorkbookGuard plain;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &plain.handle), FM_STATUS_OK);
  EXPECT_EQ(ProfileOf(plain.handle), "win-365-en_US");

  fm_load_options_spec_t spec = FM_STRUCT_INIT(fm_load_options_spec_t);
  spec.profile_id = "mac-365-ja_JP";
  WorkbookGuard profiled;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, &spec, &profiled.handle), FM_STATUS_OK);
  EXPECT_EQ(ProfileOf(profiled.handle), "mac-365-ja_JP");
  for (const std::uint32_t col : {0U, 1U, 2U, 3U}) {
    EXPECT_EQ(Stale(profiled.handle, 0U, col), Stale(plain.handle, 0U, col)) << col;
  }
  EXPECT_TRUE(Stale(profiled.handle, 0U, 1U));
  EXPECT_TRUE(Stale(profiled.handle, 0U, 2U));
  EXPECT_FALSE(Stale(profiled.handle, 0U, 3U));
}

// A NULL profile_id keeps the profile the load assigns, as a NULL spec does.
TEST(FormulonCApiCellStale, ALoadWithoutAProfileKeepsTheLoadDefault) {
  BufferGuard saved;
  SaveStaleChain(saved);
  fm_load_options_spec_t spec = FM_STRUCT_INIT(fm_load_options_spec_t);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, &spec, &wb.handle), FM_STATUS_OK);
  EXPECT_EQ(ProfileOf(wb.handle), "win-365-en_US");
}

// A set profile after the load still dirties every formula.
TEST(FormulonCApiCellStale, AProfileSetAfterALoadStillDirtiesEveryFormula) {
  BufferGuard saved;
  SaveStaleChain(saved);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &wb.handle), FM_STATUS_OK);
  EXPECT_FALSE(Stale(wb.handle, 0U, 3U));
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), FM_STATUS_OK);
  EXPECT_TRUE(Stale(wb.handle, 0U, 1U));
  EXPECT_TRUE(Stale(wb.handle, 0U, 2U));
  EXPECT_TRUE(Stale(wb.handle, 0U, 3U));
}

// The load options are validated: size, then the profile id; a refused load leaves `*out` NULL.
TEST(FormulonCApiCellStale, LoadOptionsAreValidated) {
  BufferGuard saved;
  SaveStaleChain(saved);
  fm_workbook_t* out = nullptr;

  fm_load_options_spec_t unknown = FM_STRUCT_INIT(fm_load_options_spec_t);
  unknown.profile_id = "not-a-profile";
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, &unknown, &out), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(out, nullptr);
  EXPECT_NE(std::strlen(fm_get_last_error_message()), 0U);

  fm_load_options_spec_t empty = FM_STRUCT_INIT(fm_load_options_spec_t);
  empty.profile_id = "";
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, &empty, &out), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(out, nullptr);

  fm_load_options_spec_t small = FM_STRUCT_INIT(fm_load_options_spec_t);
  small.struct_size = 4U;
  small.profile_id = "mac-365-ja_JP";
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, &small, &out), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(out, nullptr);

  fm_load_options_spec_t valid = FM_STRUCT_INIT(fm_load_options_spec_t);
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, &valid, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_workbook_load(nullptr, saved.len, &valid, &out), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_workbook_load(saved.data, 0, &valid, &out), FM_STATUS_INVALID_ARGUMENT);
}
