// Stable C ABI (`src/c_api/formulon_c.h`) end-to-end tests.
//
// The test driver is C++ for gtest convenience but everything it
// touches across the boundary is the pure-C surface declared in
// `formulon_c.h`.

#include <atomic>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <string>
#include <thread>
#include <vector>

#include "c_api/parts/common.h"
#include "formulon_c_out_index.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

TEST(FormulonCApi, CreateAndDestroy) {
  WorkbookGuard wb;
  EXPECT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_NE(wb.handle, nullptr);
  // create() always seeds a single Sheet1.
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, wb.handle), 1U);
  const char* name = nullptr;
  EXPECT_EQ(fm_workbook_get_sheet_name(wb.handle, 0, &name), 0);
  ASSERT_NE(name, nullptr);
  EXPECT_STREQ(name, "Sheet1");
}
TEST(FormulonCApi, CreateEmptyAndAddSheet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_empty(&wb.handle), 0);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, wb.handle), 0U);
  EXPECT_EQ(fm_workbook_add_sheet(wb.handle, "Data", append_position(wb.handle), ignored_index()), 0);
  EXPECT_EQ(fm_workbook_add_sheet(wb.handle, "Stats", append_position(wb.handle), ignored_index()), 0);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, wb.handle), 2U);

  const char* n0 = nullptr;
  const char* n1 = nullptr;
  ASSERT_EQ(fm_workbook_get_sheet_name(wb.handle, 0, &n0), 0);
  ASSERT_EQ(fm_workbook_get_sheet_name(wb.handle, 1, &n1), 0);
  EXPECT_STREQ(n0, "Data");
  EXPECT_STREQ(n1, "Stats");
}
TEST(FormulonCApi, AddSheetValidatesNameAndRejectsDuplicate) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_empty(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Data", append_position(wb.handle), ignored_index()), 0);
  // Duplicate (case-insensitive), forbidden character, and empty name are
  // all rejected now that the public add surface shares the rename
  // validator instead of silently accepting anything.
  EXPECT_NE(fm_workbook_add_sheet(wb.handle, "data", append_position(wb.handle), ignored_index()), 0);
  EXPECT_NE(fm_workbook_add_sheet(wb.handle, "a/b", append_position(wb.handle), ignored_index()), 0);
  EXPECT_NE(fm_workbook_add_sheet(wb.handle, "", append_position(wb.handle), ignored_index()), 0);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, wb.handle), 1U);
  // A valid, distinct name still succeeds.
  EXPECT_EQ(fm_workbook_add_sheet(wb.handle, "Stats", append_position(wb.handle), ignored_index()), 0);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, wb.handle), 2U);
}
TEST(FormulonCApi, NumberLiteralRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 42.5), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 42.5);
}
TEST(FormulonCApi, GetValueRejectsCoordinatesOutsideTheGrid) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, formulon::Sheet::kMaxRows, 0, &v), kInvalidArgument);
  EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, 0, formulon::Sheet::kMaxCols, &v), kInvalidArgument);
  // The last addressable cell is still readable.
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, formulon::Sheet::kMaxRows - 1, formulon::Sheet::kMaxCols - 1, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BLANK);
}
TEST(FormulonCApi, SetNumberRejectsNaNAndInfinity) {
  // A Number-kind cell must always hold a finite double: ISNUMBER,
  // arithmetic on the cell, and a save/reload round trip would otherwise
  // disagree about whether it is a number or an error (save() downgrades a
  // non-finite literal to #NUM!, per io/ooxml_writer_cell.cpp).
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, std::numeric_limits<double>::quiet_NaN()), kInvalidArgument);
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, std::numeric_limits<double>::infinity()), kInvalidArgument);
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, -std::numeric_limits<double>::infinity()), kInvalidArgument);

  // A rejected call must not have written anything: the cell stays blank.
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BLANK);

  // A finite value still succeeds.
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.5), 0);
}
TEST(FormulonCApi, SetNumberStoresASubnormalAsZero) {
  // Excel stores an entered subnormal as 0; the smallest normal magnitude is kept.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1e-308), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 0, -1e-310), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 0, 2.5e-308), 0);
  fm_value_t subnormal{};
  subnormal.kind = FM_VALUE_KIND_NUMBER;
  subnormal.u.number = 5e-309;
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 3, 0, &subnormal), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 0, "=5E-309"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  const auto number_at = [&](std::uint32_t row) {
    fm_value_t v{};
    EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, row, 0, &v), 0);
    EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
    return v.u.number;
  };
  for (const std::uint32_t row : {0U, 1U, 3U, 4U}) {
    const double stored = number_at(row);
    EXPECT_EQ(stored, 0.0) << "row " << row;
    EXPECT_FALSE(std::signbit(stored)) << "row " << row;
  }
  EXPECT_EQ(number_at(2), 2.5e-308);
}
TEST(FormulonCApi, ParallelRecalcMatchesSerialOnWideIndependentDag) {
  WorkbookGuard serial;
  WorkbookGuard parallel;
  ASSERT_EQ(fm_workbook_create_default(&serial.handle), 0);
  ASSERT_EQ(fm_workbook_create_default(&parallel.handle), 0);

  constexpr std::uint32_t kRows = 48U;
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    const double input = static_cast<double>(row + 1U);
    const std::string formula = "=A" + std::to_string(row + 1U) + "*2+1";
    ASSERT_EQ(fm_sheet_set_number(serial.handle, 0U, row, 0U, input), 0);
    ASSERT_EQ(fm_sheet_set_number(parallel.handle, 0U, row, 0U, input), 0);
    ASSERT_EQ(fm_sheet_set_formula(serial.handle, 0U, row, 1U, formula.c_str()), 0);
    ASSERT_EQ(fm_sheet_set_formula(parallel.handle, 0U, row, 1U, formula.c_str()), 0);
  }

  ASSERT_EQ(fm_workbook_recalc(serial.handle), 0);
  fm_parallel_recalc_stats_info_t stats = FM_STRUCT_INIT(fm_parallel_recalc_stats_info_t);
  ASSERT_EQ(fm_workbook_recalc_parallel(parallel.handle, 4U, &stats), 0);
  EXPECT_EQ(stats.cells_evaluated, kRows);
  EXPECT_GE(stats.sccs_processed, kRows);
  EXPECT_GE(stats.parallel_steps, 1U);
  EXPECT_GE(stats.worker_threads_started, 2U);
  EXPECT_GE(stats.worker_threads_used, 1U);

  for (std::uint32_t row = 0U; row < kRows; ++row) {
    fm_value_t serial_value{};
    fm_value_t parallel_value{};
    ASSERT_EQ(fm_sheet_get_value(serial.handle, 0U, row, 1U, &serial_value), 0);
    ASSERT_EQ(fm_sheet_get_value(parallel.handle, 0U, row, 1U, &parallel_value), 0);
    ASSERT_EQ(serial_value.kind, FM_VALUE_KIND_NUMBER);
    ASSERT_EQ(parallel_value.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(parallel_value.u.number, serial_value.u.number);
    EXPECT_EQ(parallel_value.u.number, static_cast<double>(row + 1U) * 2.0 + 1.0);
  }
}
TEST(FormulonCApi, ParallelRecalcCountOneStartsNoWorkers) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 0U, 0U, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 1U, "=A1+1"), 0);

  fm_parallel_recalc_stats_info_t stats = FM_STRUCT_INIT(fm_parallel_recalc_stats_info_t);
  ASSERT_EQ(fm_workbook_recalc_parallel(wb.handle, 1U, &stats), 0);
  EXPECT_EQ(stats.cells_evaluated, 1U);
  EXPECT_EQ(stats.worker_threads_started, 0U);
  EXPECT_EQ(stats.worker_threads_used, 0U);

  // The output is optional for callers that only need the status code.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 0U, 0U, 9.0), 0);
  EXPECT_EQ(fm_workbook_recalc_parallel(wb.handle, 1U, nullptr), 0);
}
TEST(FormulonCApi, ParallelRecalcInvalidAndNullPathsResetStats) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  const fm_parallel_recalc_stats_info_t poison = {sizeof(fm_parallel_recalc_stats_info_t), 1U, 2U, 3U, 4U, 5U, 6U, 7U};
  const fm_parallel_recalc_stats_info_t zero = FM_STRUCT_INIT(fm_parallel_recalc_stats_info_t);
  fm_parallel_recalc_stats_info_t stats = poison;
  EXPECT_EQ(fm_workbook_recalc_parallel(wb.handle, 9U, &stats),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kSecurityResourceLimit));
  EXPECT_EQ(std::memcmp(&stats, &zero, sizeof(stats)), 0);

  stats = poison;
  EXPECT_EQ(fm_workbook_recalc_parallel(nullptr, 1U, &stats),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(std::memcmp(&stats, &zero, sizeof(stats)), 0);

  EXPECT_EQ(fm_workbook_recalc_parallel(wb.handle, 1U, nullptr), 0);
}
TEST(FormulonCApi, BoolAndBlankSetters) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_bool(wb.handle, 0, 0, 0, 1), 0);
  ASSERT_EQ(fm_sheet_set_bool(wb.handle, 0, 1, 0, 0), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb.handle, 0, 2, 0), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(v.u.boolean, 1);

  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 1, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(v.u.boolean, 0);

  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 2, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BLANK);
}
TEST(FormulonCApi, ErrorSetterStoresStaticErrorLiteral) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_error(wb.handle, 0, 0, 0, 1), 0);  // ErrorCode::Div0
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(v.u.error_code, 1);
}
TEST(FormulonCApi, ErrorSetterTakesTheNamedErrorCode) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_error(wb.handle, 0, 0, 0, FM_ERROR_CODE_NAME), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(v.u.error_code, FM_ERROR_CODE_NAME);
  EXPECT_STREQ(fm_get_error_display_name(v.u.error_code), "#NAME?");
  EXPECT_STREQ(fm_get_error_display_name(FM_ERROR_CODE_GETTING_DATA), "#GETTING_DATA");
}
TEST(FormulonCApi, ErrorSetterRejectsInvalidErrorCode) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_NE(fm_sheet_set_error(wb.handle, 0, 0, 0, -1), 0);
  EXPECT_NE(fm_sheet_set_error(wb.handle, 0, 0, 0, 999), 0);
}
TEST(FormulonCApi, FormulaNumericResult) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 10.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=A1*2"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 1, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 20.0);
}
TEST(FormulonCApi, FormulaTextResult) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=UPPER(\"hello\")"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_TEXT);
  ASSERT_NE(v.u.text, nullptr);
  EXPECT_STREQ(v.u.text, "HELLO");
}
TEST(FormulonCApi, TextSetterRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // Use a stack buffer that goes out of scope before recalc to confirm
  // the handle interns the bytes.
  {
    char tmp[] = "hello";
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, tmp), 0);
    // Mutate the source buffer to prove we're not aliasing.
    tmp[0] = 'X';
    (void)tmp[0];
  }
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_TEXT);
  ASSERT_NE(v.u.text, nullptr);
  EXPECT_STREQ(v.u.text, "hello");
  // Verify the returned pointer is actually NUL-terminated by inspecting
  // strlen against the documented length.
  EXPECT_EQ(std::strlen(v.u.text), 5U);
}
TEST(FormulonCApi, FormulaErrorSurfacesAsValueError) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=1/0"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_ERROR);
  // Excel's `#DIV/0!` is `ErrorCode::Div0`, ordinal 1.
  EXPECT_EQ(v.u.error_code, 1);
}
TEST(FormulonCApi, NullWorkbookSetsBindingError) {
  fm_value_t v{};
  fm_status_t rc = fm_sheet_get_value(nullptr, 0, 0, 0, &v);
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_GT(std::strlen(fm_get_last_error_message()), 0U);

  // Also exercise the create-side NULL path.
  rc = fm_workbook_create_default(nullptr);
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_GT(std::strlen(fm_get_last_error_message()), 0U);
}
TEST(FormulonCApi, OutOfRangeSheetIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_status_t rc = fm_sheet_set_number(wb.handle, 99, 0, 0, 1.0);
  EXPECT_NE(rc, 0);
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kSheetIndexOutOfRange));
  // Context should reference the offending sheet index.
  std::string ctx = fm_get_last_error_context();
  EXPECT_NE(ctx.find("sheet_index"), std::string::npos) << "context=" << ctx;
}
TEST(FormulonCApi, OutOfGridCoordinateIsRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // A column near the top of the u32 range would otherwise resize a row
  // vector to billions of cells. It must be rejected before the storage
  // layer, not turned into a multi-GB allocation.
  const std::uint32_t kBadCol = 4'000'000'000U;
  fm_status_t rc = fm_sheet_set_number(wb.handle, 0, 0, kBadCol, 1.0);
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  std::string ctx = fm_get_last_error_context();
  EXPECT_NE(ctx.find("col"), std::string::npos) << "context=" << ctx;

  // Row at the Excel ceiling (kMaxRows) is one past the last addressable
  // row and must also be rejected.
  EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, formulon::Sheet::kMaxRows, 0, "=1"),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(fm_sheet_set_blank(wb.handle, 0, 0, formulon::Sheet::kMaxCols),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));

  // The last in-grid cell still round-trips.
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, formulon::Sheet::kMaxRows - 1U, formulon::Sheet::kMaxCols - 1U, 3.0), 0);
}
TEST(FormulonCApi, SuccessClearsPreviousLastError) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // First, force an error so the thread-local diagnostic is populated.
  fm_value_t v{};
  ASSERT_NE(fm_sheet_get_value(nullptr, 0, 0, 0, &v), 0);
  EXPECT_GT(std::strlen(fm_get_last_error_message()), 0U);
  // Now drive a success and confirm the diagnostic was cleared.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);
  EXPECT_EQ(std::strlen(fm_get_last_error_message()), 0U);
  EXPECT_EQ(std::strlen(fm_get_last_error_context()), 0U);
}

TEST(FormulonCApi, IterativeOptionsConverge) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, 100, 1e-6), 0);

  // A1 = 0.5 * (A1 + 2) converges to 2 from the blank initial cache
  // value. Unlike Newton's method, this intentionally needs no separate
  // numeric seed, because setting a formula replaces that cell's cache.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=0.5*(A1+2)"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_NEAR(v.u.number, 2.0, 1e-3);
}

// A cell holds at most 32,767 UTF-16 code units of text, counted on the
// UTF-8 input: a supplementary-plane character is two units.
TEST(FormulonCApi, CellTextIsLimitedTo32767Utf16Units) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::string at_limit(32767U, 'a');
  const std::string past_limit(32768U, 'a');
  std::string emoji_past_limit;
  for (int i = 0; i < 16384; ++i) {
    emoji_past_limit += "\xF0\x9F\x98\x80";  // U+1F600, a surrogate pair
  }
  const std::string emoji_at_limit = emoji_past_limit.substr(0, emoji_past_limit.size() - 4U) + "a";

  EXPECT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, at_limit.c_str()), 0);
  EXPECT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 1, emoji_at_limit.c_str()), 0);
  EXPECT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 2, past_limit.c_str()), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 3, emoji_past_limit.c_str()), FM_STATUS_INVALID_ARGUMENT);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 2, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BLANK);

  EXPECT_EQ(fm_sheet_set_cell_phonetic(wb.handle, 0, 0, 0, at_limit.c_str()), 0);
  EXPECT_EQ(fm_sheet_set_cell_phonetic(wb.handle, 0, 0, 0, past_limit.c_str()), FM_STATUS_INVALID_ARGUMENT);

  const fm_phonetic_run_t fits[] = {{0, 1, 0U, 0U, at_limit.c_str()}};
  EXPECT_EQ(fm_sheet_set_cell_phonetic_runs(wb.handle, 0, 0, 0, FM_TEXT_OFFSET_UNIT_UTF16, fits, 1), 0);
  const fm_phonetic_run_t too_long[] = {{0, 1, 0U, 0U, "a"}, {1, 2, 0U, 0U, past_limit.c_str()}};
  EXPECT_EQ(fm_sheet_set_cell_phonetic_runs(wb.handle, 0, 0, 0, FM_TEXT_OFFSET_UNIT_UTF16, too_long, 2),
            FM_STATUS_INVALID_ARGUMENT);
  size_t runs = 0;
  ASSERT_EQ(fm_sheet_get_cell_phonetic_run_count(wb.handle, 0, 0, 0, &runs), 0);
  EXPECT_EQ(runs, 1U);
}

// A defined-name scope is -1 (workbook) or a sheet of the workbook; any other
// value is a sheet index out of range on the set, the read and the remove alike.
TEST(FormulonCApi, DefinedNameScopeOutsideTheSheetsIsSheetIndexOutOfRange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(SetDefinedName(wb.handle, "Rate", "=1", -1), 0);
  ASSERT_EQ(SetDefinedName(wb.handle, "Local", "=2", 0), 0);
  for (const int32_t scope : {1, 7, -2}) {
    EXPECT_EQ(SetDefinedName(wb.handle, "Other", "=3", scope), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE) << scope;
    int32_t present = -1;
    fm_defined_name_t out = FM_STRUCT_INIT(fm_defined_name_t);
    EXPECT_EQ(fm_workbook_get_defined_name(wb.handle, "Rate", scope, &present, &out),
              FM_STATUS_SHEET_INDEX_OUT_OF_RANGE)
        << scope;
    EXPECT_EQ(present, 0);
    EXPECT_EQ(fm_workbook_remove_defined_name(wb.handle, "Rate", scope), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE) << scope;
  }
  int32_t present = 0;
  fm_defined_name_t out = FM_STRUCT_INIT(fm_defined_name_t);
  ASSERT_EQ(fm_workbook_get_defined_name(wb.handle, "Rate", FM_DEFINED_NAME_SCOPE_WORKBOOK, &present, &out), 0);
  EXPECT_EQ(present, 1);
  EXPECT_EQ(out.comment, nullptr);
  ASSERT_EQ(fm_workbook_get_defined_name(wb.handle, "Local", 0, &present, &out), 0);
  EXPECT_EQ(present, 1);
  EXPECT_EQ(fm_workbook_remove_defined_name(wb.handle, "Local", 0), 0);
  EXPECT_EQ(fm_workbook_remove_defined_name(wb.handle, "Rate", -1), 0);
}

// Making a hidden sheet active, or removing the only visible sheet, is a
// state refusal that the same call passes once the sheet is visible again.
TEST(FormulonCApi, HiddenSheetRefusalsArePreconditionFailures) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Hidden", append_position(wb.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_visibility(wb.handle, 1, FM_SHEET_VISIBILITY_HIDDEN), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_workbook_set_active_sheet(wb.handle, 1), FM_STATUS_PRECONDITION_FAILED);
  EXPECT_EQ(fm_workbook_remove_sheet(wb.handle, 0), FM_STATUS_PRECONDITION_FAILED);
  EXPECT_EQ(count_of(fm_workbook_get_sheet_count, wb.handle), 2U);
}

TEST(FormulonCApi, SetValueStoresEveryLiteralKind) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = 2.5;
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 0, 0, &value), 0);
  value.kind = FM_VALUE_KIND_BOOL;
  value.u.boolean = 1;
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 1, 0, &value), 0);
  value.kind = FM_VALUE_KIND_TEXT;
  value.u.text = "hello";
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 2, 0, &value), 0);
  value.kind = FM_VALUE_KIND_ERROR;
  value.u.error_code = FM_ERROR_CODE_DIV0;
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 3, 0, &value), 0);

  fm_value_t read{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &read), 0);
  EXPECT_EQ(read.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(read.u.number, 2.5);
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 1, 0, &read), 0);
  EXPECT_EQ(read.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(read.u.boolean, 1);
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 2, 0, &read), 0);
  EXPECT_EQ(read.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(read.u.text, "hello");
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 3, 0, &read), 0);
  EXPECT_EQ(read.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(read.u.error_code, FM_ERROR_CODE_DIV0);

  value.kind = FM_VALUE_KIND_BLANK;
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 0, 0, &value), 0);
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &read), 0);
  EXPECT_EQ(read.kind, FM_VALUE_KIND_BLANK);
}

TEST(FormulonCApi, SetValueRoundTripsAReadValue) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "kept"), 0);
  fm_value_t read{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &read), 0);
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 5, 5, &read), 0);
  fm_value_t copy{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 5, 5, &copy), 0);
  EXPECT_EQ(copy.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(copy.u.text, "kept");
}

TEST(FormulonCApi, SetValueRejectsNonLiteralKindsAndBadArguments) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_value_t value{};
  for (const int32_t kind : {int32_t{FM_VALUE_KIND_ARRAY}, int32_t{FM_VALUE_KIND_REF}, int32_t{FM_VALUE_KIND_LAMBDA},
                             int32_t{99}, int32_t{-1}}) {
    value.kind = kind;
    EXPECT_EQ(fm_sheet_set_value(wb.handle, 0, 0, 0, &value), FM_STATUS_INVALID_ARGUMENT) << kind;
  }
  value.kind = FM_VALUE_KIND_TEXT;
  value.u.text = nullptr;
  EXPECT_EQ(fm_sheet_set_value(wb.handle, 0, 0, 0, &value), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_STREQ(fm_get_last_error_message(), "value.u.text must not be NULL");
  fm_cell_entry_t entries[2]{};
  entries[1].value.kind = FM_VALUE_KIND_TEXT;
  const fm_cell_rect_t block{0, 0, 0, 1};
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &block, entries, 2), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_STREQ(fm_get_last_error_message(), "cells[1].value.u.text must not be NULL");
  EXPECT_EQ(fm_sheet_set_value(wb.handle, 0, 0, 0, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_set_value(nullptr, 0, 0, 0, &value), FM_STATUS_BINDING_NULL_POINTER);
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = 1.0;
  EXPECT_EQ(fm_sheet_set_value(wb.handle, 4, 0, 0, &value), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_set_value(wb.handle, 0, 2000000, 0, &value), FM_STATUS_INVALID_ARGUMENT);
}

namespace {

// "東京" with one kana run per character.
void WriteAnnotatedTokyo(fm_workbook_t* wb, std::uint32_t row) {
  ASSERT_EQ(fm_sheet_set_text(wb, 0, row, 0, "東京"), 0);
  const fm_phonetic_run_t runs[] = {{0, 1, 0U, 0U, "トウ"}, {1, 2, 0U, 0U, "キョウ"}};
  ASSERT_EQ(fm_sheet_set_cell_phonetic_runs(wb, 0, row, 0, FM_TEXT_OFFSET_UNIT_UTF16, runs, 2), 0)
      << fm_get_last_error_message();
}

fm_phonetic_properties_t ReadPhoneticProperties(const fm_workbook_t* wb, std::uint32_t row) {
  fm_phonetic_properties_t out = FM_STRUCT_INIT(fm_phonetic_properties_t);
  EXPECT_EQ(fm_sheet_get_cell_phonetic_properties(wb, 0, row, 0, &out), 0) << fm_get_last_error_message();
  return out;
}

}  // namespace

TEST(FormulonCApiPhoneticRecord, RunFieldsStartEnd) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  WriteAnnotatedTokyo(wb.handle, 0);
  fm_phonetic_run_t run{};
  ASSERT_EQ(fm_sheet_get_cell_phonetic_run_at(wb.handle, 0, 0, 0, 1, &run), 0);
  EXPECT_EQ(run.start, 1U);
  EXPECT_EQ(run.end, 2U);
  EXPECT_STREQ(run.text, "キョウ");
  const fm_phonetic_run_t inverted[] = {{2, 1, 0U, 0U, "x"}};
  EXPECT_EQ(fm_sheet_set_cell_phonetic_runs(wb.handle, 0, 0, 0, FM_TEXT_OFFSET_UNIT_UTF16, inverted, 1),
            FM_STATUS_INVALID_ARGUMENT);
}

TEST(FormulonCApiPhoneticRecord, GetSetRecordRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  WriteAnnotatedTokyo(wb.handle, 0);
  fm_phonetic_properties_t props = FM_STRUCT_INIT(fm_phonetic_properties_t);
  props.font_index = 0;
  props.type = FM_PHONETIC_TYPE_HIRAGANA;
  props.alignment = FM_PHONETIC_ALIGNMENT_CENTER;
  props.stated = 0;  // ignored on input
  ASSERT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, &props), 0) << fm_get_last_error_message();
  const fm_phonetic_properties_t read = ReadPhoneticProperties(wb.handle, 0);
  EXPECT_EQ(read.font_index, 0U);
  EXPECT_EQ(read.type, FM_PHONETIC_TYPE_HIRAGANA);
  EXPECT_EQ(read.alignment, FM_PHONETIC_ALIGNMENT_CENTER);
  EXPECT_EQ(read.stated, 1);

  // The read record feeds back into the setter.
  WriteAnnotatedTokyo(wb.handle, 1);
  ASSERT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 1, 0, &read), 0) << fm_get_last_error_message();
  const fm_phonetic_properties_t copied = ReadPhoneticProperties(wb.handle, 1);
  EXPECT_EQ(copied.type, read.type);
  EXPECT_EQ(copied.alignment, read.alignment);
  EXPECT_EQ(copied.font_index, read.font_index);

  props.type = 4;
  EXPECT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, &props), FM_STATUS_INVALID_ARGUMENT);
  props.type = FM_PHONETIC_TYPE_HIRAGANA;
  props.font_index = 0x10000U;
  EXPECT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, &props), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_sheet_get_cell_phonetic_properties(wb.handle, 0, 0, 0, nullptr), FM_STATUS_BINDING_NULL_POINTER);
}

TEST(FormulonCApiPhoneticRecord, StatedReportsExplicitTriple) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  WriteAnnotatedTokyo(wb.handle, 0);
  fm_phonetic_properties_t read = ReadPhoneticProperties(wb.handle, 0);
  EXPECT_EQ(read.stated, 0);
  EXPECT_EQ(read.type, 0);
  EXPECT_EQ(read.alignment, 0);

  // An explicit all-zero triple is stated.
  const fm_phonetic_properties_t zero = FM_STRUCT_INIT(fm_phonetic_properties_t);
  ASSERT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, &zero), 0) << fm_get_last_error_message();
  read = ReadPhoneticProperties(wb.handle, 0);
  EXPECT_EQ(read.stated, 1);
  EXPECT_EQ(read.type, 0);

  // A cell that does not exist reads the unstated triple.
  read = ReadPhoneticProperties(wb.handle, 9);
  EXPECT_EQ(read.stated, 0);
}

TEST(FormulonCApiPhoneticRecord, NullResets) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  WriteAnnotatedTokyo(wb.handle, 0);
  fm_phonetic_properties_t props = FM_STRUCT_INIT(fm_phonetic_properties_t);
  props.type = FM_PHONETIC_TYPE_NO_CONVERSION;
  props.alignment = FM_PHONETIC_ALIGNMENT_DISTRIBUTED;
  ASSERT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, &props), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, nullptr), 0) << fm_get_last_error_message();
  const fm_phonetic_properties_t read = ReadPhoneticProperties(wb.handle, 0);
  EXPECT_EQ(read.stated, 0);
  EXPECT_EQ(read.font_index, 0U);
  EXPECT_EQ(read.type, 0);
  EXPECT_EQ(read.alignment, 0);
  // The runs stay.
  std::size_t runs = 0;
  ASSERT_EQ(fm_sheet_get_cell_phonetic_run_count(wb.handle, 0, 0, 0, &runs), 0);
  EXPECT_EQ(runs, 2U);
  // Resetting a cell that does not exist is a no-op.
  EXPECT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 7, 0, nullptr), 0);
}

namespace {

// A1 holds a shared string `<si>` with `si_body` inside it.
std::vector<std::uint8_t> SharedStringBook(const std::string& si_body) {
  formulon::Workbook book = formulon::Workbook::create();
  EXPECT_TRUE(book.set_cell_value(0U, 0U, 0U, formulon::Value::text("x")).has_value());
  auto saved = book.save();
  EXPECT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  return formulon::test::replace_parts(
      formulon::test::span_of(saved.value()),
      {{"xl/sharedStrings.xml",
        "<sst xmlns=\"" + ns + "\" count=\"1\" uniqueCount=\"1\"><si>" + si_body + "</si></sst>"},
       {"xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + ns +
                                        "\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>"
                                        "</sheetData></worksheet>"}});
}

// A1 holds a shared string whose guide has a bare `<phoneticPr fontId="1"/>`.
std::vector<std::uint8_t> BarePhoneticPrBook() {
  return SharedStringBook("<t>東京</t><rPh sb=\"0\" eb=\"2\"><t>トウキョウ</t></rPh><phoneticPr fontId=\"1\"/>");
}

std::string SavedSharedStrings(fm_workbook_t* wb) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0) << fm_get_last_error_message();
  std::string sst;
  EXPECT_TRUE(
      formulon::test::extract_part(formulon::io::ByteSpan{saved.data, saved.len}, "xl/sharedStrings.xml", &sst));
  return sst;
}

}  // namespace

// A bare element reads as the schema defaults and saves bare; setting the guide spells every attribute.
TEST(FormulonCApiPhoneticRecord, BareElementReadsTheDefaultsAndSavesBare) {
  const std::vector<std::uint8_t> bytes = BarePhoneticPrBook();
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
  const fm_phonetic_properties_t read = ReadPhoneticProperties(wb.handle, 0);
  EXPECT_EQ(read.font_index, 1U);
  EXPECT_EQ(read.type, FM_PHONETIC_TYPE_FULLWIDTH_KATAKANA);
  EXPECT_EQ(read.alignment, FM_PHONETIC_ALIGNMENT_LEFT);
  EXPECT_EQ(read.stated, 1);
  EXPECT_NE(SavedSharedStrings(wb.handle).find("</rPh><phoneticPr fontId=\"1\"/>"), std::string::npos);

  ASSERT_EQ(fm_sheet_set_cell_phonetic_properties(wb.handle, 0, 0, 0, &read), 0) << fm_get_last_error_message();
  EXPECT_NE(SavedSharedStrings(wb.handle).find(
                "</rPh><phoneticPr fontId=\"1\" type=\"fullwidthKatakana\" alignment=\"left\"/>"),
            std::string::npos);
}

// An element stored with no reading is stated with its own values and saves as it was.
TEST(FormulonCApiPhoneticRecord, ElementWithoutRunsIsStated) {
  const std::vector<std::uint8_t> bytes =
      SharedStringBook("<t>abc</t><phoneticPr fontId=\"1\" type=\"noConversion\"/>");
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
  const fm_phonetic_properties_t read = ReadPhoneticProperties(wb.handle, 0);
  EXPECT_EQ(read.stated, 1);
  EXPECT_EQ(read.font_index, 1U);
  EXPECT_EQ(read.type, FM_PHONETIC_TYPE_NO_CONVERSION);
  EXPECT_EQ(read.alignment, FM_PHONETIC_ALIGNMENT_LEFT);
  std::size_t runs = 1;
  ASSERT_EQ(fm_sheet_get_cell_phonetic_run_count(wb.handle, 0, 0, 0, &runs), 0);
  EXPECT_EQ(runs, 0U);
  EXPECT_NE(SavedSharedStrings(wb.handle).find("abc</t><phoneticPr fontId=\"1\" type=\"noConversion\"/></si>"),
            std::string::npos);
}

TEST(FormulonCValues, PictureReadsAsAPictureValueWithItsId) {
  formulon::c_api::parts::TextStore store;
  fm_value_t out{};
  formulon::c_api::parts::value_to_fm(formulon::Value::picture(formulon::PicturePayload{5U, 1U}, 0U), store, &out);
  EXPECT_EQ(out.kind, FM_VALUE_KIND_PICTURE);
  EXPECT_EQ(out.u.picture_id, 5U);
}
