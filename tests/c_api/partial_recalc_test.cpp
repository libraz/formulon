//
// Smoke tests for `fm_sheet_recalc_viewport` and
// `fm_workbook_set_iterative_progress`. The tests exercise the C ABI
// surface only; the deeper engine semantics live in the unit-test
// suite (`tests/unit/eval/partial_recalc_test.cpp`,
// `tests/unit/eval/iterative_progress_test.cpp`).

#include <atomic>
#include <cstdint>
#include <cstring>

#include "c_api/formulon_c.h"
#include "formulon_c_count_of.h"
#include "formulon_c_setters.h"
#include "gtest/gtest.h"
#include "utils/error.h"

namespace {

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

std::atomic<int> g_callback_invocations{0};

// The progress callback returns the ABI's wide-POD boolean (`int32_t`,
// non-zero = keep iterating), not a C `bool`.
extern "C" int32_t always_continue(uint32_t /*iteration*/, double /*max_residual*/, uint32_t /*max_iterations*/,
                                   void* /*user_data*/) {
  g_callback_invocations.fetch_add(1, std::memory_order_relaxed);
  return 1;
}

extern "C" int32_t always_abort(uint32_t /*iteration*/, double /*max_residual*/, uint32_t /*max_iterations*/,
                                void* /*user_data*/) {
  g_callback_invocations.fetch_add(1, std::memory_order_relaxed);
  return 0;
}

// Records the `user_data` pointer the ABI forwarded, so the adapter that
// bridges the C callback to the engine is shown to pass the caller's own
// pointer through rather than an engine-internal one.
void* g_observed_user_data = nullptr;

extern "C" int32_t record_user_data(uint32_t /*iteration*/, double /*max_residual*/, uint32_t /*max_iterations*/,
                                    void* user_data) {
  g_observed_user_data = user_data;
  g_callback_invocations.fetch_add(1, std::memory_order_relaxed);
  return 0;
}

}  // namespace

TEST(FormulonCApiPartialRecalc, RecomputesOnlyClosure) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // Auto mode computes pending cells on read; only Manual leaves C1 pending.
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 2, "=A1*3"), 0);
  // Entry evaluated B1 and C1 from A1 = 5; this value leaves both pending.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 6.0), 0);

  // Viewport: B1 only (sheet 0, row 0, col 1).
  fm_cell_rect_t vp{};
  vp.first_row = 0;
  vp.last_row = 0;
  vp.first_col = 1;
  vp.last_col = 1;
  uint32_t recomputed = 0;
  ASSERT_EQ(fm_sheet_recalc_viewport(wb.handle, 0, &vp, &recomputed), 0);
  // Only B1 was a formula in the closure.
  EXPECT_EQ(recomputed, 1U);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 1, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 7.0);
  // C1 was not in the closure: it keeps its entry value.
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 2, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 15.0);
}

TEST(FormulonCApiPartialRecalc, NullArgumentsRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t vp{};
  EXPECT_EQ(fm_sheet_recalc_viewport(nullptr, 0, &vp, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_sheet_recalc_viewport(wb.handle, 0, nullptr, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
}

TEST(FormulonCApiPartialRecalc, SheetIndexPastTheLastSheetRejected) {
  // Without the bound the engine takes an unmatched sheet id as an empty
  // closure and reports a successful no-op, so an off-by-one viewport
  // from a UI leaves stale values on screen with nothing to notice.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1+1"), 0);
  // Entry evaluated B1 to 6; this value leaves it pending.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 7.0), 0);

  const size_t sheet_count = count_of(fm_workbook_get_sheet_count, wb.handle);
  ASSERT_GT(sheet_count, 0U);

  fm_cell_rect_t vp{};
  vp.first_col = 1;
  vp.last_col = 1;
  for (const size_t sheet : {sheet_count, size_t{0x10000U}, size_t{0xFFFFFFFFU}}) {
    uint32_t recomputed = 99U;
    EXPECT_EQ(fm_sheet_recalc_viewport(wb.handle, sheet, &vp, &recomputed), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE)
        << sheet;
  }

  // B1 stayed dirty rather than being reported as recomputed.
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 1, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 6.0);

  // The last valid sheet index still works.
  uint32_t recomputed = 0;
  ASSERT_EQ(fm_sheet_recalc_viewport(wb.handle, sheet_count - 1U, &vp, &recomputed), 0) << fm_get_last_error_message();
  EXPECT_EQ(recomputed, 1U);
}

TEST(FormulonCApiPartialRecalc, OutCountOptional) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=42"), 0);
  fm_cell_rect_t vp{};
  vp.first_row = 0;
  vp.last_row = 0;
  vp.first_col = 0;
  vp.last_col = 0;
  // Passing NULL for `out_recomputed_count` is allowed.
  EXPECT_EQ(fm_sheet_recalc_viewport(wb.handle, 0, &vp, nullptr), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 42.0);
}

TEST(FormulonCApiPartialRecalc, IterativeProgressContinueRunsToConvergence) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // Enable iterative calc.
  ASSERT_EQ(SetIterative(wb.handle, 1, 100, 0.001), 0);
  // Build a self-referential cell: A1 = (A1 + 10) / 2 → fixed point 10.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=(A1+10)/2"), 0);

  g_callback_invocations.store(0);
  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, &always_continue, nullptr), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_GT(g_callback_invocations.load(), 0);
  // Cell should converge near 10.
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_NEAR(v.u.number, 10.0, 0.01);
}

TEST(FormulonCApiPartialRecalc, IterativeProgressAbortStopsEarly) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // Manual mode: the explicit recalc is the only solve.
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, 100, 0.001), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=(A1+10)/2"), 0);

  g_callback_invocations.store(0);
  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, &always_abort, nullptr), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  // The abort callback fires after iteration 1 — the solver stops
  // immediately. The cell holds the partial first-iteration value
  // (NOT #NUM!), and the callback was invoked exactly once.
  EXPECT_EQ(g_callback_invocations.load(), 1);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  // Partial (not converged, not error).
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
}

TEST(FormulonCApiPartialRecalc, IterativeProgressNullArgumentRejected) {
  EXPECT_EQ(fm_workbook_set_iterative_progress(nullptr, nullptr, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
}

TEST(FormulonCApiPartialRecalc, IterativeProgressForwardsCallerUserData) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // Manual mode: the explicit recalc is the only solve.
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, 100, 0.001), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=(A1+10)/2"), 0);

  int marker = 0;
  g_observed_user_data = nullptr;
  g_callback_invocations.store(0);
  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, &record_user_data, &marker), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_EQ(g_callback_invocations.load(), 1);
  EXPECT_EQ(g_observed_user_data, &marker);
}

TEST(FormulonCApiPartialRecalc, IterativeProgressClearedByNullCallback) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, 100, 0.001), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=(A1+10)/2"), 0);

  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, &always_abort, nullptr), 0);
  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, nullptr, nullptr), 0);
  g_callback_invocations.store(0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  // With the callback cleared the abort never fires, so the solve runs to
  // convergence instead of stopping after the first sweep.
  EXPECT_EQ(g_callback_invocations.load(), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_NEAR(v.u.number, 10.0, 0.01);
}
