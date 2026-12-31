//
// Stable C ABI calc-mode regression tests. Covers the
// `fm_workbook_get_calc_mode` / `fm_workbook_set_calc_mode` getter / setter
// pair, validation of the enum domain, and OOXML round-trip via
// `<calcPr calcMode>`.

#include <array>
#include <cstdint>
#include <cstdio>
#include <limits>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "eval/recalc_engine.h"
#include "formulon_c_pivot_test_helpers.h"
#include "formulon_c_setters.h"
#include "gtest/gtest.h"
#include "io/rich_values.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "value.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace {

std::vector<std::uint8_t> ReadCycleFixture(const std::string& name) {
  std::vector<std::uint8_t> out;
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/cycle_load/" + name;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

fm_iterative_settings_info_t ReadIterative(const fm_workbook_t* wb) {
  fm_iterative_settings_info_t info = FM_STRUCT_INIT(fm_iterative_settings_info_t);
  EXPECT_EQ(fm_workbook_get_iterative(wb, &info), 0);
  return info;
}

// Loads a package whose `<calcPr>` holds `iterateCount` as a file may store it, outside the setter's range included.
void LoadWithIterateCount(const char* count, WorkbookGuard* out) {
  WorkbookGuard source;
  ASSERT_EQ(fm_workbook_create_default(&source.handle), 0);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string workbook_xml =
      std::string(
          "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
          "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
          "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
          "<calcPr iterate=\"1\" iterateCount=\"")
          .append(count)
          .append(
              "\"/>"
              "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
              "</workbook>");
  const std::vector<std::uint8_t> package =
      formulon::test::replace_part(formulon::io::ByteSpan{saved.data, saved.len}, "xl/workbook.xml", workbook_xml);
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &out->handle), 0);
}

constexpr fm_status_t kNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
constexpr fm_status_t kReentrant = static_cast<fm_status_t>(formulon::FormulonErrorCode::kGraphRecalcReentrant);
constexpr fm_status_t kResourceLimit = static_cast<fm_status_t>(formulon::FormulonErrorCode::kSecurityResourceLimit);
constexpr fm_status_t kGraphScheduleFailed =
    static_cast<fm_status_t>(formulon::FormulonErrorCode::kGraphScheduleFailed);

enum class EditCycle { kNone, kKnown, kClosing };
enum class EditAction { kValue, kFormula, kTwoPass, kIfDirtied, kNotCounted };

struct EditCalcCase {
  const char* label;
  bool iteration_on;
  int32_t calc_mode;
  EditCycle cycle;
  EditAction action;
  bool read_between;
};

// Pairwise coverage of iteration, calculation mode, cycle, edit and the read before the edit.
constexpr EditCalcCase kEditCalcCases[] = {
    {"on_auto_none_value_read", true, FM_CALC_MODE_AUTO, EditCycle::kNone, EditAction::kValue, true},
    {"on_semi_known_formula_no_read", true, FM_CALC_MODE_AUTO_NO_TABLE, EditCycle::kKnown, EditAction::kFormula, false},
    {"off_manual_none_two_pass_no_read", false, FM_CALC_MODE_MANUAL, EditCycle::kNone, EditAction::kTwoPass, false},
    {"off_auto_known_if_dirtied_read", false, FM_CALC_MODE_AUTO, EditCycle::kKnown, EditAction::kIfDirtied, true},
    {"on_manual_closing_formula_read", true, FM_CALC_MODE_MANUAL, EditCycle::kClosing, EditAction::kFormula, true},
    {"off_semi_none_not_counted_read", false, FM_CALC_MODE_AUTO_NO_TABLE, EditCycle::kNone, EditAction::kNotCounted,
     true},
    {"off_auto_closing_formula_no_read", false, FM_CALC_MODE_AUTO, EditCycle::kClosing, EditAction::kFormula, false},
    {"on_manual_known_not_counted_no_read", true, FM_CALC_MODE_MANUAL, EditCycle::kKnown, EditAction::kNotCounted,
     false},
    {"on_auto_known_two_pass_read", true, FM_CALC_MODE_AUTO, EditCycle::kKnown, EditAction::kTwoPass, true},
    {"on_semi_none_if_dirtied_no_read", true, FM_CALC_MODE_AUTO_NO_TABLE, EditCycle::kNone, EditAction::kIfDirtied,
     false},
    {"off_semi_known_value_no_read", false, FM_CALC_MODE_AUTO_NO_TABLE, EditCycle::kKnown, EditAction::kValue, false},
    {"on_auto_none_formula_read", true, FM_CALC_MODE_AUTO, EditCycle::kNone, EditAction::kFormula, true},
    {"on_auto_none_not_counted_read", true, FM_CALC_MODE_AUTO, EditCycle::kNone, EditAction::kNotCounted, true},
    {"on_semi_none_two_pass_read", true, FM_CALC_MODE_AUTO_NO_TABLE, EditCycle::kNone, EditAction::kTwoPass, true},
    {"on_semi_closing_formula_read", true, FM_CALC_MODE_AUTO_NO_TABLE, EditCycle::kClosing, EditAction::kFormula, true},
    {"on_manual_none_value_read", true, FM_CALC_MODE_MANUAL, EditCycle::kNone, EditAction::kValue, true},
    {"on_manual_none_if_dirtied_read", true, FM_CALC_MODE_MANUAL, EditCycle::kNone, EditAction::kIfDirtied, true},
};

double CachedNumberAt(const fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Cell* cell = wb->workbook().sheet(0).cell_at(row, col);
  if (cell == nullptr || !cell->cached_value.is_number()) {
    return 0.0;
  }
  return cell->cached_value.as_number();
}

struct CountedMutationProbe {
  fm_workbook_t* workbook = nullptr;
  bool called = false;
  fm_status_t valid_status = FM_STATUS_INTERNAL_ERROR;
  fm_status_t invalid_status = FM_STATUS_INTERNAL_ERROR;
  std::string invalid_context;
  fm_status_t keep_status = FM_STATUS_INTERNAL_ERROR;
  fm_status_t host_add_status = FM_STATUS_INTERNAL_ERROR;
  fm_status_t host_remove_status = FM_STATUS_INTERNAL_ERROR;
  fm_status_t host_clear_status = FM_STATUS_INTERNAL_ERROR;
  std::uint32_t cache_id = 0U;  // A pivot cache no pivot table uses, when the test added one.
  fm_status_t cache_remove_status = FM_STATUS_INTERNAL_ERROR;
};

fm_status_t NoopHostFunction(fm_host_call_t*, void*) {
  return FM_STATUS_OK;
}

fm_status_t TryCountedMutation(fm_workbook_t* wb, CountedMutationProbe* probe) {
  probe->valid_status = fm_sheet_set_number(wb, 0U, 0U, 4U, 99.0);
  probe->invalid_status = fm_sheet_set_number(wb, 0U, 1048576U, 4U, 99.0);
  probe->invalid_context = fm_get_last_error_context();
  probe->keep_status = SetIterative(wb, -1, -1, -1.0);
  fm_host_function_spec_t nested = FM_STRUCT_INIT(fm_host_function_spec_t);
  nested.name = "NESTED_PROBE";
  nested.callback = &NoopHostFunction;
  const char* registered_name = nullptr;
  probe->host_add_status = fm_workbook_add_host_function(wb, &nested, &registered_name);
  probe->host_remove_status = fm_workbook_remove_host_function(wb, "EDIT_PROBE");
  probe->host_clear_status = fm_workbook_clear_host_functions(wb);
  probe->cache_remove_status = fm_workbook_remove_pivot_cache(wb, probe->cache_id);
  return FM_STATUS_OK;
}

fm_status_t CountedMutationFromHost(fm_host_call_t* call, void* user_data) {
  auto* probe = static_cast<CountedMutationProbe*>(user_data);
  probe->called = true;
  (void)TryCountedMutation(probe->workbook, probe);
  fm_value_t result{};
  result.kind = FM_VALUE_KIND_NUMBER;
  result.u.number = 1.0;
  return fm_host_call_set_result_value(call, &result);
}

std::int32_t CountedMutationFromProgress(std::uint32_t, double, std::uint32_t, void* user_data) {
  auto* probe = static_cast<CountedMutationProbe*>(user_data);
  if (!probe->called) {
    probe->called = true;
    (void)TryCountedMutation(probe->workbook, probe);
  }
  return 1;
}

int32_t HasDirty(const fm_workbook_t* wb);
double NumberAt(const fm_workbook_t* wb, uint32_t col);

void StartCounter(fm_workbook_t* wb) {
  ASSERT_EQ(SetIterative(wb, 1, 1, 0.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0U, 0U, 0U, "=A1+1"), FM_STATUS_OK);
  EXPECT_EQ(NumberAt(wb, 0U), 1.0);
}

template <typename Edit>
void ExpectEditPasses(fm_workbook_t* wb, const char* action, std::uint64_t passes, Edit edit) {
  SCOPED_TRACE(action);
  const double value_before = CachedNumberAt(wb, 0U, 0U);
  const formulon::EditCalcCounters before = wb->workbook().edit_calc_counters();
  ASSERT_EQ(edit(), FM_STATUS_OK) << fm_get_last_error_message();
  const formulon::EditCalcCounters after = wb->workbook().edit_calc_counters();
  EXPECT_EQ(after.settles - before.settles, 0U);
  EXPECT_EQ(after.passes - before.passes, passes);
  const double expected = value_before + static_cast<double>(passes);
  EXPECT_EQ(CachedNumberAt(wb, 0U, 0U), expected);
  EXPECT_EQ(NumberAt(wb, 0U), expected);
}

// A21 and B21 form a cycle fed by C21; C21 is then rewritten outside a counted edit, so the next counted edit settles.
void MakeDirtyCycle(fm_workbook_t* wb) {
  ASSERT_EQ(SetIterative(wb, 1, 1, 0.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb, 0U, 20U, 2U, 1.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0U, 20U, 0U, "=B21+C21"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0U, 20U, 1U, "=A21+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb), FM_STATUS_OK);
  ASSERT_TRUE(wb->workbook().recalc_engine().has_cycle_state());
  ASSERT_TRUE(wb->workbook().set_cell_value(0U, 20U, 2U, formulon::Value::number(2.0)).has_value());
  ASSERT_TRUE(wb->workbook().has_dirty_cells());
}

template <typename Edit>
void ExpectRefusedWithoutSettle(fm_workbook_t* wb, fm_status_t status, Edit edit) {
  const formulon::EditCalcCounters before = wb->workbook().edit_calc_counters();
  EXPECT_EQ(edit(), status) << fm_get_last_error_message();
  const std::string context = fm_get_last_error_context();
  EXPECT_EQ(context.find("edit=applied"), std::string::npos) << context;
  const formulon::EditCalcCounters after = wb->workbook().edit_calc_counters();
  EXPECT_EQ(after.settles, before.settles);
  EXPECT_EQ(after.passes, before.passes);
  EXPECT_TRUE(wb->workbook().has_dirty_cells());
  // A valid counted edit in the same state settles first.
  ASSERT_EQ(fm_sheet_set_number(wb, 0U, 30U, 0U, 5.0), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(wb->workbook().edit_calc_counters().settles, before.settles + 1U);
}

// A no-op edit over pending cells neither settles nor calculates, so the cells stay pending.
template <typename Edit>
void ExpectNoOpEdit(fm_workbook_t* wb, const char* action, Edit edit) {
  SCOPED_TRACE(action);
  ASSERT_TRUE(wb->workbook().has_dirty_cells());
  const formulon::EditCalcCounters before = wb->workbook().edit_calc_counters();
  ASSERT_EQ(edit(), FM_STATUS_OK) << fm_get_last_error_message();
  const formulon::EditCalcCounters after = wb->workbook().edit_calc_counters();
  EXPECT_EQ(after.settles, before.settles);
  EXPECT_EQ(after.passes, before.passes);
  EXPECT_TRUE(wb->workbook().has_dirty_cells());
}

}  // namespace

TEST(FormulonCApiEditCalc, PairwiseCountedEditMatrix) {
  for (const EditCalcCase& test_case : kEditCalcCases) {
    SCOPED_TRACE(test_case.label);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, test_case.calc_mode), FM_STATUS_OK);
    ASSERT_EQ(SetIterative(wb.handle, test_case.iteration_on ? 1 : 0, 1, -1.0), FM_STATUS_OK);

    if (test_case.cycle == EditCycle::kKnown) {
      ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 0U, "=A1+1"), FM_STATUS_OK);
      if (test_case.calc_mode == FM_CALC_MODE_MANUAL) {
        ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
      }
      fm_value_t initial{};
      ASSERT_EQ(fm_sheet_get_value(wb.handle, 0U, 0U, 0U, &initial), FM_STATUS_OK);
    } else if (test_case.cycle == EditCycle::kClosing) {
      ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 0U, "=B1+1"), FM_STATUS_OK);
    }

    if (test_case.action == EditAction::kIfDirtied) {
      ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 7U, 3U, "=D7"), FM_STATUS_OK);
    }
    if (test_case.read_between) {
      fm_value_t ignored{};
      ASSERT_EQ(fm_sheet_get_value(wb.handle, 0U, 0U, 0U, &ignored), FM_STATUS_OK);
    }

    const double a1_before = CachedNumberAt(wb.handle, 0U, 0U);
    const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
    fm_status_t status = FM_STATUS_OK;
    switch (test_case.action) {
      case EditAction::kValue:
        status = fm_sheet_set_number(wb.handle, 0U, 4U, 3U, 17.0);
        break;
      case EditAction::kFormula:
        status = test_case.cycle == EditCycle::kClosing ? fm_sheet_set_formula(wb.handle, 0U, 0U, 1U, "=A1+1")
                                                        : fm_sheet_set_formula(wb.handle, 0U, 5U, 3U, "=D5*2");
        break;
      case EditAction::kTwoPass: {
        std::size_t copied_sheet = std::numeric_limits<std::size_t>::max();
        status = fm_workbook_copy_sheet(wb.handle, 0U, 1U, "Copy", &copied_sheet);
        EXPECT_EQ(copied_sheet, 1U);
        break;
      }
      case EditAction::kIfDirtied: {
        fm_hyperlink_t link = FM_STRUCT_INIT(fm_hyperlink_t);
        link.rect = fm_cell_rect_t{6U, 3U, 6U, 3U};
        link.target = "https://example.invalid/";
        status = fm_sheet_set_hyperlink(wb.handle, 0U, &link);
        break;
      }
      case EditAction::kNotCounted:
        status = fm_sheet_set_column_width(wb.handle, 0U, 3U, 3U, 9.0);
        break;
    }
    ASSERT_EQ(status, FM_STATUS_OK) << fm_get_last_error_message();

    const formulon::EditCalcCounters after = wb.handle->workbook().edit_calc_counters();
    const std::uint64_t expected_settles =
        test_case.cycle == EditCycle::kClosing && test_case.calc_mode != FM_CALC_MODE_MANUAL && !test_case.read_between
            ? 1U
            : 0U;
    std::uint64_t expected_passes = 0U;
    if (test_case.calc_mode != FM_CALC_MODE_MANUAL && test_case.cycle != EditCycle::kNone) {
      if (test_case.cycle == EditCycle::kClosing) {
        expected_passes = 1U;
      } else {
        switch (test_case.action) {
          case EditAction::kValue:
          case EditAction::kFormula:
          case EditAction::kIfDirtied:
            expected_passes = 1U;
            break;
          case EditAction::kTwoPass:
            expected_passes = 2U;
            break;
          case EditAction::kNotCounted:
            expected_passes = 0U;
            break;
        }
      }
    }
    EXPECT_EQ(after.settles - before.settles, expected_settles);
    EXPECT_EQ(after.passes - before.passes, expected_passes);
    if (test_case.cycle == EditCycle::kKnown && test_case.iteration_on) {
      EXPECT_EQ(CachedNumberAt(wb.handle, 0U, 0U) - a1_before, static_cast<double>(expected_passes));
    }
  }
}

TEST(FormulonCApiEditCalc, ManualFixtureRecalculatesThenContinuesInAuto) {
  const std::vector<std::uint8_t> bytes = ReadCycleFixture("on_ca_manual.xlsx");
  ASSERT_FALSE(bytes.empty());
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), FM_STATUS_OK)
      << fm_get_last_error_message();
  EXPECT_EQ(NumberAt(wb.handle, 0U), 5.0);
  EXPECT_EQ(NumberAt(wb.handle, 3U), 50.0);

  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_EQ(NumberAt(wb.handle, 0U), 6.0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_EQ(NumberAt(wb.handle, 0U), 7.0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO), FM_STATUS_OK);
  EXPECT_EQ(NumberAt(wb.handle, 0U), 8.0);
  EXPECT_EQ(NumberAt(wb.handle, 3U), 80.0);
}

TEST(FormulonCApiEditCalc, CalculationFailureKeepsAppliedEditContext) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 0U, "=A1+1"), FM_STATUS_OK);

  wb.handle->workbook().inject_calc_failures_for_testing(1U);
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0U, 0U, 4U, 12.0), kGraphScheduleFailed);
  const std::string calc_context = fm_get_last_error_context();
  EXPECT_NE(calc_context.find("edit=applied"), std::string::npos);
  EXPECT_EQ(HasDirty(wb.handle), 1);
  EXPECT_EQ(NumberAt(wb.handle, 4U), 12.0);
}

TEST(FormulonCApiEditCalc, InvalidEditInsideCallbackReportsTheArgumentError) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  CountedMutationProbe probe;
  probe.workbook = wb.handle;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0U, &probe.cache_id), FM_STATUS_OK);
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "EDIT_PROBE";
  spec.callback = &CountedMutationFromHost;
  spec.user_data = &probe;
  const char* registered = nullptr;
  ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &registered), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 2U, "=EDIT_PROBE()"), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_TRUE(probe.called);
  EXPECT_EQ(probe.cache_remove_status, kReentrant);
  EXPECT_EQ(probe.valid_status, kReentrant);
  EXPECT_EQ(probe.invalid_status, FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(probe.invalid_context.find("edit=applied"), std::string::npos);
  EXPECT_EQ(probe.host_add_status, kReentrant);
  EXPECT_EQ(probe.host_remove_status, kReentrant);
  EXPECT_EQ(probe.host_clear_status, kReentrant);
  EXPECT_EQ(wb.handle->workbook().sheet(0).cell_at(0U, 4U), nullptr);
}

TEST(FormulonCApiEditCalc, RefusedMergeHasNoAppliedContext) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const fm_cell_rect_t merge{4U, 3U, 4U, 4U};
  fm_cell_rect_t added{};
  ExpectEditPasses(wb.handle, "add_merge", 1U, [&] { return fm_sheet_add_merge(wb.handle, 0U, &merge, &added); });
  const auto before = wb.handle->workbook().edit_calc_counters();
  EXPECT_EQ(fm_sheet_add_merge(wb.handle, 0U, &merge, &added), FM_STATUS_ALREADY_EXISTS);
  const std::string context = fm_get_last_error_context();
  EXPECT_EQ(context.find("edit=applied"), std::string::npos);
  EXPECT_EQ(wb.handle->workbook().edit_calc_counters().passes, before.passes);
}

TEST(FormulonCApiEditCalc, AddTableWithTakenNameIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const char* columns[] = {"Product", "Amount"};
  const fm_cell_rect_t rect{2U, 5U, 4U, 6U};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0U, &rect, "Sales", columns, 2U, "", 1, 0, &index), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  const fm_cell_rect_t other{2U, 8U, 4U, 9U};
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_ALREADY_EXISTS,
                             [&] { return AddTable(wb.handle, 0U, &other, "Sales", columns, 2U, "", 1, 0, &index); });
}

TEST(FormulonCApiEditCalc, InsertTableRowsPastTheDataRowsIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const char* columns[] = {"Product", "Amount"};
  const fm_cell_rect_t rect{2U, 5U, 4U, 6U};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0U, &rect, "Sales", columns, 2U, "", 1, 0, &index), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE,
                             [&] { return fm_sheet_insert_table_rows(wb.handle, 0U, index, 3U, 3U); });
}

TEST(FormulonCApiEditCalc, InsertTableColumnsPastTheColumnsIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const char* columns[] = {"Product", "Amount"};
  const fm_cell_rect_t rect{2U, 5U, 4U, 6U};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0U, &rect, "Sales", columns, 2U, "", 1, 0, &index), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE,
                             [&] { return fm_sheet_insert_table_columns(wb.handle, 0U, index, 3U, 3U); });
}

TEST(FormulonCApiEditCalc, AddDataTableOverlappingAnotherIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 0U, 1U, 3.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 1U, 1U, "=B1*B1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 2U, 0U, 2.0), FM_STATUS_OK);
  fm_data_table_t table = FM_STRUCT_INIT(fm_data_table_t);
  table.rect = {2U, 1U, 2U, 1U};
  table.has_column_input = 1;
  table.column_input_col = 1U;
  ASSERT_EQ(fm_sheet_add_data_table(wb.handle, 0U, &table, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  table.rect = {2U, 1U, 3U, 1U};
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_DATA_TABLE_INVALID,
                             [&] { return fm_sheet_add_data_table(wb.handle, 0U, &table, nullptr); });
}

TEST(FormulonCApiEditCalc, RenamePivotToATakenNameIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t other = 0;
  ASSERT_EQ(AddPivot(wb.handle, 0U, "Other", cache_id, 10U, 10U, &other), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_ALREADY_EXISTS,
                             [&] { return fm_sheet_rename_pivot(wb.handle, 0U, other, "PT"); });
}

TEST(FormulonCApiEditCalc, CopySheetToATakenNameIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  std::size_t copied = 0;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_ALREADY_EXISTS,
                             [&] { return fm_workbook_copy_sheet(wb.handle, 0U, 1U, "SHEET1", &copied); });
}

TEST(FormulonCApiEditCalc, ProgressAbortDoesNotFailTheEdit) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  bool called = false;
  const auto abort = +[](std::uint32_t, double, std::uint32_t, void* data) -> std::int32_t {
    *static_cast<bool*>(data) = true;
    return 0;
  };
  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, abort, &called), FM_STATUS_OK);
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0U, 0U, 4U, 12.0), FM_STATUS_OK);
  EXPECT_TRUE(called);
  EXPECT_EQ(NumberAt(wb.handle, 4U), 12.0);
}

TEST(FormulonCApiEditCalc, HostCallbackRefusesCountedEditsInEveryMode) {
  const std::array<std::int32_t, 3> modes = {FM_CALC_MODE_AUTO, FM_CALC_MODE_AUTO_NO_TABLE, FM_CALC_MODE_MANUAL};
  for (const std::int32_t mode : modes) {
    SCOPED_TRACE(mode);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, mode), FM_STATUS_OK);
    CountedMutationProbe probe;
    probe.workbook = wb.handle;
    fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
    spec.name = "EDIT_PROBE";
    spec.callback = &CountedMutationFromHost;
    spec.user_data = &probe;
    const char* registered = nullptr;
    ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &registered), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 0U, 4U, 7.0), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 0U, "=EDIT_PROBE()"), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
    ASSERT_TRUE(probe.called);
    EXPECT_EQ(probe.valid_status, kReentrant);
    EXPECT_EQ(probe.invalid_status, FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(probe.keep_status, kReentrant);
    EXPECT_EQ(probe.host_add_status, kReentrant);
    EXPECT_EQ(probe.host_remove_status, kReentrant);
    EXPECT_EQ(probe.host_clear_status, kReentrant);
    EXPECT_EQ(NumberAt(wb.handle, 0U), 1.0);
    EXPECT_EQ(NumberAt(wb.handle, 4U), 7.0);
  }
}

TEST(FormulonCApiEditCalc, ProgressCallbackRefusesCountedEditsInEveryMode) {
  const std::array<std::int32_t, 3> modes = {FM_CALC_MODE_AUTO, FM_CALC_MODE_AUTO_NO_TABLE, FM_CALC_MODE_MANUAL};
  for (const std::int32_t mode : modes) {
    SCOPED_TRACE(mode);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, mode), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 0U, "=B1+1"), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 1U, "=A1/2"), FM_STATUS_OK);
    ASSERT_EQ(SetIterative(wb.handle, 1, 1, -1.0), FM_STATUS_OK);
    CountedMutationProbe probe;
    probe.workbook = wb.handle;
    ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, &CountedMutationFromProgress, &probe), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
    ASSERT_TRUE(probe.called);
    EXPECT_EQ(probe.valid_status, kReentrant);
    EXPECT_EQ(probe.invalid_status, FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(probe.keep_status, kReentrant);
    EXPECT_EQ(probe.host_add_status, kReentrant);
    EXPECT_EQ(probe.host_remove_status, kReentrant);
    EXPECT_EQ(probe.host_clear_status, kReentrant);
    EXPECT_EQ(wb.handle->workbook().sheet(0).cell_at(0U, 4U), nullptr);
  }
}

TEST(FormulonCApiEditCalc, ValueKindsAdvanceOnce) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const std::array<std::uint8_t, 33> png = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0,    0,    0,
                                            13,   'I', 'H', 'D', 'R',  0,    0,    0,    16,   0,    0,
                                            0,    8,   8,   6,   0,    0,    0,    0x1F, 0x15, 0xC4, 0x89};
  fm_cell_picture_t picture = FM_STRUCT_INIT(fm_cell_picture_t);
  picture.bytes = png.data();
  picture.len = png.size();
  ASSERT_EQ(fm_sheet_set_cell_picture(wb.handle, 0U, 4U, 3U, &picture), FM_STATUS_OK);

  std::array<fm_value_t, 6> values{};
  values[0].kind = FM_VALUE_KIND_NUMBER;
  values[0].u.number = 42.0;
  values[1].kind = FM_VALUE_KIND_TEXT;
  values[1].u.text = "text";
  values[2].kind = FM_VALUE_KIND_BOOL;
  values[2].u.boolean = 1;
  values[3].kind = FM_VALUE_KIND_ERROR;
  values[3].u.error_code = static_cast<std::int32_t>(formulon::ErrorCode::NA);
  values[4].kind = FM_VALUE_KIND_BLANK;
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0U, 4U, 3U, &values[5]), FM_STATUS_OK);
  ASSERT_EQ(values[5].kind, FM_VALUE_KIND_PICTURE);

  for (const fm_value_t& value : values) {
    SCOPED_TRACE(value.kind);
    ExpectEditPasses(wb.handle, "set_value", 1U, [&] { return fm_sheet_set_value(wb.handle, 0U, 5U, 3U, &value); });
    fm_value_t actual{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0U, 5U, 3U, &actual), FM_STATUS_OK);
    EXPECT_EQ(actual.kind, value.kind);
    if (value.kind == FM_VALUE_KIND_PICTURE) {
      EXPECT_EQ(actual.u.picture_id, value.u.picture_id);
    }
  }
}

TEST(FormulonCApiEditCalc, CalcSettingsCountTransitionsAndSameValueSets) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  struct ModeStep {
    std::int32_t mode;
    std::uint64_t passes;
  };
  const ModeStep steps[] = {{FM_CALC_MODE_MANUAL, 0U},        {FM_CALC_MODE_MANUAL, 0U}, {FM_CALC_MODE_AUTO, 1U},
                            {FM_CALC_MODE_AUTO_NO_TABLE, 1U}, {FM_CALC_MODE_AUTO, 1U},   {FM_CALC_MODE_AUTO, 1U}};
  for (const ModeStep& step : steps) {
    SCOPED_TRACE(step.mode);
    ExpectEditPasses(wb.handle, "set_calc_mode", step.passes,
                     [&] { return fm_workbook_set_calc_mode(wb.handle, step.mode); });
  }
  ExpectEditPasses(wb.handle, "update_iterative SET", 1U, [&] { return SetIterative(wb.handle, 1, 1, 0.0); });
  ExpectEditPasses(wb.handle, "update_iterative KEEP", 0U, [&] { return SetIterative(wb.handle, -1, -1, -1.0); });
  ExpectEditPasses(wb.handle, "set_date1904", 1U, [&] { return fm_workbook_set_date1904(wb.handle, 0); });
  ExpectEditPasses(wb.handle, "set_full_precision", 1U, [&] { return fm_workbook_set_full_precision(wb.handle, 1); });
}

TEST(FormulonCApiEditCalc, RemovingAPivotCacheWithoutSlicersDoesNotAdvance) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0U, &cache_id), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  ExpectEditPasses(wb.handle, "remove_pivot_cache", 0U,
                   [&] { return fm_workbook_remove_pivot_cache(wb.handle, cache_id); });
}

TEST(FormulonCApiEditCalc, HyperlinkWritesAndBulkClearAdvance) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 4U, 3U, 7.0), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_hyperlink_t link = FM_STRUCT_INIT(fm_hyperlink_t);
  link.rect = {4U, 3U, 4U, 3U};
  link.target = "https://example.invalid/";
  ExpectEditPasses(wb.handle, "set_hyperlink with a value", 0U,
                   [&] { return fm_sheet_set_hyperlink(wb.handle, 0U, &link); });
  link.rect = {6U, 3U, 6U, 3U};
  ExpectEditPasses(wb.handle, "set_hyperlink on a blank", 1U,
                   [&] { return fm_sheet_set_hyperlink(wb.handle, 0U, &link); });
  ExpectEditPasses(wb.handle, "remove_hyperlink", 0U,
                   [&] { return fm_sheet_remove_hyperlink(wb.handle, 0U, &link.rect); });
  ExpectEditPasses(wb.handle, "clear_hyperlinks", 1U, [&] { return fm_sheet_clear_hyperlinks(wb.handle, 0U); });
}

TEST(FormulonCApiEditCalc, TablePatchCountsActualResizeAndCellWrites) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const char* columns[] = {"Product", "Amount"};
  const fm_cell_rect_t rect{2U, 1U, 4U, 2U};
  std::size_t index = 0;
  ExpectEditPasses(wb.handle, "add_table", 1U,
                   [&] { return AddTable(wb.handle, 0U, &rect, "Sales", columns, 2U, "", 1, 0, &index); });
  fm_auto_filter_t table_filter = FM_STRUCT_INIT(fm_auto_filter_t);
  table_filter.range = rect;
  ExpectEditPasses(wb.handle, "set_table_auto_filter", 1U,
                   [&] { return fm_sheet_set_table_auto_filter(wb.handle, 0U, index, &table_filter); });
  ExpectEditPasses(wb.handle, "apply_table_auto_filter", 1U,
                   [&] { return fm_sheet_apply_table_auto_filter(wb.handle, 0U, index); });
  ExpectEditPasses(wb.handle, "clear_table_auto_filter_criteria", 1U,
                   [&] { return fm_sheet_clear_table_auto_filter_criteria(wb.handle, 0U, index); });
  fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
  ExpectEditPasses(wb.handle, "update_table KEEP", 0U,
                   [&] { return fm_sheet_update_table(wb.handle, 0U, index, &patch); });
  ExpectEditPasses(wb.handle, "update_table setting a calculated column", 1U,
                   [&] { return SetTableColumnCalculatedFormula(wb.handle, 0U, index, 1U, "=2"); });
  ExpectEditPasses(wb.handle, "update_table setting the same formula", 0U,
                   [&] { return SetTableColumnCalculatedFormula(wb.handle, 0U, index, 1U, "=2"); });
  patch.header_row_op = FM_PATCH_OP_SET;
  patch.header_row = 0;
  patch.range_op = FM_PATCH_OP_SET;
  patch.range = {3U, 1U, 4U, 2U};
  ExpectEditPasses(wb.handle, "update_table hiding the header", 1U,
                   [&] { return fm_sheet_update_table(wb.handle, 0U, index, &patch); });

  const fm_cell_rect_t other{2U, 5U, 4U, 6U};
  ASSERT_EQ(AddTable(wb.handle, 0U, &other, "Inventory", columns, 2U, "", 1, 0, &index), FM_STATUS_OK);
  patch.range = {3U, 5U, 5U, 6U};
  ExpectEditPasses(wb.handle, "update_table hiding the header and resizing", 2U,
                   [&] { return fm_sheet_update_table(wb.handle, 0U, index, &patch); });
  ExpectEditPasses(wb.handle, "insert_table_columns", 2U,
                   [&] { return fm_sheet_insert_table_columns(wb.handle, 0U, index, 2U, 2U); });
  ExpectEditPasses(wb.handle, "insert_table_rows", 1U,
                   [&] { return fm_sheet_insert_table_rows(wb.handle, 0U, index, 1U, 1U); });
  std::string column_name;
  ExpectEditPasses(wb.handle, "rename_table_column", 1U, [&] {
    const char* out = nullptr;
    const fm_status_t status = fm_sheet_rename_table_column(wb.handle, 0U, index, 1U, "Quantity", &out);
    if (out != nullptr) {
      column_name = out;
    }
    return status;
  });
  EXPECT_EQ(column_name, "Quantity");
  ExpectEditPasses(wb.handle, "remove_table", 1U, [&] { return fm_sheet_remove_table(wb.handle, 0U, index); });
}

TEST(FormulonCApiEditCalc, PhoneticRenderingCountsTypeChangesOnly) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0U, 4U, 3U, "東京"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  ExpectEditPasses(wb.handle, "set_cell_phonetic", 1U,
                   [&] { return fm_sheet_set_cell_phonetic(wb.handle, 0U, 4U, 3U, "とうきょう"); });
  const fm_phonetic_run_t run{0U, 2U, 0U, 0U, "トウキョウ"};
  ExpectEditPasses(wb.handle, "set_cell_phonetic_runs", 1U, [&] {
    return fm_sheet_set_cell_phonetic_runs(wb.handle, 0U, 4U, 3U, FM_TEXT_OFFSET_UNIT_UTF16, &run, 1U);
  });
  fm_phonetic_properties_t properties = FM_STRUCT_INIT(fm_phonetic_properties_t);
  properties.type = FM_PHONETIC_TYPE_HIRAGANA;
  properties.alignment = FM_PHONETIC_ALIGNMENT_CENTER;
  ExpectEditPasses(wb.handle, "set_cell_phonetic_properties changing type", 2U,
                   [&] { return fm_sheet_set_cell_phonetic_properties(wb.handle, 0U, 4U, 3U, &properties); });
  properties.alignment = FM_PHONETIC_ALIGNMENT_LEFT;
  ExpectEditPasses(wb.handle, "set_cell_phonetic_properties changing alignment", 0U,
                   [&] { return fm_sheet_set_cell_phonetic_properties(wb.handle, 0U, 4U, 3U, &properties); });
  EXPECT_EQ(HasDirty(wb.handle), 0);
}

TEST(FormulonCApiEditCalc, PrintAreaAndPivotFieldMovesAdvanceOnce) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const fm_cell_rect_t area{2U, 1U, 7U, 5U};
  ExpectEditPasses(wb.handle, "set_print_area", 1U, [&] { return fm_sheet_set_print_area(wb.handle, 0U, &area, 1U); });
  ExpectEditPasses(wb.handle, "clear print area", 1U,
                   [&] { return fm_sheet_set_print_area(wb.handle, 0U, nullptr, 0U); });
  fm_print_titles_t titles = FM_STRUCT_INIT(fm_print_titles_t);
  titles.has_rows = 1;
  titles.last_row = 1U;
  ExpectEditPasses(wb.handle, "set_print_titles", 1U,
                   [&] { return fm_sheet_set_print_titles(wb.handle, 0U, &titles); });
  ExpectEditPasses(wb.handle, "clear print titles", 1U,
                   [&] { return fm_sheet_set_print_titles(wb.handle, 0U, nullptr); });
  const std::uint32_t region = 0;
  ExpectEditPasses(wb.handle, "set_pivot_column_field_order", 1U,
                   [&] { return fm_sheet_set_pivot_column_field_order(wb.handle, 0U, pivot_index, &region, 1U); });
  std::uint32_t field = 99;
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_column_field_order(wb.handle, 0U, pivot_index, &field, 1U, &count), FM_STATUS_OK);
  EXPECT_EQ(count, 1U);
  EXPECT_EQ(field, region);
  ExpectEditPasses(wb.handle, "project_pivot", 1U, [&] { return fm_sheet_project_pivot(wb.handle, 0U, pivot_index); });
}

TEST(FormulonCApiEditCalc, SwitchingToManualKeepsTheLoadedCache) {
  const std::vector<std::uint8_t> bytes = ReadCycleFixture("on_ca_c191029.xlsx");
  ASSERT_FALSE(bytes.empty());
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  EXPECT_EQ(NumberAt(wb.handle, 0U), 19.0);
}

TEST(FormulonCApiEditCalc, CellSettersAndStructuralEditsAdvanceOnce) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  ExpectEditPasses(wb.handle, "set_number", 1U, [&] { return fm_sheet_set_number(wb.handle, 0U, 0U, 3U, 4.0); });
  ExpectEditPasses(wb.handle, "set_text", 1U, [&] { return fm_sheet_set_text(wb.handle, 0U, 0U, 3U, "cell"); });
  ExpectEditPasses(wb.handle, "set_bool", 1U, [&] { return fm_sheet_set_bool(wb.handle, 0U, 0U, 3U, 1); });
  ExpectEditPasses(wb.handle, "set_error", 1U,
                   [&] { return fm_sheet_set_error(wb.handle, 0U, 0U, 3U, FM_ERROR_CODE_NA); });
  ExpectEditPasses(wb.handle, "set_blank", 1U, [&] { return fm_sheet_set_blank(wb.handle, 0U, 0U, 3U); });
  ExpectEditPasses(wb.handle, "set_formula", 1U, [&] { return fm_sheet_set_formula(wb.handle, 0U, 0U, 3U, "=1"); });
  const fm_cell_rect_t array{4U, 3U, 5U, 3U};
  ExpectEditPasses(wb.handle, "set_array_formula", 1U,
                   [&] { return fm_sheet_set_array_formula(wb.handle, 0U, &array, "=1"); });
  ExpectEditPasses(wb.handle, "insert_rows", 1U, [&] { return fm_sheet_insert_rows(wb.handle, 0U, 8U, 8U); });
  ExpectEditPasses(wb.handle, "delete_rows", 1U, [&] { return fm_sheet_delete_rows(wb.handle, 0U, 8U, 8U); });
  ExpectEditPasses(wb.handle, "insert_columns", 1U, [&] { return fm_sheet_insert_columns(wb.handle, 0U, 8U, 8U); });
  ExpectEditPasses(wb.handle, "delete_columns", 1U, [&] { return fm_sheet_delete_columns(wb.handle, 0U, 8U, 8U); });
  const fm_cell_rect_t band{8U, 8U, 8U, 8U};
  ExpectEditPasses(wb.handle, "insert_cells", 1U,
                   [&] { return fm_sheet_insert_cells(wb.handle, 0U, &band, FM_CELL_SHIFT_DOWN); });
  ExpectEditPasses(wb.handle, "delete_cells", 1U,
                   [&] { return fm_sheet_delete_cells(wb.handle, 0U, &band, FM_CELL_SHIFT_UP); });
}

TEST(FormulonCApiEditCalc, SheetAndNameEditsAdvance) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  std::size_t sheet = 0;
  ExpectEditPasses(wb.handle, "add_sheet", 1U, [&] { return fm_workbook_add_sheet(wb.handle, "Spare", 1U, &sheet); });
  ASSERT_EQ(sheet, 1U);
  ExpectEditPasses(wb.handle, "rename_sheet", 1U,
                   [&] { return fm_workbook_rename_sheet(wb.handle, sheet, "Renamed"); });
  std::size_t copied = 0;
  ExpectEditPasses(wb.handle, "copy_sheet", 2U,
                   [&] { return fm_workbook_copy_sheet(wb.handle, sheet, 2U, "Copy", &copied); });
  ASSERT_EQ(copied, 2U);
  ExpectEditPasses(wb.handle, "move_sheet", 1U, [&] { return fm_workbook_move_sheet(wb.handle, copied, 1U); });
  ExpectEditPasses(wb.handle, "remove_sheet", 1U, [&] { return fm_workbook_remove_sheet(wb.handle, 1U); });
  ExpectEditPasses(wb.handle, "set_defined_name", 1U, [&] { return SetDefinedName(wb.handle, "Sample", "1"); });
  ExpectEditPasses(wb.handle, "remove_defined_name", 1U, [&] {
    return fm_workbook_remove_defined_name(wb.handle, "Sample", FM_DEFINED_NAME_SCOPE_WORKBOOK);
  });
}

// Mac Excel runs no recalc pass for a format-only edit, so the counter cycle stays put.
TEST(FormulonCApiEditCalc, FormatEditsDoNotAdvance) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const fm_cell_rect_t cell{0U, 3U, 0U, 3U};
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.number_format_op = FM_PATCH_OP_SET;
  patch.number_format = "0.00";
  ExpectEditPasses(wb.handle, "update_cell_format", 0U,
                   [&] { return fm_sheet_update_cell_format(wb.handle, 0U, &cell, &patch); });
  int32_t present = 0;
  std::uint32_t xf = 0;
  ASSERT_EQ(fm_sheet_get_cell_xf_index(wb.handle, 0U, 0U, 3U, &present, &xf), FM_STATUS_OK);
  ASSERT_EQ(present, 1);
  const fm_cell_rect_t other{1U, 3U, 2U, 3U};
  ExpectEditPasses(wb.handle, "set_range_xf_index", 0U,
                   [&] { return fm_sheet_set_range_xf_index(wb.handle, 0U, &other, xf); });
  ExpectEditPasses(wb.handle, "set_cell_xf_index", 0U,
                   [&] { return fm_sheet_set_cell_xf_index(wb.handle, 0U, 4U, 3U, xf); });
}

// A row edit on another sheet steps the untouched counter cycle exactly once, whether or not it shifts a name.
TEST(FormulonCApiEditCalc, RowEditsAdvanceOnceWithOrWithoutAShiftedName) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t data = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Data", 1U, &data), FM_STATUS_OK);
  ASSERT_EQ(SetDefinedName(wb.handle, "Rate", "Data!$A$5"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 1U, "=ROW(Rate)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  EXPECT_EQ(NumberAt(wb.handle, 1U), 5.0);
  ExpectEditPasses(wb.handle, "insert_rows_shifting_the_name", 1U,
                   [&] { return fm_sheet_insert_rows(wb.handle, data, 0U, 1U); });
  EXPECT_EQ(NumberAt(wb.handle, 1U), 7.0);
  ExpectEditPasses(wb.handle, "delete_rows_shifting_the_name", 1U,
                   [&] { return fm_sheet_delete_rows(wb.handle, data, 0U, 1U); });
  EXPECT_EQ(NumberAt(wb.handle, 1U), 5.0);
  ExpectEditPasses(wb.handle, "insert_rows_below_the_name", 1U,
                   [&] { return fm_sheet_insert_rows(wb.handle, data, 10U, 10U); });
  ExpectEditPasses(wb.handle, "delete_rows_below_the_name", 1U,
                   [&] { return fm_sheet_delete_rows(wb.handle, data, 10U, 10U); });
  EXPECT_EQ(NumberAt(wb.handle, 1U), 5.0);
}

TEST(FormulonCApiEditCalc, FiltersAndOutlineSettersCountSameValueEdits) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = {2U, 1U, 4U, 2U};
  ExpectEditPasses(wb.handle, "set_auto_filter", 1U, [&] { return fm_sheet_set_auto_filter(wb.handle, 0U, &filter); });
  ExpectEditPasses(wb.handle, "apply_auto_filter", 1U, [&] { return fm_sheet_apply_auto_filter(wb.handle, 0U); });
  ExpectEditPasses(wb.handle, "clear_auto_filter_criteria", 1U,
                   [&] { return fm_sheet_clear_auto_filter_criteria(wb.handle, 0U); });
  ExpectEditPasses(wb.handle, "set_auto_filter_xml", 1U,
                   [&] { return fm_sheet_set_auto_filter_xml(wb.handle, 0U, "<autoFilter ref=\"B3:C5\"/>"); });
  for (int i = 0; i < 2; ++i) {
    SCOPED_TRACE(i);
    ExpectEditPasses(wb.handle, "set_row_hidden", 1U,
                     [&] { return fm_sheet_set_row_hidden(wb.handle, 0U, 6U, 6U, 1); });
    ExpectEditPasses(wb.handle, "set_row_collapsed", 1U,
                     [&] { return fm_sheet_set_row_collapsed(wb.handle, 0U, 6U, 6U, 1); });
    ExpectEditPasses(wb.handle, "set_column_collapsed", 1U,
                     [&] { return fm_sheet_set_column_collapsed(wb.handle, 0U, 6U, 6U, 1); });
  }
}

TEST(FormulonCApiEditCalc, DataTableAddAndRemoveAdvanceOnce) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t sheet = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Inputs", 1U, &sheet), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, sheet, 0U, 1U, 3.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, sheet, 1U, 1U, "=B1*B1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, sheet, 2U, 0U, 2.0), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_data_table_t table = FM_STRUCT_INIT(fm_data_table_t);
  table.rect = {2U, 1U, 2U, 1U};
  table.has_column_input = 1;
  table.column_input_col = 1U;
  ExpectEditPasses(wb.handle, "add_data_table", 1U,
                   [&] { return fm_sheet_add_data_table(wb.handle, sheet, &table, nullptr); });
  fm_value_t result{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, sheet, 2U, 1U, &result), FM_STATUS_OK);
  ASSERT_EQ(result.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(result.u.number, 4.0);
  ExpectEditPasses(wb.handle, "remove_data_table", 1U,
                   [&] { return fm_sheet_remove_data_table(wb.handle, sheet, 2U, 1U); });
}

TEST(FormulonCApiEditCalc, RecalcOfUnobservedLoadedCycleSettlesBeforeThePass) {
  for (const char* fixture : {"on_ca_c191029.xlsx", "on_noca_c181029.xlsx"}) {
    for (const bool parallel : {false, true}) {
      SCOPED_TRACE(fixture);
      SCOPED_TRACE(parallel);
      const auto bytes = ReadCycleFixture(fixture);
      ASSERT_FALSE(bytes.empty());
      WorkbookGuard wb;
      ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), FM_STATUS_OK);
      ASSERT_EQ(parallel ? fm_workbook_recalc_parallel(wb.handle, 2U, nullptr) : fm_workbook_recalc(wb.handle),
                FM_STATUS_OK);
      EXPECT_EQ(NumberAt(wb.handle, 0U), 23.0);
    }
  }
}

TEST(FormulonCApiEditCalc, AcyclicFormulaChainsStayLazy) {
  constexpr std::uint32_t rows = 10000U;
  for (const bool top_down : {false, true}) {
    SCOPED_TRACE(top_down);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    const auto before = wb.handle->workbook().edit_calc_counters();
    for (std::uint32_t i = 0; i < rows; ++i) {
      const std::uint32_t row = top_down ? i : rows - 1U - i;
      const std::string formula = "=A" + std::to_string(row + 2U);
      ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, row, 0U, formula.c_str()), FM_STATUS_OK);
    }
    const auto after = wb.handle->workbook().edit_calc_counters();
    EXPECT_EQ(after.settles - before.settles, 0U);
    EXPECT_EQ(after.passes - before.passes, 0U);
    EXPECT_LE(after.closure_visits - before.closure_visits, 8U * rows);
    EXPECT_EQ(HasDirty(wb.handle), 1);
  }
}

TEST(FormulonCApiCalcMode, FreshWorkbookDefaultsToAuto) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  int32_t mode = FM_CALC_MODE_MANUAL;  // poison
  ASSERT_EQ(fm_workbook_get_calc_mode(wb.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_AUTO);
}

TEST(FormulonCApiCalcMode, SetThenGetReturnsRequestedMode) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  int32_t mode = FM_CALC_MODE_AUTO;
  ASSERT_EQ(fm_workbook_get_calc_mode(wb.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_MANUAL);

  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO_NO_TABLE), 0);
  ASSERT_EQ(fm_workbook_get_calc_mode(wb.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_AUTO_NO_TABLE);

  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO), 0);
  ASSERT_EQ(fm_workbook_get_calc_mode(wb.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_AUTO);
}

TEST(FormulonCApiCalcMode, IterativeEnabledTogglePreservesConfiguredLimits) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(SetIterative(wb.handle, 0, 42, 0.25), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, -1, -1.0), 0);

  const fm_iterative_settings_info_t info = ReadIterative(wb.handle);
  EXPECT_EQ(info.enabled, 1);
  EXPECT_EQ(info.max_iterations, 42);
  EXPECT_EQ(info.max_change, 0.25);
}

// The setter refuses a count above Excel's own setter range and keeps the stored one.
TEST(FormulonCApiCalcMode, IterativeMaxIterationsAboveExcelsLimitIsRefused) {
  constexpr int32_t kExcelLimit = 32767;
  const std::int32_t oversized[] = {
      32768,
      100000,
      std::numeric_limits<std::int32_t>::max(),
  };
  for (const std::int32_t requested : oversized) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    const std::int32_t before = ReadIterative(wb.handle).max_iterations;
    EXPECT_EQ(SetIterative(wb.handle, 1, requested, 0.001), FM_STATUS_INVALID_ARGUMENT) << requested;
    EXPECT_STREQ(fm_get_last_error_message(), "max_iterations must be in 1..32767") << requested;
    EXPECT_EQ(ReadIterative(wb.handle).max_iterations, before) << requested;
  }
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, kExcelLimit, 0.001), 0);
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, kExcelLimit);
}

// A file's count outside the setter's range reads back (saturated to int32), is accepted when restated, and stays as
// stored; any other out-of-range value is refused.
TEST(FormulonCApiCalcMode, IterativeHeldCountOutsideTheSetterRangeStaysAsStored) {
  WorkbookGuard wb;
  ASSERT_NO_FATAL_FAILURE(LoadWithIterateCount("100000", &wb));
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 100000);

  EXPECT_EQ(SetIterative(wb.handle, 1, 100000, 0.001), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 100000);

  EXPECT_EQ(SetIterative(wb.handle, 1, 100001, 0.001), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "max_iterations must be in 1..32767");
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 100000);

  // A patch that sets only `enabled` or only `max_change` leaves the held count alone.
  ASSERT_EQ(SetIterative(wb.handle, 0, -1, -1.0), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 100000);
  ASSERT_EQ(SetIterative(wb.handle, -1, -1, 0.5), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 100000);

  // An in-range value replaces it.
  ASSERT_EQ(SetIterative(wb.handle, -1, 42, -1.0), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 42);
}

// A count past int32 reads back saturated; restating the saturated value keeps the stored count in the saved file.
TEST(FormulonCApiCalcMode, IterativeHeldCountPastInt32IsKeptOnRestatingTheSaturatedValue) {
  WorkbookGuard wb;
  ASSERT_NO_FATAL_FAILURE(LoadWithIterateCount("4000000000", &wb));
  constexpr std::int32_t kSaturated = std::numeric_limits<std::int32_t>::max();
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, kSaturated);
  EXPECT_EQ(SetIterative(wb.handle, 1, kSaturated, 0.001), 0) << fm_get_last_error_message();

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  std::string workbook_xml;
  ASSERT_TRUE(
      formulon::test::extract_part(formulon::io::ByteSpan{saved.data, saved.len}, "xl/workbook.xml", &workbook_xml));
  EXPECT_NE(workbook_xml.find("iterateCount=\"4000000000\""), std::string::npos) << workbook_xml;
}

// Restating a held count outside the setter's range changes nothing, so it runs no calculation pass.
TEST(FormulonCApiCalcMode, RestatingAHeldCountOutsideTheSetterRangeCalculatesNothing) {
  WorkbookGuard wb;
  ASSERT_NO_FATAL_FAILURE(LoadWithIterateCount("100000", &wb));
  // A converging cycle, so a counted edit has a pass to run.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 0U, "=A1/2+1"), 0) << fm_get_last_error_message();
  const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
  ASSERT_EQ(SetIterative(wb.handle, -1, 100000, -1.0), 0) << fm_get_last_error_message();
  const formulon::EditCalcCounters restated = wb.handle->workbook().edit_calc_counters();
  EXPECT_EQ(restated.passes, before.passes);
  EXPECT_EQ(restated.settles, before.settles);
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 100000);

  ASSERT_EQ(SetIterative(wb.handle, -1, 42, -1.0), 0) << fm_get_last_error_message();
  EXPECT_EQ(wb.handle->workbook().edit_calc_counters().passes, restated.passes + 1U);
}

// A file's count of 0 reads back as 0 and may be restated; the setter refuses 0 otherwise.
TEST(FormulonCApiCalcMode, IterativeHeldZeroCountReadsBackAndMayBeRestated) {
  WorkbookGuard wb;
  ASSERT_NO_FATAL_FAILURE(LoadWithIterateCount("0", &wb));
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 0);
  EXPECT_EQ(SetIterative(wb.handle, 1, 0, 0.001), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 0);
}

// Both ends of the accepted range are stored unchanged.
TEST(FormulonCApiCalcMode, IterativeMaxIterationsKeepsInRangeValues) {
  constexpr int32_t kExcelLimit = 32767;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  ASSERT_EQ(SetIterative(wb.handle, 1, kExcelLimit, 0.001), 0);
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, kExcelLimit);

  ASSERT_EQ(SetIterative(wb.handle, 1, 1, 0.001), 0);
  EXPECT_EQ(ReadIterative(wb.handle).max_iterations, 1);
}

TEST(FormulonCApiCalcMode, UnknownModeRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // The setter accepts a raw int32_t so FFI callers can probe the complete
  // invalid domain without constructing an out-of-domain C enum.
  const std::int32_t invalid_modes[] = {
      99,
      std::numeric_limits<std::int32_t>::min(),
      std::numeric_limits<std::int32_t>::max(),
  };
  for (const std::int32_t raw : invalid_modes) {
    const fm_status_t rc = fm_workbook_set_calc_mode(wb.handle, raw);
    EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument)) << raw;
  }
  // Workbook state should be unchanged after a rejected set.
  int32_t mode = FM_CALC_MODE_MANUAL;
  ASSERT_EQ(fm_workbook_get_calc_mode(wb.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_AUTO);
}

TEST(FormulonCApiCalcMode, ExcelProfileIdDefaultsToWinEnAndRoundTrips) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  const char* profile = nullptr;
  ASSERT_EQ(fm_workbook_get_profile_id(wb.handle, &profile), 0);
  ASSERT_STREQ(profile, "win-365-en_US");

  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  ASSERT_EQ(fm_workbook_get_profile_id(wb.handle, &profile), 0);
  EXPECT_STREQ(profile, "mac-365-ja_JP");

  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  ASSERT_EQ(fm_workbook_get_profile_id(wb.handle, &profile), 0);
  EXPECT_STREQ(profile, "win-365-ja_JP");
}

TEST(FormulonCApiCalcMode, ExcelProfileSwitchDirtiesProfileSensitiveFormulas) {
  // CODE() special-cases U+9AD9 to 38526 only under the win-365-ja_JP host
  // (eval/info_lazy.cpp); recalc alone is dirty-only, so a profile switch
  // has to mark every formula dirty itself or the cached win-profile value
  // survives the switch unrecomputed.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=CODE(\"\xe9\xab\x99\")"), 0);  // U+9AD9
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  ASSERT_EQ(v.u.number, 38526.0);

  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_NE(v.u.number, 38526.0) << "the profile switch must dirty CODE() so it re-evaluates under the new host";
}

TEST(FormulonCApiCalcMode, UnknownExcelProfileIdRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_status_t rc = fm_workbook_set_profile_id(wb.handle, "linux-365-ja_JP");
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  rc = fm_workbook_set_profile_id(wb.handle, "mac-365-pt_PT");
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));

  const char* profile = nullptr;
  ASSERT_EQ(fm_workbook_get_profile_id(wb.handle, &profile), 0);
  EXPECT_STREQ(profile, "win-365-en_US");
}

TEST(FormulonCApiCalcMode, NullArgsReturnBindingNullPointer) {
  int32_t mode = FM_CALC_MODE_AUTO;
  EXPECT_EQ(fm_workbook_get_calc_mode(nullptr, &mode),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_workbook_get_calc_mode(wb.handle, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  EXPECT_EQ(fm_workbook_set_calc_mode(nullptr, FM_CALC_MODE_AUTO),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  const char* profile = nullptr;
  EXPECT_EQ(fm_workbook_get_profile_id(nullptr, &profile),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_profile_id(wb.handle, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_set_profile_id(nullptr, "mac-365-ja_JP"),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_set_profile_id(wb.handle, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
}

TEST(FormulonCApiCalcMode, ManualModeRoundTripsThroughOoxml) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=1+1"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  ASSERT_GT(saved.len, 0U);

  WorkbookGuard wb2;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &wb2.handle), 0);
  int32_t mode = FM_CALC_MODE_AUTO;
  ASSERT_EQ(fm_workbook_get_calc_mode(wb2.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_MANUAL);
}

TEST(FormulonCApiCalcMode, AutoNoTableModeRoundTripsThroughOoxml) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO_NO_TABLE), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);

  WorkbookGuard wb2;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &wb2.handle), 0);
  int32_t mode = FM_CALC_MODE_AUTO;
  ASSERT_EQ(fm_workbook_get_calc_mode(wb2.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_AUTO_NO_TABLE);
}

TEST(FormulonCApiCalcMode, IterativeOptionsRoundTripThroughCalcPr) {
  // The reader/writer parses iterate / iterateCount / iterateDelta on
  // the same `<calcPr>` element. Drive the full round-trip through the
  // `fm_workbook_update_iterative` setter and confirm a reload preserves
  // the iterative-on flag together with calcMode.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(SetIterative(wb.handle, /*enabled=*/1, /*max_iterations=*/25, /*max_change=*/0.005), 0);
  // Use an acyclic formula to keep the save focused on calculation settings.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=42"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);

  WorkbookGuard wb2;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &wb2.handle), 0);
  int32_t mode = FM_CALC_MODE_AUTO;
  ASSERT_EQ(fm_workbook_get_calc_mode(wb2.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_MANUAL);
  const fm_iterative_settings_info_t loaded = ReadIterative(wb2.handle);
  EXPECT_EQ(loaded.enabled, 1);
  EXPECT_EQ(loaded.max_iterations, 25);
  EXPECT_EQ(loaded.max_change, 0.005);
  // A cycle advances only with iteration on; with it off A1 would hold 0.
  ASSERT_EQ(fm_sheet_set_formula(wb2.handle, 0, 0, 0, "=B1+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb2.handle, 0, 0, 1, "=A1"), 0);
  EXPECT_EQ(fm_workbook_recalc(wb2.handle), 0);
  fm_value_t a1{};
  ASSERT_EQ(fm_sheet_get_value(wb2.handle, 0, 0, 0, &a1), 0);
  ASSERT_EQ(a1.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_GT(a1.u.number, 0.0);
}

TEST(FormulonCApiCalcMode, AutoModeRoundTripsAsAuto) {
  // A new workbook saved without a calc-mode change reloads in Auto mode.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // No set_calc_mode call → Auto by default.

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);

  WorkbookGuard wb2;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &wb2.handle), 0);
  int32_t mode = FM_CALC_MODE_MANUAL;  // poison
  ASSERT_EQ(fm_workbook_get_calc_mode(wb2.handle, &mode), 0);
  EXPECT_EQ(mode, FM_CALC_MODE_AUTO);
}

namespace {

// A1 = 1, B1 = A1+1 caching 99 and C1 = "a"&" " caching "a", in an automatic workbook with the current calcId
// (`full_calc_on_load` adds fullCalcOnLoad).
void LoadStaleCacheBook(WorkbookGuard* out, bool full_calc_on_load = false) {
  const std::string calc_pr =
      full_calc_on_load ? "<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/>" : "<calcPr calcId=\"191029\"/>";
  std::string workbook(formulon::test::kOneSheetWorkbookXml);
  workbook.insert(workbook.find("</workbook>"), calc_pr + std::string(formulon::test::kExcelSavedCalcFeaturesXml));
  workbook.insert(workbook.find("<sheets>"), formulon::test::kExcelSavedFileVersionXml);
  const std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">"
      "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>99</v></c>"
      "<c r=\"C1\" t=\"str\"><f>\"a\"&amp;\" \"</f><v>a</v></c></row></sheetData></worksheet>";
  const std::vector<std::uint8_t> package =
      formulon::test::BuildOoxmlPackage(formulon::test::OoxmlContentTypes(formulon::test::kXlsxWorkbookContentType),
                                        sheet, workbook, formulon::test::kOneSheetWorkbookRels);
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &out->handle), 0);
}

int32_t HasDirty(const fm_workbook_t* wb) {
  int32_t dirty = -1;
  EXPECT_EQ(fm_workbook_has_dirty_cells(wb, &dirty), 0);
  return dirty;
}

double NumberAt(const fm_workbook_t* wb, uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0, 0, col, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  return v.kind == FM_VALUE_KIND_NUMBER ? v.u.number : -1.0;
}

std::string TextAt(const fm_workbook_t* wb, uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0, 0, col, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_TEXT);
  return v.kind == FM_VALUE_KIND_TEXT && v.u.text != nullptr ? std::string(v.u.text) : std::string();
}

}  // namespace

TEST(CycleRecalcPass, SaveDoesNotAdvance) {
  for (const int32_t mode : {FM_CALC_MODE_AUTO, FM_CALC_MODE_MANUAL}) {
    SCOPED_TRACE(mode);
    const std::vector<std::uint8_t> bytes = ReadCycleFixture("on_noca_c191029.xlsx");
    ASSERT_FALSE(bytes.empty());
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, mode), 0);
    ASSERT_EQ(fm_workbook_set_calc_on_save(wb.handle, 1), 0);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 12, "=40+2"), 0);
    EXPECT_EQ(HasDirty(wb.handle), 1);

    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(HasDirty(wb.handle), 0);
    EXPECT_EQ(NumberAt(wb.handle, 0), 19.0);
    EXPECT_EQ(NumberAt(wb.handle, 12), 42.0);
  }
}

TEST(FormulonCApiEditCalc, FullRecalcOfAcyclicBookDoesNotSettleFirst) {
  WorkbookGuard wb;
  ASSERT_NO_FATAL_FAILURE(LoadStaleCacheBook(&wb, true));
  EXPECT_EQ(HasDirty(wb.handle), 1);
  const auto before = wb.handle->workbook().edit_calc_counters();
  fm_parallel_recalc_stats_info_t stats = FM_STRUCT_INIT(fm_parallel_recalc_stats_info_t);
  ASSERT_EQ(fm_workbook_recalc_full_parallel(wb.handle, 2U, &stats), FM_STATUS_OK);
  const auto after = wb.handle->workbook().edit_calc_counters();
  EXPECT_EQ(after.settles - before.settles, 0U);
  EXPECT_EQ(after.passes - before.passes, 0U);
  EXPECT_EQ(stats.cells_evaluated, 2U);
  EXPECT_EQ(NumberAt(wb.handle, 1U), 2.0);
}

TEST(FormulonCApiCalcMode, FullRecalcRecomputesTheValuesABookOpensWith) {
  for (const int32_t mode : {FM_CALC_MODE_AUTO, FM_CALC_MODE_MANUAL}) {
    SCOPED_TRACE(mode);
    WorkbookGuard wb;
    LoadStaleCacheBook(&wb);
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, mode), 0);
    EXPECT_EQ(HasDirty(wb.handle), 0);
    EXPECT_EQ(NumberAt(wb.handle, 1), 99.0);
    EXPECT_EQ(TextAt(wb.handle, 2), "a");
    ASSERT_EQ(fm_workbook_recalc_full(wb.handle), 0);
    EXPECT_EQ(NumberAt(wb.handle, 1), 2.0);
    EXPECT_EQ(TextAt(wb.handle, 2), "a ");
    EXPECT_EQ(HasDirty(wb.handle), 0);
  }
}

TEST(FormulonCApiCalcMode, FullCalcOnLoadBookOpensDirty) {
  WorkbookGuard wb;
  LoadStaleCacheBook(&wb, true);
  EXPECT_EQ(HasDirty(wb.handle), 1);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 1), 2.0);
  EXPECT_EQ(TextAt(wb.handle, 2), "a ");
}

TEST(FormulonCApiCalcMode, ParallelFullRecalcReportsTheCellsItComputed) {
  WorkbookGuard wb;
  LoadStaleCacheBook(&wb);
  fm_parallel_recalc_stats_info_t stats = FM_STRUCT_INIT(fm_parallel_recalc_stats_info_t);
  ASSERT_EQ(fm_workbook_recalc_full_parallel(wb.handle, 1U, &stats), 0) << fm_get_last_error_message();
  EXPECT_EQ(stats.cells_evaluated, 2U);
  EXPECT_EQ(NumberAt(wb.handle, 1), 2.0);
  EXPECT_EQ(TextAt(wb.handle, 2), "a ");
  EXPECT_EQ(fm_workbook_recalc_full_parallel(wb.handle, 4U, nullptr), 0);
}

TEST(FormulonCApiCalcMode, FullRecalcRefusalsMarkNothingDirty) {
  EXPECT_EQ(fm_workbook_recalc_full(nullptr), kNullPointer);
  WorkbookGuard wb;
  LoadStaleCacheBook(&wb);
  const fm_parallel_recalc_stats_info_t poison = {sizeof(fm_parallel_recalc_stats_info_t), 1U, 2U, 3U, 4U, 5U, 6U, 7U};
  fm_parallel_recalc_stats_info_t stats = poison;
  EXPECT_EQ(fm_workbook_recalc_full_parallel(nullptr, 1U, &stats), kNullPointer);
  EXPECT_EQ(stats.cells_evaluated, 0U);
  stats = poison;
  EXPECT_EQ(fm_workbook_recalc_full_parallel(wb.handle, 9U, &stats), kResourceLimit);
  EXPECT_EQ(stats.cells_evaluated, 0U);
  stats = poison;
  stats.struct_size = 4U;
  EXPECT_EQ(fm_workbook_recalc_full_parallel(wb.handle, 1U, &stats), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(HasDirty(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 1), 99.0);
}

TEST(FormulonCApiCalcMode, FullRecalcFromAProgressCallbackIsReentrant) {
  struct Probe {
    fm_workbook_t* wb = nullptr;
    bool called = false;
    fm_status_t serial = 0;
    fm_status_t parallel = 0;
  } probe;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=B1+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1/2"), 0);
  ASSERT_EQ(SetIterative(wb.handle, 1, 2, -1.0), 0);
  probe.wb = wb.handle;
  ASSERT_EQ(fm_workbook_set_iterative_progress(
                wb.handle,
                [](uint32_t, double, uint32_t, void* data) -> int32_t {
                  auto& p = *static_cast<Probe*>(data);
                  if (!p.called) {
                    p.called = true;
                    p.serial = fm_workbook_recalc_full(p.wb);
                    p.parallel = fm_workbook_recalc_full_parallel(p.wb, 1U, nullptr);
                  }
                  return 1;
                },
                &probe),
            0);
  EXPECT_EQ(fm_workbook_recalc(wb.handle), 0);
  ASSERT_TRUE(probe.called);
  EXPECT_EQ(probe.serial, kReentrant);
  EXPECT_EQ(probe.parallel, kReentrant);
}

namespace {

struct HostEditProbe {
  std::uint32_t calls = 0;
  std::uint32_t frees = 0;
};

fm_status_t ReturnSeventeen(fm_host_call_t* call, void* user_data) {
  auto* probe = static_cast<HostEditProbe*>(user_data);
  ++probe->calls;
  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = 17.0;
  return fm_host_call_set_result_value(call, &value);
}

void CountHostRelease(void* user_data) {
  ++static_cast<HostEditProbe*>(user_data)->frees;
}

fm_host_function_spec_t RuleFunction(HostEditProbe* probe) {
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "RULEFN";
  spec.callback = &ReturnSeventeen;
  spec.user_data = probe;
  spec.free_user_data = &CountHostRelease;
  return spec;
}

std::vector<std::uint8_t> TinyPng() {
  return {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I',  'H',  'D',  'R', 0,
          0,    0,   1,   0,   0,    0,    1,    8,    6, 0, 0, 0,  0x1F, 0x15, 0xC4, 0x89};
}

fm_value_t CellValue(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  fm_value_t value{};
  EXPECT_EQ(fm_sheet_get_value(wb, sheet, row, col, &value), FM_STATUS_OK) << fm_get_last_error_message();
  return value;
}

void PreparePivotRefresh(fm_workbook_t* wb, std::uint32_t* cache_id) {
  ASSERT_EQ(BuildScratchPivot(wb, cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t inputs = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb, "Inputs", 1U, &inputs), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(wb, inputs, 0U, 0U, "Region"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(wb, inputs, 0U, 1U, "Amount"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(wb, inputs, 1U, 0U, "North"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb, inputs, 1U, 2U, 4.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb, inputs, 1U, 1U, "=C2+1"), FM_STATUS_OK);
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb, *cache_id, 1, "A1:B2", "Inputs", nullptr), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb));
  ASSERT_TRUE(wb->workbook().set_cell_value(inputs, 1U, 2U, formulon::Value::number(16.0)).has_value());
  ASSERT_TRUE(wb->workbook().has_dirty_cells());
}

void AddSalesTable(fm_workbook_t* wb, std::size_t* out_index) {
  ASSERT_EQ(fm_sheet_set_text(wb, 0U, 7U, 4U, "Product"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(wb, 0U, 7U, 5U, "Amount"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(wb, 0U, 8U, 4U, "Widget"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb, 0U, 8U, 5U, 10.0), FM_STATUS_OK);
  const char* columns[] = {"Product", "Amount"};
  const fm_cell_rect_t rect{7U, 4U, 8U, 5U};
  ASSERT_EQ(AddTable(wb, 0U, &rect, "Sales", columns, 2U, "", 1, 0, out_index), FM_STATUS_OK)
      << fm_get_last_error_message();
}

fm_slicer_spec_t SlicerAtD5() {
  fm_slicer_spec_t spec = FM_STRUCT_INIT(fm_slicer_spec_t);
  spec.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  spec.placement.anchor.from_row = 4U;
  spec.placement.anchor.from_col = 3U;
  spec.placement.anchor.to_row = 14U;
  spec.placement.anchor.to_col = 5U;
  return spec;
}

std::vector<std::uint8_t> BrokenThemeWorkbook() {
  const std::string content_types =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
      "<Override PartName=\"/xl/workbook.xml\" ContentType=\""
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
      "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\""
      "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
      "<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\""
      "application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>";
  const std::string rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
      "Target=\"worksheets/sheet1.xml\"/>"
      "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" "
      "Target=\"theme/theme1.xml\"/></Relationships>";
  return formulon::test::BuildOoxmlPackage(content_types, formulon::test::kEmptySheetXml,
                                           formulon::test::kOneSheetWorkbookXml, rels,
                                           {{"xl/theme/theme1.xml", "<a:theme"}});
}

}  // namespace

TEST(FormulonCApiEditCalcRule, SettingAndClearingPictureCalculatesCellReaders) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 5U, 3U, "=D5"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const std::vector<std::uint8_t> png = TinyPng();
  fm_cell_picture_t picture = FM_STRUCT_INIT(fm_cell_picture_t);
  picture.bytes = png.data();
  picture.len = png.size();
  ExpectEditPasses(wb.handle, "set_cell_picture", 1U,
                   [&] { return fm_sheet_set_cell_picture(wb.handle, 0U, 4U, 3U, &picture); });
  fm_value_t dependent = CellValue(wb.handle, 0U, 5U, 3U);
  ASSERT_EQ(dependent.kind, FM_VALUE_KIND_PICTURE);
  ExpectEditPasses(wb.handle, "clear_cell_picture", 1U,
                   [&] { return fm_sheet_set_cell_picture(wb.handle, 0U, 4U, 3U, nullptr); });
  dependent = CellValue(wb.handle, 0U, 5U, 3U);
  ASSERT_EQ(dependent.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(dependent.u.number, 0.0);
}

TEST(FormulonCApiEditCalcRule, HostRegistrationAndRemovalCalculateCallers) {
  HostEditProbe probe;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 3U, "=RULEFN()"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));

  fm_host_function_spec_t spec = RuleFunction(&probe);
  const char* registered_name = nullptr;
  ExpectEditPasses(wb.handle, "add_host_function", 1U,
                   [&] { return fm_workbook_add_host_function(wb.handle, &spec, &registered_name); });
  ASSERT_STREQ(registered_name, "RULEFN");
  EXPECT_EQ(probe.calls, 1U);
  EXPECT_EQ(NumberAt(wb.handle, 0U), 2.0);

  ExpectEditPasses(wb.handle, "remove_host_function", 1U,
                   [&] { return fm_workbook_remove_host_function(wb.handle, "RULEFN"); });
  EXPECT_EQ(probe.frees, 1U);

  spec = RuleFunction(&probe);
  ExpectEditPasses(wb.handle, "add_host_function again", 1U,
                   [&] { return fm_workbook_add_host_function(wb.handle, &spec, &registered_name); });
  EXPECT_EQ(probe.calls, 2U);
  ExpectEditPasses(wb.handle, "clear_host_functions", 1U, [&] { return fm_workbook_clear_host_functions(wb.handle); });
  EXPECT_EQ(probe.frees, 2U);
}

TEST(FormulonCApiEditCalcRule, AppliedHostAddRetainsOwnershipOnCalculationFailure) {
  HostEditProbe probe;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 3U, "=RULEFN()"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_host_function_spec_t spec = RuleFunction(&probe);
  const char* registered_name = nullptr;

  wb.handle->workbook().inject_calc_failures_for_testing(1U);
  EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &registered_name), kGraphScheduleFailed);
  ASSERT_STREQ(registered_name, "RULEFN");
  EXPECT_NE(std::string(fm_get_last_error_context()).find("edit=applied"), std::string::npos);
  probe.calls = 0U;
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(probe.calls, 1U);
  ASSERT_EQ(fm_workbook_remove_host_function(wb.handle, "RULEFN"), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(probe.frees, 1U);
}

TEST(FormulonCApiEditCalcRule, PivotReportsAreCountedWhenWritten) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_project_pivot(wb.handle, 0U, pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 29U, 10U, "=ISBLANK(D1)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const fm_value_t before = CellValue(wb.handle, 0U, 29U, 10U);
  ASSERT_EQ(before.kind, FM_VALUE_KIND_BOOL);
  ASSERT_EQ(before.u.boolean, 0);

  ExpectEditPasses(wb.handle, "set_pivot_anchor", 1U,
                   [&] { return fm_sheet_set_pivot_anchor(wb.handle, 0U, pivot_index, 9U, 3U); });
  const fm_value_t after = CellValue(wb.handle, 0U, 29U, 10U);
  EXPECT_EQ(after.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(after.u.boolean, 1);
}

TEST(FormulonCApiEditCalcRule, PivotGroupingDirtiesAffectedReports) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  const double amounts[] = {20.0, 150.0, 250.0, 300.0};
  for (std::size_t i = 0U; i < 4U; ++i) {
    ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, i, 1U, amounts[i]), FM_STATUS_OK);
  }
  fm_pivot_numeric_group_t group = FM_STRUCT_INIT(fm_pivot_numeric_group_t);
  group.interval = 100.0;
  ASSERT_EQ(fm_sheet_set_pivot_field_numeric_group(wb.handle, 0U, pivot_index, 1U, &group), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0U, pivot_index, 1U, FM_PIVOT_AXIS_ROW), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_project_pivot(wb.handle, 0U, pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 29U, 10U, "=COUNTA(D1:D20)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));

  group.interval = 50.0;
  ExpectEditPasses(wb.handle, "set_pivot_field_numeric_group", 1U,
                   [&] { return fm_sheet_set_pivot_field_numeric_group(wb.handle, 0U, pivot_index, 1U, &group); });
}

TEST(FormulonCApiEditCalcRule, CacheRecordEditsDirtyDependentPivotReports) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0U, 1U, 10.0), FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_project_pivot(wb.handle, 0U, pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 29U, 10U, "=SUM(E2:E5)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));

  ExpectEditPasses(wb.handle, "set_pivot_cache_record_number", 1U,
                   [&] { return fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0U, 1U, 17.0); });
  fm_value_t record{};
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0U, 1U, &record), FM_STATUS_OK)
      << fm_get_last_error_message();
  EXPECT_EQ(record.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(record.u.number, 17.0);
}

TEST(FormulonCApiEditCalcRule, RefreshPivotCacheRunsOneEditPass) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_NO_FATAL_FAILURE(PreparePivotRefresh(wb.handle, &cache_id));
  const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
  const double cycle_value = CachedNumberAt(wb.handle, 0U, 0U);
  wb.handle->workbook().inject_calc_failures_for_testing(1U);

  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), FM_STATUS_OK) << fm_get_last_error_message();
  const formulon::EditCalcCounters after = wb.handle->workbook().edit_calc_counters();
  EXPECT_EQ(after.settles, before.settles + 1U);
  EXPECT_EQ(after.passes, before.passes + 1U);
  EXPECT_EQ(CachedNumberAt(wb.handle, 0U, 0U), cycle_value + 1.0);
  fm_value_t record{};
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0U, 1U, &record), FM_STATUS_OK);
  ASSERT_EQ(record.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(record.u.number, 17.0);
}

TEST(FormulonCApiEditCalcRule, RefreshPivotCachePersistentScheduleFailureLeavesCacheUnchanged) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_NO_FATAL_FAILURE(PreparePivotRefresh(wb.handle, &cache_id));
  const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
  wb.handle->workbook().inject_calc_failures_for_testing(2U);

  EXPECT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), kGraphScheduleFailed);
  const std::string context = fm_get_last_error_context();
  EXPECT_EQ(context.find("edit=applied"), std::string::npos) << context;
  const formulon::EditCalcCounters after = wb.handle->workbook().edit_calc_counters();
  EXPECT_EQ(after.settles, before.settles + 1U);
  EXPECT_EQ(after.passes, before.passes);
  EXPECT_TRUE(wb.handle->workbook().has_dirty_cells());
  std::size_t records = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_count(wb.handle, cache_id, &records), FM_STATUS_OK);
  EXPECT_EQ(records, 4U);
  fm_value_t record{};
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0U, 1U, &record), FM_STATUS_OK);
  ASSERT_EQ(record.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(record.u.number, 100.0);
}

TEST(FormulonCApiEditCalcRule, ContextSettingsCountOnlyWhenTheyDirty) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 3U, "=1+1"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  const fm_civil_time_t pin{2024, 5, 6, 7, 8, 9};
  ExpectEditPasses(wb.handle, "set_profile_id", 1U,
                   [&] { return fm_workbook_set_profile_id(wb.handle, "mac-365-en_US"); });
  ExpectEditPasses(wb.handle, "set_compatibility_version", 1U,
                   [&] { return fm_workbook_set_compatibility_version(wb.handle, 1); });
  ExpectEditPasses(wb.handle, "set_pinned_now", 1U, [&] { return fm_workbook_set_pinned_now(wb.handle, &pin); });
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectNoOpEdit(wb.handle, "set_profile_id to the same value",
                 [&] { return fm_workbook_set_profile_id(wb.handle, "mac-365-en_US"); });
  ExpectNoOpEdit(wb.handle, "set_compatibility_version to the same value",
                 [&] { return fm_workbook_set_compatibility_version(wb.handle, 1); });
  ExpectNoOpEdit(wb.handle, "set_pinned_now to the same time",
                 [&] { return fm_workbook_set_pinned_now(wb.handle, &pin); });
  ASSERT_EQ(fm_workbook_set_pinned_now(wb.handle, nullptr), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectNoOpEdit(wb.handle, "set_pinned_now clearing no pin",
                 [&] { return fm_workbook_set_pinned_now(wb.handle, nullptr); });
}

TEST(FormulonCApiEditCalcRule, ProfileChangeCalculatesWithoutSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-en_US"), FM_STATUS_OK) << fm_get_last_error_message();
  const formulon::EditCalcCounters after = wb.handle->workbook().edit_calc_counters();
  // The pass computes the pending cells under the new profile.
  EXPECT_EQ(after.settles, before.settles);
  EXPECT_EQ(after.passes, before.passes + 1U);
}

TEST(FormulonCApiEditCalcRule, ZeroHeightCanCountAndWidthOnlyCannot) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 7U, 4U, 10.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, 8U, 4U, 20.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_row_hidden(wb.handle, 0U, 7U, 7U, 0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 3U, "=SUBTOTAL(109,E8:E9)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_sheet_format_defaults_patch_t patch = FM_STRUCT_INIT(fm_sheet_format_defaults_patch_t);
  patch.zero_height_op = FM_PATCH_OP_SET;
  patch.zero_height = 1;
  ExpectEditPasses(wb.handle, "update_format_defaults zero_height", 1U,
                   [&] { return fm_sheet_update_format_defaults(wb.handle, 0U, &patch); });
  const fm_value_t result = CellValue(wb.handle, 0U, 4U, 3U);
  EXPECT_EQ(result.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(result.u.number, 10.0);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectNoOpEdit(wb.handle, "update_format_defaults zero_height to the same value",
                 [&] { return fm_sheet_update_format_defaults(wb.handle, 0U, &patch); });
  fm_sheet_format_defaults_patch_t width = FM_STRUCT_INIT(fm_sheet_format_defaults_patch_t);
  width.default_column_width_chars_op = FM_PATCH_OP_SET;
  width.default_column_width_chars = 12.0;
  ExpectNoOpEdit(wb.handle, "update_format_defaults width only",
                 [&] { return fm_sheet_update_format_defaults(wb.handle, 0U, &width); });
}

TEST(FormulonCApiEditCalcRule, RemovingMergeCountsOnlyWhenItUnblocksSpill) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const fm_cell_rect_t merge{5U, 6U, 5U, 7U};
  fm_cell_rect_t added{};
  ASSERT_EQ(fm_sheet_add_merge(wb.handle, 0U, &merge, &added), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 5U, 5U, "=SEQUENCE(1,2)"), FM_STATUS_OK);
  const fm_value_t blocked = CellValue(wb.handle, 0U, 5U, 5U);
  ASSERT_EQ(blocked.kind, FM_VALUE_KIND_ERROR);
  ASSERT_EQ(blocked.u.error_code, static_cast<std::int32_t>(formulon::ErrorCode::Spill));
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  ExpectEditPasses(wb.handle, "remove_merge", 1U, [&] { return fm_sheet_remove_merge(wb.handle, 0U, &merge); });
  const fm_value_t anchor = CellValue(wb.handle, 0U, 5U, 5U);
  const fm_value_t child = CellValue(wb.handle, 0U, 5U, 6U);
  EXPECT_EQ(anchor.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(anchor.u.number, 1.0);
  EXPECT_EQ(child.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(child.u.number, 2.0);
}

TEST(FormulonCApiEditCalcRule, RemovingSlicerDrawingCalculatesNameReaders) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t table_index = 0U;
  AddSalesTable(wb.handle, &table_index);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 3U, "=ISNA(Slicer_Product)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_slicer_spec_t spec = SlicerAtD5();
  std::uint32_t object_id = 0U;
  ExpectEditPasses(wb.handle, "add_slicer", 1U,
                   [&] { return fm_sheet_add_slicer(wb.handle, 0U, 0U, table_index, 0U, &spec, &object_id); });
  fm_value_t result = CellValue(wb.handle, 0U, 4U, 3U);
  ASSERT_EQ(result.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(result.u.boolean, 1);
  ExpectEditPasses(wb.handle, "remove_drawing slicer", 1U,
                   [&] { return fm_sheet_remove_drawing(wb.handle, 0U, object_id); });
  result = CellValue(wb.handle, 0U, 4U, 3U);
  ASSERT_EQ(result.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(result.u.boolean, 0);
}

TEST(FormulonCApiEditCalcRule, ThemeFontChangesCountAndIdenticalFontsDoNot) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 3U, "=CELL(\"width\",A1)"), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(StartCounter(wb.handle));
  fm_theme_fonts_t fonts = FM_STRUCT_INIT(fm_theme_fonts_t);
  fonts.major_latin = "Georgia";
  fonts.major_east_asian = "MS Mincho";
  fonts.minor_latin = "Arial";
  fonts.minor_east_asian = "Meiryo";
  ExpectEditPasses(wb.handle, "set_theme_fonts", 1U, [&] { return fm_workbook_set_theme_fonts(wb.handle, &fonts); });
  ExpectEditPasses(wb.handle, "set_theme_script_font", 1U, [&] {
    return fm_workbook_set_theme_script_font(wb.handle, FM_FONT_SCHEME_MAJOR, "Hang", "Batang");
  });
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectNoOpEdit(wb.handle, "set_theme_fonts to the same values",
                 [&] { return fm_workbook_set_theme_fonts(wb.handle, &fonts); });
  ExpectNoOpEdit(wb.handle, "set_theme_script_font to the same face",
                 [&] { return fm_workbook_set_theme_script_font(wb.handle, FM_FONT_SCHEME_MAJOR, "Hang", "Batang"); });
}

TEST(FormulonCApiEditCalcRule, EditsWithNothingToChangeNeitherSettleNorCalculate) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectNoOpEdit(wb.handle, "clear_merges without merges", [&] { return fm_sheet_clear_merges(wb.handle, 0U); });
  ExpectNoOpEdit(wb.handle, "reset_theme without a theme", [&] { return fm_workbook_reset_theme(wb.handle); });
  ExpectNoOpEdit(wb.handle, "clear_host_functions without functions",
                 [&] { return fm_workbook_clear_host_functions(wb.handle); });
}

TEST(FormulonCApiEditCalcRule, ClearingAnUngroupedFieldDoesNotSettle) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  for (const bool date : {true, false}) {
    SCOPED_TRACE(date ? "date group" : "numeric group");
    const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
    const fm_status_t status = date ? fm_sheet_set_pivot_field_date_group(wb.handle, 0U, pivot_index, 1U, nullptr)
                                    : fm_sheet_set_pivot_field_numeric_group(wb.handle, 0U, pivot_index, 1U, nullptr);
    ASSERT_EQ(status, FM_STATUS_OK) << fm_get_last_error_message();
    EXPECT_EQ(wb.handle->workbook().edit_calc_counters().settles, before.settles);
  }
}

TEST(FormulonCApiEditCalcRule, EmptyCellPictureIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  const std::uint8_t byte = 0U;
  fm_cell_picture_t picture = FM_STRUCT_INIT(fm_cell_picture_t);
  picture.bytes = &byte;
  picture.len = 0U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_IO_IMAGE_UNSUPPORTED,
                             [&] { return fm_sheet_set_cell_picture(wb.handle, 0U, 4U, 3U, &picture); });
}

TEST(FormulonCApiEditCalcRule, PivotCacheRemovalIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_NOT_FOUND,
                             [&] { return fm_workbook_remove_pivot_cache(wb.handle, cache_id + 1U); });
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_PRECONDITION_FAILED,
                             [&] { return fm_workbook_remove_pivot_cache(wb.handle, cache_id); });
}

TEST(FormulonCApiEditCalcRule, UnknownDrawingRemovalIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_NOT_FOUND,
                             [&] { return fm_sheet_remove_drawing(wb.handle, 0U, 999U); });
}

TEST(FormulonCApiEditCalcRule, MalformedPictureRelationshipsAreRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_TRUE(wb.handle->workbook().add_passthrough_part(
      formulon::PassthroughPart(std::string(formulon::io::kRichValueRelRelsPartPath), "", {'<'})));
  const std::vector<std::uint8_t> png = TinyPng();
  fm_cell_picture_t picture = FM_STRUCT_INIT(fm_cell_picture_t);
  picture.bytes = png.data();
  picture.len = png.size();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_IO_XML_PARSE,
                             [&] { return fm_sheet_set_cell_picture(wb.handle, 0U, 4U, 3U, &picture); });
}

TEST(FormulonCApiEditCalcRule, InvalidCompatibilityVersionIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INVALID_ARGUMENT,
                             [&] { return fm_workbook_set_compatibility_version(wb.handle, 99); });
}

TEST(FormulonCApiEditCalcRule, MissingMergeRangeIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  const fm_cell_rect_t missing{5U, 6U, 5U, 7U};
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_NOT_FOUND,
                             [&] { return fm_sheet_remove_merge(wb.handle, 0U, &missing); });
}

TEST(FormulonCApiEditCalcRule, MissingMergeIndexIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE,
                             [&] { return fm_sheet_remove_merge_at(wb.handle, 0U, 0U); });
}

TEST(FormulonCApiEditCalcRule, InvalidHostNameIsRefusedBeforeSettling) {
  HostEditProbe probe;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  fm_host_function_spec_t spec = RuleFunction(&probe);
  spec.name = "A1";
  const char* registered_name = nullptr;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INVALID_ARGUMENT,
                             [&] { return fm_workbook_add_host_function(wb.handle, &spec, &registered_name); });
  EXPECT_EQ(probe.frees, 0U);
}

TEST(FormulonCApiEditCalcRule, MissingHostNameIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_NOT_FOUND,
                             [&] { return fm_workbook_remove_host_function(wb.handle, "NO_SUCH_HOST"); });
}

TEST(FormulonCApiEditCalcRule, MissingPivotCacheIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_NOT_FOUND, [&] {
    return fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id + 100U, 0U, 0U, 1.0);
  });
}

TEST(FormulonCApiEditCalcRule, DuplicateCalculatedFieldIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t field_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_field(wb.handle, cache_id, "DoubleAmount", "Amount*2", &field_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  std::size_t duplicate_index = 99U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_ALREADY_EXISTS, [&] {
    return fm_workbook_add_pivot_cache_calculated_field(wb.handle, cache_id, "DoubleAmount", "Amount*3",
                                                        &duplicate_index);
  });
}

TEST(FormulonCApiEditCalcRule, InvalidCalculatedFieldIndexIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t field_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_field(wb.handle, cache_id, "DoubleAmount", "Amount*2", &field_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_workbook_set_pivot_cache_calculated_field_formula(wb.handle, cache_id, field_index + 1U, "Amount*3");
  });
}

TEST(FormulonCApiEditCalcRule, MissingCalculatedFieldIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t field_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_field(wb.handle, cache_id, "DoubleAmount", "Amount*2", &field_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_workbook_remove_pivot_cache_calculated_field(wb.handle, cache_id, field_index + 1U);
  });
}

TEST(FormulonCApiEditCalcRule, DuplicateCalculatedItemIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t item_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South", &item_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  std::size_t duplicate_index = 99U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_ALREADY_EXISTS, [&] {
    return fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South",
                                                       &duplicate_index);
  });
}

TEST(FormulonCApiEditCalcRule, InvalidCalculatedItemIndexIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t item_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South", &item_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_workbook_set_pivot_cache_calculated_item_formula(wb.handle, cache_id, item_index + 1U, "North+South");
  });
}

TEST(FormulonCApiEditCalcRule, MovingMissingCalculatedItemIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t item_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South", &item_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_workbook_move_pivot_cache_calculated_item(wb.handle, cache_id, item_index + 1U, 0U);
  });
}

TEST(FormulonCApiEditCalcRule, RemovingMissingCalculatedItemIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  std::size_t item_index = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South", &item_index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_workbook_remove_pivot_cache_calculated_item(wb.handle, cache_id, item_index + 1U);
  });
}

TEST(FormulonCApiEditCalcRule, InvalidNumericGroupIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  fm_pivot_numeric_group_t group = FM_STRUCT_INIT(fm_pivot_numeric_group_t);
  group.interval = 0.0;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INVALID_ARGUMENT, [&] {
    return fm_sheet_set_pivot_field_numeric_group(wb.handle, 0U, pivot_index, 1U, &group);
  });
}

TEST(FormulonCApiEditCalcRule, InvalidDateGroupIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  fm_pivot_date_group_t group = FM_STRUCT_INIT(fm_pivot_date_group_t);
  group.periods = 0U;
  group.calendar = FM_PIVOT_CALENDAR_GREGORIAN;
  group.interval_days = 1U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INVALID_ARGUMENT, [&] {
    return fm_sheet_set_pivot_field_date_group(wb.handle, 0U, pivot_index, 1U, &group);
  });
}

TEST(FormulonCApiEditCalcRule, MissingPivotFieldIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_sheet_set_pivot_field_numeric_group(wb.handle, 0U, pivot_index, 99U, nullptr);
  });
}

TEST(FormulonCApiEditCalcRule, ClearingMissingDateGroupFieldIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_sheet_set_pivot_field_date_group(wb.handle, 0U, pivot_index, 99U, nullptr);
  });
}

TEST(FormulonCApiEditCalcRule, DuplicatePivotNameIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::uint32_t cache_id = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  std::size_t duplicate_index = 99U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_ALREADY_EXISTS,
                             [&] { return AddPivot(wb.handle, 0U, "PT", cache_id, 10U, 10U, &duplicate_index); });
}

TEST(FormulonCApiEditCalcRule, MissingPivotIndexIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE,
                             [&] { return fm_sheet_set_pivot_anchor(wb.handle, 0U, pivot_index + 1U, 10U, 3U); });
}

TEST(FormulonCApiEditCalcRule, DisabledPivotDrillDownIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t pivot_index = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, &pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_project_pivot(wb.handle, 0U, pivot_index), FM_STATUS_OK) << fm_get_last_error_message();
  wb.handle->workbook().sheet(0U).mutable_pivot_tables()[pivot_index]->set_enable_drill(false);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  std::size_t inserted_sheet = 99U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_PRECONDITION_FAILED, [&] {
    return fm_sheet_show_pivot_details(wb.handle, 0U, pivot_index, 0U, 3U, &inserted_sheet);
  });
}

TEST(FormulonCApiEditCalcRule, MissingSlicerColumnIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::size_t table_index = 0U;
  AddSalesTable(wb.handle, &table_index);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  fm_slicer_spec_t spec = SlicerAtD5();
  std::uint32_t object_id = 99U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INDEX_OUT_OF_RANGE, [&] {
    return fm_sheet_add_slicer(wb.handle, 0U, 0U, table_index, 9U, &spec, &object_id);
  });
}

TEST(FormulonCApiEditCalcRule, InvalidThemeScriptIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_INVALID_ARGUMENT, [&] {
    return fm_workbook_set_theme_script_font(wb.handle, FM_FONT_SCHEME_MAJOR, "Lat", "Georgia");
  });
}

TEST(FormulonCApiEditCalcRule, InvalidThemePackageIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  const std::uint8_t byte = 0U;
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_IO_ZIP_CORRUPT,
                             [&] { return fm_workbook_apply_theme(wb.handle, &byte, 1U); });
}

TEST(FormulonCApiEditCalcRule, UnparseableThemeIsRefusedBeforeSettling) {
  const std::vector<std::uint8_t> bytes = BrokenThemeWorkbook();
  ASSERT_FALSE(bytes.empty());
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  fm_theme_fonts_t fonts = FM_STRUCT_INIT(fm_theme_fonts_t);
  fonts.major_latin = "Georgia";
  fonts.major_east_asian = "MS Mincho";
  fonts.minor_latin = "Arial";
  fonts.minor_east_asian = "Meiryo";
  ExpectRefusedWithoutSettle(wb.handle, FM_STATUS_IO_XML_PARSE,
                             [&] { return fm_workbook_set_theme_fonts(wb.handle, &fonts); });
}

TEST(FormulonCApiEditCalcRule, NullPivotSlotIsRefusedBeforeSettling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(BuildScratchPivot(wb.handle, nullptr, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  wb.handle->workbook().sheet(0U).mutable_pivot_tables().push_back(nullptr);
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb.handle));
  ExpectRefusedWithoutSettle(wb.handle, static_cast<fm_status_t>(formulon::FormulonErrorCode::kEvalPivotInvalid),
                             [&] { return fm_sheet_remove_pivot(wb.handle, 0U, 1U); });
}
