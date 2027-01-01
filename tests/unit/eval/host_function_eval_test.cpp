// Host-registered functions called from formula evaluation: argument shaping
// per parameter kind in every evaluation context, the caller each context
// reports, call counts, immediate reflection of registration, precedence of
// defined names, re-entry refusal from callbacks, and the failure log.

#include <gtest/gtest.h>

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "calc_settings.h"
#include "cell.h"
#include "cf/auto_filter_eval.h"
#include "cf/cf_types.h"
#include "cf/validation_eval.h"
#include "data_table.h"
#include "eval/adhoc_eval.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/recalc_engine.h"
#include "merge_range.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "util/test_log_recorder.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::uint32_t kAnchorRow = 4U;  // D5
constexpr std::uint32_t kAnchorCol = 3U;

std::string ValueText(const Value& v) {
  if (v.is_blank()) {
    return "_";
  }
  if (v.is_number()) {
    const double n = v.as_number();
    if (std::floor(n) == n && std::fabs(n) < 1e15) {
      return std::to_string(static_cast<long long>(n));
    }
    return std::to_string(n);
  }
  if (v.is_text()) {
    return "\"" + std::string(v.as_text()) + "\"";
  }
  if (v.is_boolean()) {
    return v.as_boolean() ? "TRUE" : "FALSE";
  }
  if (v.is_error()) {
    return display_name(v.as_error());
  }
  return "?";
}

std::string GridText(const Value* values, std::uint32_t rows, std::uint32_t cols) {
  std::string out = "[";
  for (std::uint32_t r = 0; r < rows; ++r) {
    if (r != 0U) {
      out += ";";
    }
    for (std::uint32_t c = 0; c < cols; ++c) {
      if (c != 0U) {
        out += ",";
      }
      out += ValueText(values[static_cast<std::size_t>(r) * cols + c]);
    }
  }
  return out + "]";
}

std::string ResultText(const Value& v) {
  return v.is_array() ? GridText(v.as_array_cells(), v.as_array_rows(), v.as_array_cols()) : ValueText(v);
}

// "-" omitted, a scalar, "[..]" an array, "R{Sheet!r1,c1:r2,c2=[..]|..}" a reference.
std::string ArgText(const HostArg& arg) {
  switch (arg.kind) {
    case HostArgKind::kOmitted:
      return "-";
    case HostArgKind::kValue:
      return ValueText(arg.values[0]);
    case HostArgKind::kArray:
      return GridText(arg.values, arg.rows, arg.cols);
    case HostArgKind::kReference: {
      std::string out = "R{";
      for (std::uint32_t i = 0; i < arg.area_count; ++i) {
        const HostArea& a = arg.areas[i];
        if (i != 0U) {
          out += "|";
        }
        out += std::string(a.sheet_name) + "!" + std::to_string(a.row_first) + "," + std::to_string(a.col_first) + ":" +
               std::to_string(a.row_last) + "," + std::to_string(a.col_last) + "=" +
               GridText(a.values, a.value_rows, a.value_cols);
      }
      return out + "}";
    }
  }
  return "?";
}

// What every invocation of a recorded function saw, and what it returns.
struct Recorder {
  std::mutex mu;
  std::vector<std::string> args;
  // One character per invocation: 'P' caller D5 on Sheet1, '-' absent, 'X' any other caller.
  std::string callers;
  std::vector<std::optional<HostCaller>> caller_values;
  Value result = Value::number(7.0);
  // When non-empty, a rows x cols array of `result` is returned instead.
  std::uint32_t result_rows = 0;
  std::uint32_t result_cols = 0;
  // Returns the first argument plus one (blank as 0).
  bool increment = false;
  bool fail = false;
  std::string message;
  std::function<void(HostCall&)> action;

  void reset() {
    const std::lock_guard<std::mutex> guard(mu);
    args.clear();
    callers.clear();
    caller_values.clear();
  }
  std::size_t calls() {
    const std::lock_guard<std::mutex> guard(mu);
    return args.size();
  }
};

HostCallOutcome Record(HostCall& call, void* data) {
  auto& rec = *static_cast<Recorder*>(data);
  std::string text;
  for (std::uint32_t i = 0; i < call.arg_count(); ++i) {
    text += (i != 0U ? " " : "") + ArgText(call.arg(i));
  }
  const std::optional<HostCaller>& caller = call.caller();
  char mark = '-';
  if (caller.has_value()) {
    mark = caller->sheet_index == 0U && caller->row == kAnchorRow && caller->col == kAnchorCol ? 'P' : 'X';
  }
  {
    const std::lock_guard<std::mutex> guard(rec.mu);
    rec.args.push_back(std::move(text));
    rec.callers.push_back(mark);
    rec.caller_values.push_back(caller);
  }
  if (rec.action) {
    rec.action(call);
  }
  if (rec.fail) {
    call.set_error_message(rec.message);
    return HostCallOutcome::kFailed;
  }
  if (rec.increment) {
    const Value& first = call.arg(0).values[0];
    const double base = first.is_number() ? first.as_number() : 0.0;
    return call.set_result_value(Value::number(base + 1.0)) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
  }
  if (rec.result_rows != 0U) {
    const std::vector<Value> cells(static_cast<std::size_t>(rec.result_rows) * rec.result_cols, rec.result);
    return call.set_result_array(rec.result_rows, rec.result_cols, cells.data()) ? HostCallOutcome::kOk
                                                                                 : HostCallOutcome::kFailed;
  }
  return call.set_result_value(rec.result) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostFunctionSpec RecordedSpec(std::string name, Recorder* rec, std::vector<std::pair<HostParamKind, bool>> params = {},
                              std::uint32_t repeating_count = 0U, bool recalc_always = false) {
  HostFunctionSpec spec;
  spec.name = std::move(name);
  for (std::size_t i = 0; i < params.size(); ++i) {
    spec.params.push_back(HostParamSpec{"p" + std::to_string(i), std::nullopt, params[i].first, params[i].second});
  }
  spec.repeating_count = repeating_count;
  spec.recalc_always = recalc_always;
  spec.callback = &Record;
  spec.user_data = rec;
  return spec;
}

void Register(Workbook& wb, HostFunctionSpec spec) {
  auto added = wb.add_host_function(std::move(spec));
  ASSERT_TRUE(static_cast<bool>(added)) << added.error().message();
}

Value CachedAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(0U).cell_at(row, col);
  return cell != nullptr ? cell->cached_value : Value::blank();
}

// A stored cell's value, or the whole spill anchored there.
std::string CellText(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  if (const SpillRegion* spill = wb.sheet(0U).spill_region_at_anchor(row, col); spill != nullptr) {
    return GridText(spill->cells.data(), spill->rows, spill->cols);
  }
  return ValueText(CachedAt(wb, row, col));
}

void SetFormula(Workbook& wb, std::uint32_t row, std::uint32_t col, const std::string& formula) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, formula))) << formula;
}

void SetNumber(Workbook& wb, std::uint32_t row, std::uint32_t col, double n) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, col, Value::number(n))));
}

enum class Context : std::uint8_t { kCell, kAdhoc, kCf, kDv, kDataTable, kAutoFilter };

const char* ContextName(Context context) {
  switch (context) {
    case Context::kCell:
      return "cell";
    case Context::kAdhoc:
      return "adhoc";
    case Context::kCf:
      return "cf";
    case Context::kDv:
      return "dv";
    case Context::kDataTable:
      return "data_table";
    case Context::kAutoFilter:
      return "auto_filter";
  }
  return "?";
}

// Evaluates `formula` (with its leading `=`) at D5 of Sheet1 in `context` and
// returns the observed value as text. A data table holds the formula in
// D5 as =IF(ISBLANK($Z$1),F,F) heading the one-cell table D6 over input Z1
// with C6 = 1; `rec` is reset, and `before_tables` run, right before the
// table is computed. An AutoFilter colour column over D4:D5 reads the
// formula as a CF rule on D5, and its value is whether the pass succeeded.
std::string Evaluate(Workbook& wb, Context context, const std::string& formula, Recorder& rec,
                     const std::function<void()>& before_tables = {}) {
  const FunctionRegistry& registry = default_registry();
  const std::string body = formula.substr(1);
  switch (context) {
    case Context::kCell: {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, kAnchorRow, kAnchorCol, formula)));
      EXPECT_TRUE(static_cast<bool>(wb.recalc(registry)));
      return CellText(wb, kAnchorRow, kAnchorCol);
    }
    case Context::kAdhoc: {
      Arena arena;
      return ResultText(
          evaluate_formula_text_array(wb, wb.sheet(0U), kAnchorRow, kAnchorCol, formula, arena, registry));
    }
    case Context::kCf: {
      Arena arena;
      return evaluate_cf_formula(wb, wb.sheet(0U), kAnchorRow, kAnchorCol, kAnchorRow, kAnchorCol, body, arena,
                                 registry)
                 ? "TRUE"
                 : "FALSE";
    }
    case Context::kDv: {
      DataValidation dv;
      dv.ranges.push_back(MergeRange{kAnchorRow, kAnchorCol, kAnchorRow, kAnchorCol});
      dv.type = 7;  // custom
      dv.allow_blank = false;
      dv.formula1 = body;
      wb.sheet(0U).mutable_validations().push_back(std::move(dv));
      auto outcome = validate_value(wb, wb.sheet(0U), kAnchorRow, kAnchorCol, Value::number(1.0));
      if (!outcome) {
        return "error " + outcome.error().message();
      }
      return outcome.value().valid ? "TRUE" : "FALSE";
    }
    case Context::kDataTable: {
      EXPECT_TRUE(static_cast<bool>(
          wb.set_cell_formula(0U, kAnchorRow, kAnchorCol, "=IF(ISBLANK($Z$1)," + body + "," + body + ")")));
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, kAnchorRow + 1U, kAnchorCol - 1U, Value::number(1.0))));
      DataTableInput column_input;
      column_input.present = true;
      column_input.row = 0U;
      column_input.col = 25U;  // Z1
      EXPECT_TRUE(static_cast<bool>(wb.add_data_table(
          0U, MergeRange{kAnchorRow + 1U, kAnchorCol, kAnchorRow + 1U, kAnchorCol}, DataTableInput{}, column_input)));
      EXPECT_TRUE(static_cast<bool>(wb.recalc(registry)));
      rec.reset();
      if (before_tables) {
        before_tables();
      }
      EXPECT_TRUE(static_cast<bool>(wb.recalc_data_tables(registry)));
      return ValueText(CachedAt(wb, kAnchorRow + 1U, kAnchorCol));
    }
    case Context::kAutoFilter: {
      cf::CFRule rule;
      rule.type = cf::RuleType::Expression;
      rule.priority = 1;
      rule.formula1 = body;
      cf::ConditionalFormat block;
      block.sqref.push_back(cf::CFCellRange{CellAddress{kAnchorRow, kAnchorCol}, CellAddress{kAnchorRow, kAnchorCol}});
      block.rules.push_back(std::move(rule));
      wb.sheet(0U).mutable_conditional_formats().push_back(std::move(block));
      AutoFilter filter;
      filter.range = MergeRange{kAnchorRow - 1U, kAnchorCol, kAnchorRow, kAnchorCol};
      FilterColumn column;
      column.kind = FilterKind::kColor;
      filter.columns.push_back(std::move(column));
      return evaluate_auto_filter(wb, wb.sheet(0U), filter) ? "TRUE" : "FALSE";
    }
  }
  return "?";
}

// A workbook with a blank Sheet2, in the calc mode `context` is evaluated under.
Workbook ContextWorkbook(Context context) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  if (context == Context::kDataTable) {
    wb.set_calc_mode(CalcMode::kAutoNoTable);
  }
  return wb;
}

// ---------------------------------------------------------------------------
// Argument shaping per parameter kind, argument shape and context: the call
// rows of tools/api/host_function_cases.json whose callback returns 7.
// ---------------------------------------------------------------------------

struct CallRow {
  const char* id;
  Context context;
  std::vector<std::pair<const char*, double>> sheet;
  std::vector<std::pair<HostParamKind, bool>> params;
  std::uint32_t repeating_count;
  bool recalc_always;
  const char* formula;
  const char* expected;
  // One canonical argument list per invocation, in call order.
  std::vector<std::string> args;
  // One caller mark per invocation (see `Recorder::callers`).
  const char* callers;
};

const std::vector<CallRow>& CallRows() {
  static const std::vector<CallRow> rows = {
      {"call_01_reference_blank_cell_dv",
       Context::kDv,
       {},
       {{HostParamKind::kReference, true}},
       1U,
       true,
       "=HOSTTEST(A1)",
       "TRUE",
       {"R{Sheet1!0,0:0,0=[_]}"},
       "-"},
      {"call_02_value_single_cell_ref_cf",
       Context::kCf,
       {{"A1", 2}},
       {{HostParamKind::kValue, false}},
       1U,
       false,
       "=HOSTTEST(A1)",
       "TRUE",
       {"2"},
       "-"},
      {"call_03_array_multi_area_ref_cf",
       Context::kCf,
       {{"A1", 2}, {"B2", 5}},
       {{HostParamKind::kArray, true}},
       0U,
       true,
       "=HOSTTEST((A1,B2))",
       "FALSE",
       {},
       ""},
      {"call_04_array_number_cell",
       Context::kCell,
       {},
       {{HostParamKind::kArray, false}},
       1U,
       true,
       "=HOSTTEST(2)",
       "7",
       {"[2]"},
       "P"},
      {"call_05_reference_array_literal_dv",
       Context::kDv,
       {},
       {{HostParamKind::kReference, false}},
       0U,
       false,
       "=HOSTTEST({2,3;4,5})",
       "FALSE",
       {},
       ""},
      {"call_06_value_error_adhoc",
       Context::kAdhoc,
       {},
       {{HostParamKind::kValue, true}},
       0U,
       false,
       "=HOSTTEST(#N/A)",
       "7",
       {"#N/A"},
       "-"},
      {"call_07_reference_error_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kReference, false}},
       1U,
       true,
       "=HOSTTEST(#N/A)",
       "#N/A",
       {},
       ""},
      {"call_08_reference_whole_column_adhoc",
       Context::kAdhoc,
       {{"A1", 2}, {"A2", 3}},
       {{HostParamKind::kReference, false}},
       1U,
       true,
       "=HOSTTEST(A:A)",
       "7",
       {"R{Sheet1!0,0:1048575,0=[2;3]}"},
       "-"},
      {"call_09_array_whole_column_data_table",
       Context::kDataTable,
       {{"A1", 2}, {"A2", 3}},
       {{HostParamKind::kArray, true}},
       0U,
       false,
       "=HOSTTEST(A:A)",
       "7",
       {"[2;3]", "[2;3]"},
       "-P"},
      {"call_10_value_range_dv",
       Context::kDv,
       {{"A1", 2}, {"B1", 3}, {"A2", 4}, {"B2", 5}},
       {{HostParamKind::kValue, true}},
       0U,
       true,
       "=HOSTTEST(A1:B2)",
       "TRUE",
       {"2", "3", "4", "5"},
       "----"},
      {"call_11_value_text_cell",
       Context::kCell,
       {},
       {{HostParamKind::kValue, false}},
       0U,
       true,
       "=HOSTTEST(\"word\")",
       "7",
       {"\"word\""},
       "P"},
      {"call_12_array_blank_cell_adhoc",
       Context::kAdhoc,
       {},
       {{HostParamKind::kArray, false}},
       0U,
       false,
       "=HOSTTEST(A1)",
       "7",
       {"[_]"},
       "-"},
      {"call_13_array_range_cell",
       Context::kCell,
       {{"A1", 2}, {"B1", 3}, {"A2", 4}, {"B2", 5}},
       {{HostParamKind::kArray, false}},
       1U,
       false,
       "=HOSTTEST(A1:B2)",
       "7",
       {"[2,3;4,5]"},
       "P"},
      {"call_14_value_omitted_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kValue, true}},
       0U,
       false,
       "=HOSTTEST()",
       "7",
       {"-", "-"},
       "-P"},
      {"call_15_reference_multi_area_ref_cell",
       Context::kCell,
       {{"A1", 2}, {"B2", 5}},
       {{HostParamKind::kReference, true}},
       1U,
       false,
       "=HOSTTEST((A1,B2))",
       "7",
       {"R{Sheet1!0,0:0,0=[2]|Sheet1!1,1:1,1=[5]}"},
       "P"},
      {"call_16_array_text_dv",
       Context::kDv,
       {},
       {{HostParamKind::kArray, false}},
       1U,
       false,
       "=HOSTTEST(\"word\")",
       "TRUE",
       {"[\"word\"]"},
       "-"},
      {"call_17_array_array_literal_cell",
       Context::kCell,
       {},
       {{HostParamKind::kArray, false}},
       1U,
       true,
       "=HOSTTEST({2,3;4,5})",
       "7",
       {"[2,3;4,5]"},
       "P"},
      {"call_18_array_single_cell_ref_dv",
       Context::kDv,
       {{"A1", 2}},
       {{HostParamKind::kArray, true}},
       0U,
       true,
       "=HOSTTEST(A1)",
       "TRUE",
       {"[2]"},
       "-"},
      {"call_19_array_number_adhoc",
       Context::kAdhoc,
       {},
       {{HostParamKind::kArray, true}},
       0U,
       false,
       "=HOSTTEST(2)",
       "7",
       {"[2]"},
       "-"},
      {"call_20_array_error_dv",
       Context::kDv,
       {},
       {{HostParamKind::kArray, false}},
       0U,
       false,
       "=HOSTTEST(#N/A)",
       "TRUE",
       {"[#N/A]"},
       "-"},
      {"call_21_array_omitted_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kArray, true}},
       1U,
       false,
       "=HOSTTEST()",
       "7",
       {"-", "-"},
       "-P"},
      {"call_22_value_array_literal_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kValue, true}},
       1U,
       true,
       "=HOSTTEST({2,3;4,5})",
       "#SPILL!",
       {"2", "3", "4", "5", "2", "3", "4", "5", "2", "3", "4", "5"},
       "PPPP----PPPP"},
      {"call_23_array_multi_area_ref_adhoc",
       Context::kAdhoc,
       {{"A1", 2}, {"B2", 5}},
       {{HostParamKind::kArray, false}},
       1U,
       false,
       "=HOSTTEST((A1,B2))",
       "#VALUE!",
       {},
       ""},
      {"call_24_reference_range_cf",
       Context::kCf,
       {{"A1", 2}, {"B1", 3}, {"A2", 4}, {"B2", 5}},
       {{HostParamKind::kReference, false}},
       0U,
       false,
       "=HOSTTEST(A1:B2)",
       "TRUE",
       {"R{Sheet1!0,0:1,1=[2,3;4,5]}"},
       "-"},
      {"call_25_reference_single_cell_ref_adhoc",
       Context::kAdhoc,
       {{"A1", 2}},
       {{HostParamKind::kReference, false}},
       1U,
       false,
       "=HOSTTEST(A1)",
       "7",
       {"R{Sheet1!0,0:0,0=[2]}"},
       "-"},
      {"call_26_value_blank_cell_cell",
       Context::kCell,
       {},
       {{HostParamKind::kValue, true}},
       0U,
       false,
       "=HOSTTEST(A1)",
       "7",
       {"_"},
       "P"},
      {"call_27_reference_omitted_dv",
       Context::kDv,
       {},
       {{HostParamKind::kReference, true}},
       1U,
       true,
       "=HOSTTEST()",
       "TRUE",
       {"-"},
       "-"},
      {"call_28_array_range_data_table",
       Context::kDataTable,
       {{"A1", 2}, {"B1", 3}, {"A2", 4}, {"B2", 5}},
       {{HostParamKind::kArray, false}},
       0U,
       true,
       "=HOSTTEST(A1:B2)",
       "7",
       {"[2,3;4,5]", "[2,3;4,5]", "[2,3;4,5]"},
       "P-P"},
      {"call_29_array_array_literal_cf",
       Context::kCf,
       {},
       {{HostParamKind::kArray, true}},
       1U,
       false,
       "=HOSTTEST({2,3;4,5})",
       "TRUE",
       {"[2,3;4,5]"},
       "-"},
      {"call_30_array_blank_cell_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kArray, false}},
       1U,
       false,
       "=HOSTTEST(A1)",
       "7",
       {"[_]", "[_]"},
       "-P"},
      {"call_31_reference_number_dv",
       Context::kDv,
       {},
       {{HostParamKind::kReference, true}},
       1U,
       false,
       "=HOSTTEST(2)",
       "FALSE",
       {},
       ""},
      {"call_32_reference_text_adhoc",
       Context::kAdhoc,
       {},
       {{HostParamKind::kReference, false}},
       0U,
       true,
       "=HOSTTEST(\"word\")",
       "#VALUE!",
       {},
       ""},
      {"call_33_reference_multi_area_ref_data_table",
       Context::kDataTable,
       {{"A1", 2}, {"B2", 5}},
       {{HostParamKind::kReference, false}},
       1U,
       true,
       "=HOSTTEST((A1,B2))",
       "7",
       {"R{Sheet1!0,0:0,0=[2]|Sheet1!1,1:1,1=[5]}", "R{Sheet1!0,0:0,0=[2]|Sheet1!1,1:1,1=[5]}",
        "R{Sheet1!0,0:0,0=[2]|Sheet1!1,1:1,1=[5]}"},
       "P-P"},
      {"call_34_reference_text_cf",
       Context::kCf,
       {},
       {{HostParamKind::kReference, true}},
       1U,
       true,
       "=HOSTTEST(\"word\")",
       "FALSE",
       {},
       ""},
      {"call_35_value_number_cf",
       Context::kCf,
       {},
       {{HostParamKind::kValue, false}},
       0U,
       false,
       "=HOSTTEST(2)",
       "TRUE",
       {"2"},
       "-"},
      {"call_36_reference_multi_area_ref_dv",
       Context::kDv,
       {{"A1", 2}, {"B2", 5}},
       {{HostParamKind::kReference, true}},
       0U,
       false,
       "=HOSTTEST((A1,B2))",
       "TRUE",
       {"R{Sheet1!0,0:0,0=[2]|Sheet1!1,1:1,1=[5]}"},
       "-"},
      {"call_37_value_multi_area_ref_data_table",
       Context::kDataTable,
       {{"A1", 2}, {"B2", 5}},
       {{HostParamKind::kValue, true}},
       0U,
       true,
       "=HOSTTEST((A1,B2))",
       "#VALUE!",
       {},
       ""},
      {"call_38_value_whole_column_cell",
       Context::kCell,
       {{"A1", 2}, {"A2", 3}},
       {{HostParamKind::kValue, true}},
       1U,
       true,
       "=HOSTTEST(A:A)",
       "[7;7]",
       {"2", "3"},
       "PP"},
      {"call_39_reference_range_adhoc",
       Context::kAdhoc,
       {{"A1", 2}, {"B1", 3}, {"A2", 4}, {"B2", 5}},
       {{HostParamKind::kReference, true}},
       0U,
       false,
       "=HOSTTEST(A1:B2)",
       "7",
       {"R{Sheet1!0,0:1,1=[2,3;4,5]}"},
       "-"},
      {"call_40_reference_single_cell_ref_cell",
       Context::kCell,
       {{"A1", 2}},
       {{HostParamKind::kReference, true}},
       0U,
       false,
       "=HOSTTEST(A1)",
       "7",
       {"R{Sheet1!0,0:0,0=[2]}"},
       "P"},
      {"call_41_reference_array_literal_adhoc",
       Context::kAdhoc,
       {},
       {{HostParamKind::kReference, false}},
       0U,
       false,
       "=HOSTTEST({2,3;4,5})",
       "#VALUE!",
       {},
       ""},
      {"call_42_reference_whole_column_dv",
       Context::kDv,
       {{"A1", 2}, {"A2", 3}},
       {{HostParamKind::kReference, false}},
       0U,
       true,
       "=HOSTTEST(A:A)",
       "TRUE",
       {"R{Sheet1!0,0:1048575,0=[2;3]}"},
       "-"},
      {"call_43_reference_blank_cell_cf",
       Context::kCf,
       {},
       {{HostParamKind::kReference, false}},
       1U,
       true,
       "=HOSTTEST(A1)",
       "TRUE",
       {"R{Sheet1!0,0:0,0=[_]}"},
       "-"},
      {"call_44_value_single_cell_ref_data_table",
       Context::kDataTable,
       {{"A1", 2}},
       {{HostParamKind::kValue, false}},
       0U,
       false,
       "=HOSTTEST(A1)",
       "7",
       {"2", "2"},
       "-P"},
      {"call_45_reference_error_cell",
       Context::kCell,
       {},
       {{HostParamKind::kReference, false}},
       0U,
       false,
       "=HOSTTEST(#N/A)",
       "#N/A",
       {},
       ""},
      {"call_46_value_omitted_cf",
       Context::kCf,
       {},
       {{HostParamKind::kValue, true}},
       0U,
       true,
       "=HOSTTEST()",
       "TRUE",
       {"-"},
       "-"},
      {"call_47_value_text_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kValue, true}},
       1U,
       true,
       "=HOSTTEST(\"word\")",
       "7",
       {"\"word\"", "\"word\"", "\"word\""},
       "P-P"},
      {"call_48_array_number_data_table",
       Context::kDataTable,
       {},
       {{HostParamKind::kArray, true}},
       0U,
       true,
       "=HOSTTEST(2)",
       "7",
       {"[2]", "[2]", "[2]"},
       "P-P"},
      {"call_49_reference_whole_column_cf",
       Context::kCf,
       {{"A1", 2}, {"A2", 3}},
       {{HostParamKind::kReference, false}},
       0U,
       true,
       "=HOSTTEST(A:A)",
       "TRUE",
       {"R{Sheet1!0,0:1048575,0=[2;3]}"},
       "-"},
      {"call_50_reference_omitted_cell",
       Context::kCell,
       {},
       {{HostParamKind::kReference, true}},
       0U,
       true,
       "=HOSTTEST()",
       "7",
       {"-"},
       "P"},
      {"call_51_value_error_cf",
       Context::kCf,
       {},
       {{HostParamKind::kValue, true}},
       0U,
       false,
       "=HOSTTEST(#N/A)",
       "TRUE",
       {"#N/A"},
       "-"},
      {"call_52_array_omitted_adhoc",
       Context::kAdhoc,
       {},
       {{HostParamKind::kArray, true}},
       1U,
       false,
       "=HOSTTEST()",
       "7",
       {"-"},
       "-"},
  };
  return rows;
}

// "A1" .. "B2" on Sheet1.
std::pair<std::uint32_t, std::uint32_t> CellAt(std::string_view a1) {
  return {static_cast<std::uint32_t>(a1[1] - '1'), static_cast<std::uint32_t>(a1[0] - 'A')};
}

TEST(HostFunctionEval, CallRowsShapeArgumentsPerContext) {
  for (const CallRow& row : CallRows()) {
    SCOPED_TRACE(std::string(row.id) + " (" + ContextName(row.context) + ")");
    Recorder rec;
    Workbook wb = ContextWorkbook(row.context);
    for (const auto& [a1, n] : row.sheet) {
      const auto [r, c] = CellAt(a1);
      SetNumber(wb, r, c, n);
    }
    Register(wb, RecordedSpec("HOSTTEST", &rec, row.params, row.repeating_count, row.recalc_always));
    EXPECT_EQ(Evaluate(wb, row.context, row.formula, rec), row.expected);
    EXPECT_EQ(rec.args, row.args);
    EXPECT_EQ(rec.callers, row.callers);
  }
}

TEST(HostFunctionEval, ExternalBookCalleeShapesArgumentsAsTheUnqualifiedCall) {
  for (const CallRow& row : CallRows()) {
    SCOPED_TRACE(std::string(row.id) + " (" + ContextName(row.context) + ")");
    Recorder rec;
    Workbook wb = ContextWorkbook(row.context);
    for (const auto& [a1, n] : row.sheet) {
      const auto [r, c] = CellAt(a1);
      SetNumber(wb, r, c, n);
    }
    Register(wb, RecordedSpec("HOSTTEST", &rec, row.params, row.repeating_count, row.recalc_always));
    std::string formula(row.formula);
    std::size_t pos = 0U;
    while ((pos = formula.find("HOSTTEST(", pos)) != std::string::npos) {
      formula.replace(pos, std::string_view("HOSTTEST(").size(), "Src.xlsx!HOSTTEST(");
      pos += std::string_view("Src.xlsx!HOSTTEST(").size();
    }
    EXPECT_EQ(Evaluate(wb, row.context, formula, rec), row.expected);
    EXPECT_EQ(rec.args, row.args);
    EXPECT_EQ(rec.callers, row.callers);
  }

  Recorder ordinary_rec;
  Recorder external_rec;
  Workbook ordinary = ContextWorkbook(Context::kAutoFilter);
  Workbook external = ContextWorkbook(Context::kAutoFilter);
  SetNumber(ordinary, 0U, 0U, 2.0);
  SetNumber(external, 0U, 0U, 2.0);
  Register(ordinary, RecordedSpec("HOSTTEST", &ordinary_rec, {{HostParamKind::kValue, false}}));
  Register(external, RecordedSpec("HOSTTEST", &external_rec, {{HostParamKind::kValue, false}}));
  const std::string ordinary_result = Evaluate(ordinary, Context::kAutoFilter, "=HOSTTEST(A1)", ordinary_rec);
  const std::string external_result = Evaluate(external, Context::kAutoFilter, "=Src.xlsx!HOSTTEST(A1)", external_rec);
  EXPECT_EQ(ordinary_result, "TRUE");
  EXPECT_EQ(external_result, ordinary_result);
  EXPECT_EQ(external_rec.args, ordinary_rec.args);
  EXPECT_EQ(external_rec.callers, ordinary_rec.callers);
  EXPECT_EQ(external_rec.calls(), 1U);
  EXPECT_EQ(ordinary_rec.calls(), 1U);
}

// ---------------------------------------------------------------------------
// Call counts.
// ---------------------------------------------------------------------------

TEST(HostFunctionEval, RecalcCallsOnlyForChangedInputs) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  SetNumber(wb, 0U, 0U, 1.0);
  SetFormula(wb, 0U, 1U, "=HOSTTEST(A1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 1U);
  SetNumber(wb, 0U, 0U, 2.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 2U);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 2U);
}

TEST(HostFunctionEval, ExternalBookCalleeValueAndUnregisteredName) {
  Recorder rec;
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 1U, "=Src.xlsx!HOSTTEST(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");

  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  SetFormula(wb, 0U, 1U, "=Src.xlsx!hosttest(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  EXPECT_EQ(rec.calls(), 2U);
}

TEST(HostFunctionEval, ExternalBookCalleeRecalcCallsOnlyForChangedInputs) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  SetNumber(wb, 0U, 0U, 1.0);
  SetFormula(wb, 0U, 1U, "=Src.xlsx!HOSTTEST(A1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 1U);
  SetNumber(wb, 0U, 0U, 2.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 2U);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 2U);
}

TEST(HostFunctionEval, RecalcAlwaysCallsOnEveryRecalc) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {}, 0U, /*recalc_always=*/true));
  SetFormula(wb, 0U, 1U, "=HOSTTEST()");
  for (std::size_t pass = 1U; pass <= 3U; ++pass) {
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    EXPECT_EQ(rec.calls(), pass);
  }
}

TEST(HostFunctionEval, ExternalBookCalleeRecalcAlwaysCallsOnEveryRecalc) {
  for (const char* formula : {"=Src.xlsx!HOSTTEST()", "=LET(f,LAMBDA(x,Src.xlsx!HOSTTEST()),f(1))"}) {
    SCOPED_TRACE(formula);
    Recorder rec;
    Workbook wb = Workbook::create();
    Register(wb, RecordedSpec("HOSTTEST", &rec, {}, 0U, /*recalc_always=*/true));
    SetFormula(wb, 0U, 1U, formula);
    for (std::size_t pass = 1U; pass <= 3U; ++pass) {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
      EXPECT_EQ(rec.calls(), pass);
    }
  }
}

TEST(HostFunctionEval, ValueArgumentArrayCallsPerElement) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  SetFormula(wb, 0U, 1U, "=HOSTTEST({1,2,3})");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 3U);
  EXPECT_EQ(CellText(wb, 0U, 1U), "[7,7,7]");
}

TEST(HostFunctionEval, IterativeCalculationCallsOncePerIteration) {
  Recorder rec;
  rec.increment = true;
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 5U;
  wb.set_iterative_options(options);
  SetFormula(wb, 0U, 0U, "=HOSTTEST(A1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 5U);
  EXPECT_EQ(CellText(wb, 0U, 0U), "5");
}

TEST(HostFunctionEval, WholeColumnValueArgumentCallsPerPopulatedRow) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  for (std::uint32_t r = 0; r < 3U; ++r) {
    SetNumber(wb, r, 0U, 1.0 + r);
  }
  SetFormula(wb, 0U, 1U, "=HOSTTEST(A:A)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(rec.calls(), 3U);
  EXPECT_EQ(CellText(wb, 0U, 1U), "[7;7;7]");
}

// ---------------------------------------------------------------------------
// Registration is reflected in the next read without an explicit recalc.
// ---------------------------------------------------------------------------

TEST(HostFunctionEval, AutoModeReadReflectsRegistration) {
  Recorder rec;
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 1U, "=HOSTTEST()");
  SetFormula(wb, 1U, 1U, "=B1+1");
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");

  Register(wb, RecordedSpec("HOSTTEST", &rec));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  EXPECT_EQ(CellText(wb, 1U, 1U), "8");

  ASSERT_TRUE(static_cast<bool>(wb.remove_host_function("HOSTTEST")));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
  EXPECT_EQ(CellText(wb, 1U, 1U), "#NAME?");

  Register(wb, RecordedSpec("HOSTTEST", &rec));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  ASSERT_TRUE(static_cast<bool>(wb.clear_host_functions()));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
  EXPECT_EQ(rec.calls(), 2U);
}

TEST(HostFunctionEval, ExternalBookCalleeReadReflectsRegistration) {
  Recorder rec;
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 1U, "=Src.xlsx!HOSTTEST()");
  SetFormula(wb, 1U, 1U, "=B1+1");
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");

  Register(wb, RecordedSpec("HOSTTEST", &rec));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  EXPECT_EQ(CellText(wb, 1U, 1U), "8");

  ASSERT_TRUE(static_cast<bool>(wb.remove_host_function("HOSTTEST")));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
  EXPECT_EQ(CellText(wb, 1U, 1U), "#NAME?");

  Register(wb, RecordedSpec("HOSTTEST", &rec));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  ASSERT_TRUE(static_cast<bool>(wb.clear_host_functions()));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
  EXPECT_EQ(rec.calls(), 2U);
}

TEST(HostFunctionEval, ExternalBookCalleeNestedAndMixed) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));

  SetFormula(wb, 0U, 1U, "=Src.xlsx!HOSTTEST(Src.xlsx!HOSTTEST(1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  EXPECT_EQ(rec.args, (std::vector<std::string>{"1", "7"}));
  EXPECT_EQ(rec.calls(), 2U);

  rec.reset();
  SetFormula(wb, 1U, 1U, "=SUM(Src.xlsx!HOSTTEST(1),2)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 1U, 1U), "9");
  EXPECT_EQ(rec.calls(), 1U);

  rec.reset();
  SetFormula(wb, 2U, 1U, "=ISREF(Src.xlsx!HOSTTEST(1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 2U, 1U), "FALSE");
  EXPECT_EQ(rec.calls(), 0U);
  rec.reset();
  SetFormula(wb, 3U, 1U, "=ISREF(HOSTTEST(1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 3U, 1U), "FALSE");
  EXPECT_EQ(rec.calls(), 0U);

  rec.reset();
  SetFormula(wb, 4U, 1U, "=N(Src.xlsx!HOSTTEST(1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 4U, 1U), "7");
  EXPECT_EQ(rec.calls(), 1U);
  rec.reset();
  SetFormula(wb, 5U, 1U, "=N(HOSTTEST(1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 5U, 1U), "7");
  EXPECT_EQ(rec.calls(), 1U);

  // As a range endpoint the call is evaluated once, since its own error would answer first; a value is #VALUE!.
  rec.reset();
  SetFormula(wb, 6U, 1U, "=A1:Src.xlsx!HOSTTEST(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 6U, 1U), "#VALUE!");
  EXPECT_EQ(rec.calls(), 1U);
  rec.reset();
  SetFormula(wb, 7U, 1U, "=A1:HOSTTEST(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 7U, 1U), "#VALUE!");
  EXPECT_EQ(rec.calls(), 1U);
  // CELL asks only whether the chain names a range and leaves the call unevaluated.
  rec.reset();
  SetFormula(wb, 8U, 1U, "=CELL(\"address\",A1:HOSTTEST(1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 8U, 1U), "#VALUE!");
  EXPECT_EQ(rec.calls(), 0U);
  // So does ISREF over a chain with a name operand.
  rec.reset();
  SetFormula(wb, 9U, 1U, "=LET(r,A1,ISREF(r:HOSTTEST(1)))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 9U, 1U), "FALSE");
  EXPECT_EQ(rec.calls(), 0U);
}

TEST(HostFunctionEval, SelfBookQualifiedCalleeIsUnchanged) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  SetFormula(wb, 0U, 1U, "=[0]!HOSTTEST(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
  EXPECT_EQ(rec.calls(), 0U);
}

TEST(HostFunctionEval, AutoModeReadReflectsRegistrationThroughNames) {
  for (const char* formula : {"=HostName", "=LET(f,HostFn,f(1))", "=LET(f,LAMBDA(x,HOSTTEST()),f(1))"}) {
    SCOPED_TRACE(formula);
    Recorder rec;
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HostName", "=HOSTTEST()")));
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HostFn", "=LAMBDA(x,HOSTTEST())")));
    SetFormula(wb, 0U, 1U, formula);
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");

    Register(wb, RecordedSpec("HOSTTEST", &rec));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(CellText(wb, 0U, 1U), "7");

    ASSERT_TRUE(static_cast<bool>(wb.remove_host_function("HOSTTEST")));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
    EXPECT_EQ(rec.calls(), 1U);
  }
}

TEST(HostFunctionEval, RecalcAlwaysThroughNamesAndLambdaValuesIsVolatile) {
  for (const char* formula : {"=HostName", "=LET(f,HostFn,f(1))", "=LET(f,LAMBDA(x,HOSTTEST()),f(1))"}) {
    SCOPED_TRACE(formula);
    Recorder rec;
    Workbook wb = Workbook::create();
    Register(wb, RecordedSpec("HOSTTEST", &rec, {}, 0U, /*recalc_always=*/true));
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HostName", "=HOSTTEST()")));
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HostFn", "=LAMBDA(x,HOSTTEST())")));
    SetFormula(wb, 0U, 1U, formula);
    for (std::size_t pass = 1U; pass <= 3U; ++pass) {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
      EXPECT_EQ(rec.calls(), pass);
    }
  }
}

TEST(HostFunctionEval, StoragePrefixedCallResolvesToTheHostFunction) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec));
  SetFormula(wb, 0U, 1U, "=_xludf.HOSTTEST()");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
}

// ---------------------------------------------------------------------------
// Call names resolve under the defined-name key, for host functions and named
// LAMBDAs alike (Mac Excel 16.115 ja-JP, unknown calls and named LAMBDAs).
// ---------------------------------------------------------------------------

struct NameFoldClass {
  const char* registered;
  std::vector<std::pair<const char*, bool>> calls;  // spelling, resolves
};

const std::vector<NameFoldClass>& NameFoldClasses() {
  static const std::vector<NameFoldClass> kClasses = {
      {"AsciiFn", {{"AsciiFn", true}, {"ASCIIFN", true}, {"asciifn", true}}},
      // Привет / привет / ПРИВЕТ
      {"\xD0\x9F\xD1\x80\xD0\xB8\xD0\xB2\xD0\xB5\xD1\x82",
       {{"\xD0\xBF\xD1\x80\xD0\xB8\xD0\xB2\xD0\xB5\xD1\x82", true},
        {"\xD0\x9F\xD0\xA0\xD0\x98\xD0\x92\xD0\x95\xD0\xA2", true}}},
      // 売上
      {"\xE5\xA3\xB2\xE4\xB8\x8A", {{"\xE5\xA3\xB2\xE4\xB8\x8A", true}}},
      // ＭＹＦＮ / MYFN / myfn / ｍｙｆｎ
      {"\xEF\xBC\xAD\xEF\xBC\xB9\xEF\xBC\xA6\xEF\xBC\xAE",
       {{"MYFN", true}, {"myfn", true}, {"\xEF\xBD\x8D\xEF\xBD\x99\xEF\xBD\x86\xEF\xBD\x8E", true}}},
      // ウリアゲ / うりあげ / ｳﾘｱｹﾞ
      {"\xE3\x82\xA6\xE3\x83\xAA\xE3\x82\xA2\xE3\x82\xB2",
       {{"\xE3\x81\x86\xE3\x82\x8A\xE3\x81\x82\xE3\x81\x92", true},
        {"\xEF\xBD\xB3\xEF\xBE\x98\xEF\xBD\xB1\xEF\xBD\xB9\xEF\xBE\x9E", true}}},
      // ｶﾅﾒｲ / カナメイ / かなめい
      {"\xEF\xBD\xB6\xEF\xBE\x85\xEF\xBE\x92\xEF\xBD\xB2",
       {{"\xE3\x82\xAB\xE3\x83\x8A\xE3\x83\xA1\xE3\x82\xA4", true},
        {"\xE3\x81\x8B\xE3\x81\xAA\xE3\x82\x81\xE3\x81\x84", true}}},
      // Ñandú (NFC) / ñandú / ÑANDÚ / Ñandú (NFD) / Nandu
      {"\xC3\x91"
       "and\xC3\xBA",
       {{"\xC3\xB1"
         "and\xC3\xBA",
         true},
        {"\xC3\x91"
         "AND\xC3\x9A",
         true},
        {"N\xCC\x83"
         "andu\xCC\x81",
         true},
        {"Nandu", false}}},
      // Straße / straße / STRASSE / strasse / STRAẞE
      {"Stra\xC3\x9F"
       "e",
       {{"stra\xC3\x9F"
         "e",
         true},
        {"STRASSE", true},
        {"strasse", true},
        {"STRA\xE1\xBA\x9E"
         "E",
         true}}},
      // İstanbul / İSTANBUL / istanbul / ISTANBUL / ıstanbul
      {"\xC4\xB0stanbul",
       {{"\xC4\xB0STANBUL", true}, {"istanbul", false}, {"ISTANBUL", false}, {"\xC4\xB1stanbul", false}}},
  };
  return kClasses;
}

// Writes `=<call>(1)` per call spelling of `fold` into column B and returns
// what each evaluates to: "2" when it reached the registration, else the error.
std::vector<std::string> EvaluateFoldCalls(Workbook& wb, const NameFoldClass& fold) {
  for (std::size_t i = 0; i < fold.calls.size(); ++i) {
    SetFormula(wb, static_cast<std::uint32_t>(i), 1U, std::string("=") + fold.calls[i].first + "(1)");
  }
  EXPECT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  std::vector<std::string> out;
  for (std::size_t i = 0; i < fold.calls.size(); ++i) {
    out.push_back(CellText(wb, static_cast<std::uint32_t>(i), 1U));
  }
  return out;
}

std::vector<std::string> ExpectedFoldResults(const NameFoldClass& fold) {
  std::vector<std::string> out;
  for (const auto& call : fold.calls) {
    out.emplace_back(call.second ? "2" : "#NAME?");
  }
  return out;
}

TEST(HostFunctionEval, CallNamesResolveUnderTheDefinedNameKey) {
  for (const NameFoldClass& fold : NameFoldClasses()) {
    SCOPED_TRACE(fold.registered);
    Recorder rec;
    rec.increment = true;
    Workbook wb = Workbook::create();
    Register(wb, RecordedSpec(fold.registered, &rec, {{HostParamKind::kValue, false}}));
    EXPECT_EQ(EvaluateFoldCalls(wb, fold), ExpectedFoldResults(fold));
    for (const auto& call : fold.calls) {
      const HostFunctionEntry* entry = wb.find_host_function(call.first);
      EXPECT_EQ(entry != nullptr, call.second) << call.first;
      if (entry != nullptr) {
        EXPECT_EQ(entry->spec.name, fold.registered) << call.first;
      }
    }
  }
}

TEST(HostFunctionEval, NamedLambdaCallsResolveUnderTheSameKey) {
  for (const NameFoldClass& fold : NameFoldClasses()) {
    SCOPED_TRACE(fold.registered);
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name(fold.registered, "=LAMBDA(x,x+1)")));
    EXPECT_EQ(EvaluateFoldCalls(wb, fold), ExpectedFoldResults(fold));
  }
}

TEST(HostFunctionEval, AsciiCallFindsAnExpandingRegistration) {
  Recorder rec;
  rec.increment = true;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("Stra\xC3\x9F"
                            "e",
                            &rec, {{HostParamKind::kValue, false}}));
  const auto twin = wb.add_host_function(RecordedSpec("STRASSE", &rec));
  ASSERT_FALSE(static_cast<bool>(twin));
  EXPECT_EQ(twin.error().code, FormulonErrorCode::kAlreadyExists);
  SetFormula(wb, 0U, 1U, "=strasse(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "2");
  ASSERT_TRUE(static_cast<bool>(wb.remove_host_function("STRASSE")));
  EXPECT_EQ(wb.host_function_count(), 0U);
}

// ---------------------------------------------------------------------------
// A defined name of the same spelling wins where it is visible.
// ---------------------------------------------------------------------------

TEST(HostFunctionEval, VisibleDefinedNameWinsOverHostFunction) {
  Recorder rec;
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("HOSTTEST", "=LAMBDA(x,x*100)", 1)));
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  ASSERT_NE(wb.find_host_function("HOSTTEST"), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 0U, 0U, "=HOSTTEST(2)")));
  SetFormula(wb, 0U, 0U, "=HOSTTEST(2)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Cell* local = wb.sheet(1U).cell_at(0U, 0U);
  ASSERT_NE(local, nullptr);
  EXPECT_EQ(ValueText(local->cached_value), "200");
  EXPECT_EQ(CellText(wb, 0U, 0U), "7");
  EXPECT_EQ(rec.calls(), 1U);

  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HOSTTEST", "=LAMBDA(x,x*10)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 0U), "20");
  EXPECT_EQ(ValueText(wb.sheet(1U).cell_at(0U, 0U)->cached_value), "200");
  EXPECT_EQ(rec.calls(), 1U);
}

// An external-book callee reaches the host function past a local defined name of the same spelling.
TEST(HostFunctionEval, ExternalBookCalleeIgnoresALocalNameOfTheSameSpelling) {
  Recorder rec;
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HOSTTEST", "=LAMBDA(x,x*10)")));
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  SetFormula(wb, 0U, 0U, "=HOSTTEST(1)");
  SetFormula(wb, 0U, 1U, "=Src.xlsx!HOSTTEST(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 0U), "10");
  EXPECT_EQ(CellText(wb, 0U, 1U), "7");
  EXPECT_EQ(rec.calls(), 1U);
}

TEST(HostFunctionEval, ImplicitIntersectionCallsHostOnce) {
  for (const char* formula : {"=@HOSTTEST(1)", "=@Src.xlsx!HOSTTEST(1)"}) {
    SCOPED_TRACE(formula);
    Recorder rec;
    Workbook wb = Workbook::create();
    Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
    SetFormula(wb, 0U, 1U, formula);
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    EXPECT_EQ(CellText(wb, 0U, 1U), "7");
    EXPECT_EQ(rec.calls(), 1U);
  }
}

TEST(HostFunctionEval, SingleCallsHostOnce) {
  Recorder rec;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  // Direct evaluation keeps SINGLE as a call rather than respelling it as @.
  EXPECT_EQ(Evaluate(wb, Context::kAdhoc, "=_xlfn.SINGLE(HOSTTEST(1))", rec), "7");
  EXPECT_EQ(rec.calls(), 1U);
}

TEST(HostFunctionEval, ImplicitIntersectionKeepsDefinedNamePrecedence) {
  Recorder rec;
  Workbook wb = Workbook::create();
  SetNumber(wb, 0U, 0U, 10.0);
  SetNumber(wb, 1U, 0U, 20.0);
  SetNumber(wb, 2U, 0U, 30.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("HOSTTEST", "=LAMBDA(x,x)")));
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  SetFormula(wb, 1U, 1U, "=@HOSTTEST(A1:A3)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 1U, 1U), "20");
  EXPECT_EQ(rec.calls(), 0U);
}

TEST(HostFunctionEval, ImplicitIntersectionKeepsUnknownCallNameError) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 1U, "=@NOSUCH(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#NAME?");
}

// ---------------------------------------------------------------------------
// Re-entry from a callback: recalc, ensure_calculated and registration are
// refused, never deadlocking.
// ---------------------------------------------------------------------------

enum class Reentry : std::uint8_t { kRecalc, kEnsureCalculated, kRecalcDataTables, kAdd, kRemove, kClear };

const char* ReentryName(Reentry op) {
  switch (op) {
    case Reentry::kRecalc:
      return "recalc";
    case Reentry::kEnsureCalculated:
      return "ensure_calculated";
    case Reentry::kRecalcDataTables:
      return "recalc_data_tables";
    case Reentry::kAdd:
      return "add";
    case Reentry::kRemove:
      return "remove";
    case Reentry::kClear:
      return "clear";
  }
  return "?";
}

// The status code of `op` run against `wb`; 0 for success.
int RunReentry(Workbook& wb, Reentry op, Recorder* other) {
  const auto code = [](const auto& result) { return result ? 0 : static_cast<int>(result.error().code); };
  switch (op) {
    case Reentry::kRecalc:
      return code(wb.recalc(default_registry()));
    case Reentry::kEnsureCalculated:
      return code(wb.ensure_calculated(default_registry()));
    case Reentry::kRecalcDataTables:
      return code(wb.recalc_data_tables(default_registry()));
    case Reentry::kAdd:
      return code(wb.add_host_function(RecordedSpec("NEWFN", other)));
    case Reentry::kRemove:
      return code(wb.remove_host_function("OTHERFN"));
    case Reentry::kClear:
      return code(wb.clear_host_functions());
  }
  return -1;
}

TEST(HostFunctionEval, CallbackReentryIsRefusedInEveryContext) {
  constexpr int kReentrant = static_cast<int>(FormulonErrorCode::kGraphRecalcReentrant);
  for (const Context context : {Context::kCell, Context::kAdhoc, Context::kCf, Context::kDataTable}) {
    for (const bool manual : {false, true}) {
      for (const Reentry op : {Reentry::kRecalc, Reentry::kEnsureCalculated, Reentry::kRecalcDataTables, Reentry::kAdd,
                               Reentry::kRemove, Reentry::kClear}) {
        SCOPED_TRACE(std::string(ContextName(context)) + (manual ? " manual " : " auto ") + ReentryName(op));
        Recorder rec;
        Recorder other;
        std::vector<int> codes;
        Workbook wb = ContextWorkbook(context);
        if (manual) {
          wb.set_calc_mode(CalcMode::kManual);
        }
        Register(wb, RecordedSpec("HOSTTEST", &rec));
        Register(wb, RecordedSpec("OTHERFN", &other));
        rec.action = [&](HostCall&) { codes.push_back(RunReentry(wb, op, &other)); };
        Evaluate(wb, context, "=HOSTTEST()", rec);
        ASSERT_FALSE(codes.empty());
        const int want = op == Reentry::kEnsureCalculated && manual ? 0 : kReentrant;
        for (const int got : codes) {
          EXPECT_EQ(got, want);
        }
        EXPECT_EQ(wb.host_function_count(), 2U);
        EXPECT_EQ(other.calls(), 0U);
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Data table over an array result.
// ---------------------------------------------------------------------------

TEST(HostFunctionEval, DataTableArrayResultMatchesAnArrayFormula) {
  Recorder rec;
  rec.result_rows = 2U;
  rec.result_cols = 2U;
  Workbook host = ContextWorkbook(Context::kDataTable);
  Register(host, RecordedSpec("HOSTTEST", &rec));
  const std::string with_host = Evaluate(host, Context::kDataTable, "=HOSTTEST()", rec);

  Recorder unused;
  Workbook plain = ContextWorkbook(Context::kDataTable);
  const std::string with_literal = Evaluate(plain, Context::kDataTable, "={7,7;7,7}", unused);
  EXPECT_EQ(with_literal, "#SPILL!");
  EXPECT_EQ(with_host, with_literal);
  EXPECT_EQ(CellText(host, kAnchorRow, kAnchorCol), CellText(plain, kAnchorRow, kAnchorCol));
}

HostCallOutcome SevenThenBlank(HostCall& call, void* /*data*/) {
  const Value cells[2] = {Value::number(7.0), Value::blank()};
  return call.set_result_array(1U, 2U, cells) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

// A blank array element behaves as EXPAND's computed empty padding: the spilled cell reads 0, ISBLANK on the
// element inside a formula is TRUE and COUNTA counts it.
TEST(HostFunctionEval, BlankArrayResultElementIsAComputedEmptyElement) {
  const auto fill = [](Workbook& wb, const std::string& call) {
    SetFormula(wb, 0U, 0U, "=" + call);
    SetFormula(wb, 1U, 0U, "=B1");
    SetFormula(wb, 1U, 1U, "=ISBLANK(B1)");
    SetFormula(wb, 1U, 2U, "=COUNTA(" + call + ")");
    SetFormula(wb, 1U, 3U, "=ISBLANK(INDEX(" + call + ",1,2))");
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  };
  Workbook host = Workbook::create();
  HostFunctionSpec spec;
  spec.name = "HOSTTEST";
  spec.callback = &SevenThenBlank;
  Register(host, std::move(spec));
  fill(host, "HOSTTEST()");
  Workbook plain = Workbook::create();
  fill(plain, "EXPAND({7},1,2,)");

  EXPECT_EQ(CellText(host, 0U, 0U), "[7,0]");
  EXPECT_EQ(CellText(host, 1U, 0U), "0");
  EXPECT_EQ(CellText(host, 1U, 2U), "2");
  EXPECT_EQ(CellText(host, 1U, 3U), "TRUE");
  for (std::uint32_t col = 0; col < 4U; ++col) {
    EXPECT_EQ(CellText(host, 1U, col), CellText(plain, 1U, col)) << col;
  }
  EXPECT_EQ(CellText(host, 0U, 0U), CellText(plain, 0U, 0U));
}

// ---------------------------------------------------------------------------
// Failure log: the first failure per function per recalc, then one count line.
// ---------------------------------------------------------------------------

std::size_t CountRecords(const test::LogRecorder& log, std::string_view event) {
  std::size_t n = 0;
  for (const std::string& record : log.records()) {
    n += record.find("\"event\":\"" + std::string(event) + "\"") != std::string::npos ? 1U : 0U;
  }
  return n;
}

TEST(HostFunctionEval, FailureLogReportsTheFirstFailureAndACount) {
  Recorder rec;
  rec.fail = true;
  rec.message = "lookup failed";
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  test::LogRecorder log;
  ASSERT_TRUE(log.probe_and_clear());

  SetFormula(wb, 0U, 1U, "=HOSTTEST(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellText(wb, 0U, 1U), "#VALUE!");
  EXPECT_EQ(CountRecords(log, "eval.host_function.failed"), 1U) << log.joined();
  EXPECT_EQ(CountRecords(log, "eval.host_function.more_failures"), 0U) << log.joined();
  EXPECT_TRUE(log.contains("\"function\":\"HOSTTEST\"")) << log.joined();
  EXPECT_TRUE(log.contains("\"sheet\":\"Sheet1\"")) << log.joined();
  EXPECT_TRUE(log.contains("\"cell\":\"B1\"")) << log.joined();
  EXPECT_TRUE(log.contains("\"message\":\"lookup failed\"")) << log.joined();
  log.clear();

  // Nothing dirty: no call, no line.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_TRUE(log.empty()) << log.joined();
}

// Independent cells are evaluated in ascending address order, whatever order they were entered in, so a stateful
// callback and the first-failure line name the same cells on every run.
TEST(HostFunctionEval, IndependentCellsAreCalledInAddressOrder) {
  Recorder rec;
  rec.fail = true;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  test::LogRecorder log;
  ASSERT_TRUE(log.probe_and_clear());

  SetFormula(wb, 8U, 3U, "=HOSTTEST(1)");
  SetFormula(wb, 1U, 0U, "=HOSTTEST(2)");
  SetFormula(wb, 0U, 25U, "=HOSTTEST(3)");
  SetFormula(wb, 4U, 1U, "=HOSTTEST(4)");
  SetFormula(wb, 9U, 0U, "=HOSTTEST(5)");
  SetFormula(wb, 0U, 2U, "=HOSTTEST(6)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  {
    const std::lock_guard<std::mutex> guard(rec.mu);
    EXPECT_EQ(rec.args, (std::vector<std::string>{"6", "3", "2", "4", "1", "5"}));
  }
  EXPECT_EQ(CountRecords(log, "eval.host_function.failed"), 1U) << log.joined();
  EXPECT_TRUE(log.contains("\"cell\":\"C1\"")) << log.joined();
}

TEST(HostFunctionEval, FailureLogFoldsARangeOfFailuresIntoOneCountLine) {
  Recorder rec;
  rec.fail = true;
  Recorder other;
  other.fail = true;
  Workbook wb = Workbook::create();
  Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
  Register(wb, RecordedSpec("OTHERFN", &other, {{HostParamKind::kValue, false}}));
  test::LogRecorder log;
  ASSERT_TRUE(log.probe_and_clear());

  // Four failing cells plus a lifted call failing three times: one line and a count of 6.
  for (std::uint32_t r = 0; r < 4U; ++r) {
    SetFormula(wb, r, 1U, "=HOSTTEST(1)");
  }
  SetFormula(wb, 0U, 2U, "=HOSTTEST({1,2,3})");
  SetFormula(wb, 0U, 6U, "=OTHERFN(1)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CountRecords(log, "eval.host_function.failed"), 2U) << log.joined();
  EXPECT_EQ(CountRecords(log, "eval.host_function.more_failures"), 1U) << log.joined();
  EXPECT_TRUE(log.contains("\"function\":\"HOSTTEST\",\"count\":6")) << log.joined();
  log.clear();

  // Each recalc reports afresh.
  SetFormula(wb, 1U, 1U, "=HOSTTEST(2)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CountRecords(log, "eval.host_function.failed"), 1U) << log.joined();
  EXPECT_EQ(CountRecords(log, "eval.host_function.more_failures"), 0U) << log.joined();
  EXPECT_TRUE(log.contains("\"cell\":\"B2\"")) << log.joined();
}

// Every evaluation entry owns one report: two failures of one function in it
// give one first-failure line and one count line. Both data-table passes
// belong to the same report.
TEST(HostFunctionEval, FailureLogScopeIsTheOutermostEvaluationEntry) {
  const std::string formula = "=AND(ISERROR(HOSTTEST(1)),ISERROR(HOSTTEST(2)))";
  for (const Context context :
       {Context::kCell, Context::kAdhoc, Context::kCf, Context::kDv, Context::kDataTable, Context::kAutoFilter}) {
    SCOPED_TRACE(ContextName(context));
    Recorder rec;
    rec.fail = true;
    rec.message = "no data";
    Workbook wb = ContextWorkbook(context);
    Register(wb, RecordedSpec("HOSTTEST", &rec, {{HostParamKind::kValue, false}}));
    test::LogRecorder log;
    ASSERT_TRUE(log.probe_and_clear());
    const std::string result = Evaluate(wb, context, formula, rec, [&log] { log.clear(); });
    EXPECT_EQ(result, "TRUE");
    const std::size_t calls = context == Context::kDataTable ? 4U : 2U;
    EXPECT_EQ(rec.calls(), calls);
    EXPECT_EQ(CountRecords(log, "eval.host_function.failed"), 1U) << log.joined();
    EXPECT_EQ(CountRecords(log, "eval.host_function.more_failures"), 1U) << log.joined();
    EXPECT_TRUE(log.contains("\"message\":\"no data\"")) << log.joined();
    EXPECT_TRUE(log.contains(context == Context::kDataTable ? "\"function\":\"HOSTTEST\",\"count\":3"
                                                            : "\"function\":\"HOSTTEST\",\"count\":1"))
        << log.joined();
  }
}

// ---------------------------------------------------------------------------
// Mutating the workbook from a callback is a contract violation an
// assertion build stops at the engine mutex.
// ---------------------------------------------------------------------------

#ifdef NDEBUG
TEST(HostFunctionReentryDeathTest, CellWriteFromCallbackAsserts) {
  GTEST_SKIP() << "the engine mutex assertion runs in assertion builds only";
}
#elif GTEST_HAS_DEATH_TEST
TEST(HostFunctionReentryDeathTest, CellWriteFromCallbackAsserts) {
  EXPECT_DEATH(
      {
        Recorder rec;
        Workbook wb = Workbook::create();
        Register(wb, RecordedSpec("HOSTTEST", &rec));
        rec.action = [&](HostCall&) { (void)wb.set_cell_value(0U, 0U, 7U, Value::number(1.0)); };
        SetFormula(wb, 0U, 1U, "=HOSTTEST()");
        (void)wb.recalc(default_registry());
      },
      "g_in_host_callback");
}
#endif

}  // namespace
}  // namespace eval
}  // namespace formulon
