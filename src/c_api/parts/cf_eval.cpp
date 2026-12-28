//
// C ABI - conditional-format evaluation (range walker).
//
// Bridges the engine-side `cf::evaluate_cf_for_range` walker into the
// stable C ABI. The opaque `fm_cf_results_t` owns the per-cell match
// list returned by the evaluator; index accessors copy the relevant
// fields out into the `fm_cf_match_info_t` POD so JS / Python / CLI consumers
// never see the internal `cf::CFMatch` layout.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "cf/cf_evaluator.h"
#include "cf/cf_match.h"
#include "cf/cf_types.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::color_spec_to_c;
using formulon::c_api::parts::context_number;
using formulon::c_api::parts::ensure_calculated;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::to_c;

// Opaque results handle. Owns the engine-produced match list verbatim so
// the address / index accessors can return data without re-walking the
// evaluator. The engine returns one `CFRangeCellMatches` entry per cell
// that produced at least one match.
struct fm_cf_results {
  std::vector<formulon::cf::CFRangeCellMatches> matches;
};

namespace {

// A resolved engine-side `cf::Color` as an RGB colour spec.
fm_color_t to_c_color(formulon::cf::Color c) {
  formulon::ColorSpec spec;
  spec.kind = formulon::ColorSpec::Kind::kRgb;
  spec.rgb = (static_cast<std::uint32_t>(c.a) << 24U) | (static_cast<std::uint32_t>(c.r) << 16U) |
             (static_cast<std::uint32_t>(c.g) << 8U) | static_cast<std::uint32_t>(c.b);
  return color_spec_to_c(spec);
}

// Projects a single `cf::CFMatch` into the wire-format `fm_cf_match_info_t`.
// The output is zero-initialised first, keeping the caller's
// `struct_size`, so non-active fields are deterministic (the public ABI
// promises default-zero for all kind-irrelevant payload).
void fill_match(const formulon::cf::CFMatch& match, fm_cf_match_info_t* out) {
  reset_record(out);
  out->priority = match.priority;
  switch (match.kind) {
    case formulon::cf::CFMatchKind::DifferentialFormat:
      out->kind = FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT;
      if (match.dxf_id.has_value()) {
        out->has_dxf_index = 1;
        out->dxf_index = *match.dxf_id;
      }
      return;
    case formulon::cf::CFMatchKind::ColorScale:
      out->kind = FM_CF_MATCH_KIND_COLOR_SCALE;
      if (match.resolved_fill_color.has_value()) {
        out->color = to_c_color(*match.resolved_fill_color);
      }
      return;
    case formulon::cf::CFMatchKind::DataBar:
      out->kind = FM_CF_MATCH_KIND_DATA_BAR;
      if (match.data_bar_render.has_value()) {
        const auto& bar = *match.data_bar_render;
        out->bar_length_pct = bar.length_pct;
        out->bar_axis_position_pct = bar.axis_position_pct;
        out->bar_is_negative = bar.is_negative ? 1 : 0;
        out->bar_fill = to_c_color(bar.fill);
        if (bar.border.has_value()) {
          out->bar_border = to_c_color(*bar.border);
        }
        out->bar_gradient = bar.gradient ? 1 : 0;
        out->bar_direction = to_c(bar.direction);
      }
      return;
    case formulon::cf::CFMatchKind::IconSet:
      out->kind = FM_CF_MATCH_KIND_ICON_SET;
      if (match.icon_render.has_value()) {
        out->icon_set = static_cast<std::int32_t>(match.icon_render->set_name);
        out->icon_index = match.icon_render->icon_index;
      }
      return;
  }
  // Defensive default - every enumerator above returns. If a future
  // kind enumerator is added without a corresponding case the output
  // surfaces as DifferentialFormat with no engaged fields.
  out->kind = FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT;
}

}  // namespace

extern "C" fm_status_t fm_sheet_evaluate_cf_range(const fm_workbook_t* wb, size_t sheet_index,
                                                  const fm_cell_rect_t* range,
                                                  const fm_cf_range_evaluation_spec_t* options, fm_cf_results_t** out) {
  clear_last_error();
  if (out != nullptr) {
    *out = nullptr;
  }
  if (auto rc = check_wb_pointers(wb, {range, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  const std::uint32_t first_row = range->first_row;
  const std::uint32_t first_col = range->first_col;
  const std::uint32_t last_row = range->last_row;
  const std::uint32_t last_col = range->last_col;
  if (!formulon::Sheet::rect_in_grid(first_row, first_col, last_row, last_col)) {
    return invalid_argument("range is outside the grid",
                            "first=(" + std::to_string(first_row) + "," + std::to_string(first_col) + ") last=(" +
                                std::to_string(last_row) + "," + std::to_string(last_col) + ")");
  }
  fm_cf_range_evaluation_spec_t spec = FM_STRUCT_INIT(fm_cf_range_evaluation_spec_t);
  if (options != nullptr) {
    if (auto rc = check_record_size(*options); rc != 0) {
      return rc;
    }
    spec = *options;
  }
  if (spec.time_period_rules < FM_TRISTATE_DEFAULT || spec.time_period_rules > FM_TRISTATE_TRUE) {
    return invalid_argument(
        ("options.time_period_rules " + std::to_string(spec.time_period_rules) + " is not a tristate").c_str(),
        "time_period_rules=" + std::to_string(spec.time_period_rules));
  }
  if (auto rc = check_flag(spec.has_today_serial, "options.has_today_serial"); rc != 0) {
    return rc;
  }
  if (spec.has_today_serial != 0 && !std::isfinite(spec.today_serial)) {
    return invalid_argument("options.today_serial must be finite",
                            "options.today_serial=" + context_number(spec.today_serial));
  }
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  // Stack-allocated arena and eval context: the CF walker is purely
  // synchronous and the engine consumes both before returning. Binding
  // them here keeps the C ABI free of long-lived per-handle CF state.
  // The arena carries the same explicit ceiling every other evaluation
  // arena does, so a hostile rule formula surfaces as a failed
  // evaluation instead of exhausting the host's memory.
  formulon::Arena arena(formulon::kDefaultArenaChunkBytes, formulon::kMaxEvalArenaBytes);
  formulon::eval::EvalState eval_state;
  eval_state.hold_cycle_members();
  const formulon::eval::EvalContext eval_ctx =
      formulon::eval::EvalContext(wb->workbook(), wb->workbook().sheet(sheet_index), eval_state)
          .with_pinned_now(wb->workbook().pinned_now());
  formulon::cf::CFHost host;
  host.arena = &arena;
  host.registry = &formulon::eval::default_registry();
  host.eval_ctx = &eval_ctx;
  if (spec.time_period_rules != FM_TRISTATE_FALSE) {
    if (spec.has_today_serial != 0) {
      host.today_serial = spec.today_serial;
    } else {
      const formulon::date_time::CivilTime now = eval_ctx.wall_clock();
      host.today_serial =
          formulon::date_time::serial_from_ymd(now.date.y, now.date.m, now.date.d, wb->workbook().date1904());
    }
  }

  formulon::cf::CFCellRange cf_range{};
  cf_range.first = formulon::CellAddress{first_row, first_col};
  cf_range.last = formulon::CellAddress{last_row, last_col};

  ASSIGN_OR_RETURN_WITH(auto matches,
                        formulon::cf::evaluate_cf_for_range(wb->workbook().sheet(sheet_index), cf_range, host),
                        set_last_error);

  auto handle = std::unique_ptr<fm_cf_results_t>(new fm_cf_results_t{});
  handle->matches = std::move(matches);
  *out = handle.release();
  return 0;
}

extern "C" void fm_cf_results_destroy(fm_cf_results_t* results) {
  // Mirrors `free(NULL)` semantics.
  delete results;
}

extern "C" fm_status_t fm_cf_results_get_cell_count(const fm_cf_results_t* results, size_t* out_count) {
  clear_last_error();
  if (results == nullptr || out_count == nullptr) {
    return null_argument();
  }
  *out_count = results->matches.size();
  return 0;
}

extern "C" fm_status_t fm_cf_results_get_cell_at(const fm_cf_results_t* results, size_t cell_index, uint32_t* out_row,
                                                 uint32_t* out_col, size_t* out_match_count) {
  clear_last_error();
  if (results == nullptr || out_row == nullptr || out_col == nullptr || out_match_count == nullptr) {
    return null_argument();
  }
  if (auto rc = check_index(cell_index, results->matches.size(), "cell_index"); rc != 0) {
    return rc;
  }
  const auto& entry = results->matches[cell_index];
  *out_row = entry.cell.row;
  *out_col = entry.cell.col;
  *out_match_count = entry.matches.size();
  return 0;
}

extern "C" fm_status_t fm_cf_results_get_match_at(const fm_cf_results_t* results, size_t cell_index, size_t match_index,
                                                  fm_cf_match_info_t* out) {
  clear_last_error();
  if (results == nullptr || out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_index(cell_index, results->matches.size(), "cell_index"); rc != 0) {
    return rc;
  }
  const auto& entry = results->matches[cell_index];
  if (auto rc = check_index(match_index, entry.matches.size(), "match_index"); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  fill_match(entry.matches[match_index], out);
  return 0;
}
