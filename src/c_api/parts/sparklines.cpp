//
// C ABI - sparkline groups of a sheet's worksheet extension list: reading,
// adding, updating, replacing the sparklines of, and removing groups.

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "io/sparkline_groups.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::check_color;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_finite_non_negative;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_ops;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_reference_whitespace;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::color_spec_from_c;
using formulon::c_api::parts::color_spec_to_c;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::format_runtime_id;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::parse_runtime_id;
using formulon::c_api::parts::patch_op_is_set;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::sparkline_empty_cells_from_c;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::store_cstr_or_null;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::TextStore;
using formulon::c_api::parts::to_c;
using formulon::c_api::parts::with_formula_prefix;

namespace {

namespace io = formulon::io;

io::SparklineGroup group_from_c(const fm_sparkline_group_t& g) {
  io::SparklineGroup out;
  out.type = static_cast<io::SparklineType>(g.type);
  out.color_series = color_spec_from_c(g.color_series);
  out.color_negative = color_spec_from_c(g.color_negative);
  out.color_axis = color_spec_from_c(g.color_axis);
  out.color_markers = color_spec_from_c(g.color_markers);
  out.color_first = color_spec_from_c(g.color_first);
  out.color_last = color_spec_from_c(g.color_last);
  out.color_high = color_spec_from_c(g.color_high);
  out.color_low = color_spec_from_c(g.color_low);
  out.markers = g.markers != 0;
  out.high = g.high != 0;
  out.low = g.low != 0;
  out.first = g.first != 0;
  out.last = g.last != 0;
  out.negative = g.negative != 0;
  out.display_x_axis = g.display_x_axis != 0;
  out.display_hidden = g.display_hidden != 0;
  out.right_to_left = g.right_to_left != 0;
  out.min_axis_type = static_cast<io::SparklineAxisType>(g.min_axis_type);
  out.max_axis_type = static_cast<io::SparklineAxisType>(g.max_axis_type);
  out.has_manual_min = g.has_manual_min != 0;
  out.has_manual_max = g.has_manual_max != 0;
  out.manual_min = g.manual_min;
  out.manual_max = g.manual_max;
  out.date_axis = g.date_axis != 0;
  out.date_axis_ref = std::string(formulon::strip_formula_prefix(text_or_empty(g.date_axis_ref)));
  out.line_weight = g.line_width_pt;
  out.empty_cells_as = sparkline_empty_cells_from_c(g.empty_cells_as);
  return out;
}

constexpr const char* kColorFields[] = {"color_series", "color_negative", "color_axis", "color_markers",
                                        "color_first",  "color_last",     "color_high", "color_low"};

// The enum, flag and colour domains. A group always states how it draws empty cells, so `ABSENT` is not a value here.
fm_status_t check_group_enums(const fm_sparkline_group_t& g, const std::string& path) {
  if (auto rc = check_enum_domain(g.empty_cells_as, FM_BLANKS_AS_ZERO, FM_BLANKS_AS_SPAN, path, "empty_cells_as");
      rc != 0) {
    return rc;
  }
  const std::pair<std::int32_t, const char*> flags[] = {{g.markers, "markers"},
                                                        {g.high, "high"},
                                                        {g.low, "low"},
                                                        {g.first, "first"},
                                                        {g.last, "last"},
                                                        {g.negative, "negative"},
                                                        {g.display_x_axis, "display_x_axis"},
                                                        {g.display_hidden, "display_hidden"},
                                                        {g.right_to_left, "right_to_left"},
                                                        {g.date_axis, "date_axis"},
                                                        {g.has_manual_min, "has_manual_min"},
                                                        {g.has_manual_max, "has_manual_max"}};
  for (const auto& [value, member] : flags) {
    if (auto rc = check_flag(value, member_path(path, member).c_str()); rc != 0) {
      return rc;
    }
  }
  const fm_color_t* const colors[] = {&g.color_series, &g.color_negative, &g.color_axis, &g.color_markers,
                                      &g.color_first,  &g.color_last,     &g.color_high, &g.color_low};
  for (std::size_t i = 0; i < std::size(colors); ++i) {
    if (auto rc = check_color(*colors[i], member_path(path, kColorFields[i])); rc != 0) {
      return rc;
    }
  }
  return 0;
}

// Rejects a sparkline whose formula or location is malformed UTF-8, or whose formula is empty or holds whitespace entry
// refuses.
fm_status_t check_items_utf8(const fm_workbook_t* wb, const fm_sparkline_t* items, size_t count,
                             const std::string& path) {
  for (size_t i = 0; i < count; ++i) {
    if (auto rc = check_utf8({items[i].formula, items[i].location}); rc != 0) {
      return rc;
    }
    if (items[i].formula != nullptr && items[i].formula[0] == '\0') {
      const std::string formula = member_path(element_path(path, i), "formula");
      return invalid_argument_at(formula, " must not be empty", formula + "=");
    }
    if (auto rc = check_reference_whitespace(wb, text_or_empty(items[i].formula),
                                             member_path(element_path(path, i), "formula"),
                                             formulon::FormulonErrorCode::kInvalidArgument);
        rc != 0) {
      return rc;
    }
  }
  return 0;
}

std::vector<io::SparklineItem> items_from_c(const fm_sparkline_t* items, size_t count) {
  std::vector<io::SparklineItem> out;
  out.reserve(count);
  for (size_t i = 0; i < count; ++i) {
    out.push_back({std::string(formulon::strip_formula_prefix(text_or_empty(items[i].formula))),
                   text_or_empty(items[i].location)});
  }
  return out;
}

// Merges the SET and CLEAR fields of `p` into `g`, checking every op first.
fm_status_t apply_patch(const fm_workbook_t* wb, const fm_sparkline_group_patch_t& p, io::SparklineGroup& g) {
  if (auto rc = check_patch_ops({{p.color_series_op, "color_series", true},
                                 {p.color_negative_op, "color_negative", true},
                                 {p.color_axis_op, "color_axis", true},
                                 {p.color_markers_op, "color_markers", true},
                                 {p.color_first_op, "color_first", true},
                                 {p.color_last_op, "color_last", true},
                                 {p.color_high_op, "color_high", true},
                                 {p.color_low_op, "color_low", true},
                                 {p.manual_min_op, "manual_min", true},
                                 {p.manual_max_op, "manual_max", true},
                                 {p.line_width_pt_op, "line_width_pt", false},
                                 {p.type_op, "type", false},
                                 {p.markers_op, "markers", false},
                                 {p.high_op, "high", false},
                                 {p.low_op, "low", false},
                                 {p.first_op, "first", false},
                                 {p.last_op, "last", false},
                                 {p.negative_op, "negative", false},
                                 {p.display_x_axis_op, "display_x_axis", false},
                                 {p.display_hidden_op, "display_hidden", false},
                                 {p.right_to_left_op, "right_to_left", false},
                                 {p.min_axis_type_op, "min_axis_type", false},
                                 {p.max_axis_type_op, "max_axis_type", false},
                                 {p.date_axis_op, "date_axis", false},
                                 {p.empty_cells_as_op, "empty_cells_as", false},
                                 {p.date_axis_ref_op, "date_axis_ref", true},
                                 {p.items_op, "items", false}});
      rc != 0) {
    return rc;
  }
  const std::pair<fm_patch_op_t, const fm_color_t*> colors[] = {
      {p.color_series_op, &p.color_series}, {p.color_negative_op, &p.color_negative},
      {p.color_axis_op, &p.color_axis},     {p.color_markers_op, &p.color_markers},
      {p.color_first_op, &p.color_first},   {p.color_last_op, &p.color_last},
      {p.color_high_op, &p.color_high},     {p.color_low_op, &p.color_low}};
  formulon::ColorSpec* const targets[] = {&g.color_series, &g.color_negative, &g.color_axis, &g.color_markers,
                                          &g.color_first,  &g.color_last,     &g.color_high, &g.color_low};
  for (std::size_t i = 0; i < std::size(colors); ++i) {
    if (patch_op_is_set(colors[i].first)) {
      if (auto rc = check_color(*colors[i].second, kColorFields[i]); rc != 0) {
        return rc;
      }
      *targets[i] = color_spec_from_c(*colors[i].second);
    } else if (colors[i].first == FM_PATCH_OP_CLEAR) {
      *targets[i] = formulon::ColorSpec{};
    }
  }
  const std::pair<fm_patch_op_t, std::int32_t> flags[] = {{p.markers_op, p.markers},
                                                          {p.high_op, p.high},
                                                          {p.low_op, p.low},
                                                          {p.first_op, p.first},
                                                          {p.last_op, p.last},
                                                          {p.negative_op, p.negative},
                                                          {p.display_x_axis_op, p.display_x_axis},
                                                          {p.display_hidden_op, p.display_hidden},
                                                          {p.right_to_left_op, p.right_to_left},
                                                          {p.date_axis_op, p.date_axis}};
  bool* const flag_targets[] = {
      &g.markers,        &g.high,           &g.low,           &g.first,    &g.last, &g.negative,
      &g.display_x_axis, &g.display_hidden, &g.right_to_left, &g.date_axis};
  const char* const flag_names[] = {"markers",        "high",           "low",           "first",    "last", "negative",
                                    "display_x_axis", "display_hidden", "right_to_left", "date_axis"};
  for (std::size_t i = 0; i < std::size(flags); ++i) {
    if (patch_op_is_set(flags[i].first)) {
      if (auto rc = check_flag(flags[i].second, flag_names[i]); rc != 0) {
        return rc;
      }
      *flag_targets[i] = flags[i].second != 0;
    }
  }
  if (patch_op_is_set(p.type_op)) {
    if (auto rc = check_enum_domain(p.type, FM_SPARKLINE_TYPE_LINE, FM_SPARKLINE_TYPE_STACKED, "type"); rc != 0) {
      return rc;
    }
    g.type = static_cast<io::SparklineType>(p.type);
  }
  if (patch_op_is_set(p.min_axis_type_op)) {
    if (auto rc = check_enum_domain(p.min_axis_type, FM_SPARKLINE_AXIS_TYPE_INDIVIDUAL, FM_SPARKLINE_AXIS_TYPE_CUSTOM,
                                    "min_axis_type");
        rc != 0) {
      return rc;
    }
    g.min_axis_type = static_cast<io::SparklineAxisType>(p.min_axis_type);
  }
  if (patch_op_is_set(p.max_axis_type_op)) {
    if (auto rc = check_enum_domain(p.max_axis_type, FM_SPARKLINE_AXIS_TYPE_INDIVIDUAL, FM_SPARKLINE_AXIS_TYPE_CUSTOM,
                                    "max_axis_type");
        rc != 0) {
      return rc;
    }
    g.max_axis_type = static_cast<io::SparklineAxisType>(p.max_axis_type);
  }
  if (patch_op_is_set(p.empty_cells_as_op)) {
    if (auto rc = check_enum_domain(p.empty_cells_as, FM_BLANKS_AS_ZERO, FM_BLANKS_AS_SPAN, "empty_cells_as");
        rc != 0) {
      return rc;
    }
    g.empty_cells_as = sparkline_empty_cells_from_c(p.empty_cells_as);
  }
  if (patch_op_is_set(p.line_width_pt_op)) {
    if (auto rc = check_finite_non_negative(p.line_width_pt, "line_width_pt"); rc != 0) {
      return rc;
    }
    g.line_weight = p.line_width_pt;
  }
  if (patch_op_is_set(p.manual_min_op)) {
    if (auto rc = check_finite(p.manual_min, "manual_min"); rc != 0) {
      return rc;
    }
  }
  if (p.manual_min_op != FM_PATCH_OP_KEEP) {
    g.has_manual_min = patch_op_is_set(p.manual_min_op);
    g.manual_min = patch_op_is_set(p.manual_min_op) ? p.manual_min : 0.0;
  }
  if (patch_op_is_set(p.manual_max_op)) {
    if (auto rc = check_finite(p.manual_max, "manual_max"); rc != 0) {
      return rc;
    }
  }
  if (p.manual_max_op != FM_PATCH_OP_KEEP) {
    g.has_manual_max = patch_op_is_set(p.manual_max_op);
    g.manual_max = patch_op_is_set(p.manual_max_op) ? p.manual_max : 0.0;
  }
  if (patch_op_is_set(p.date_axis_ref_op)) {
    if (p.date_axis_ref == nullptr) {
      return null_field("date_axis_ref");
    }
    if (auto rc = check_utf8(p.date_axis_ref, "field", "date_axis_ref"); rc != 0) {
      return rc;
    }
    if (p.date_axis_ref[0] == '\0') {
      return invalid_argument("date_axis_ref must not be empty", "date_axis_ref=");
    }
    if (auto rc = check_reference_whitespace(wb, p.date_axis_ref, "date_axis_ref",
                                             formulon::FormulonErrorCode::kInvalidArgument);
        rc != 0) {
      return rc;
    }
    g.date_axis_ref = std::string(formulon::strip_formula_prefix(p.date_axis_ref));
  } else if (p.date_axis_ref_op == FM_PATCH_OP_CLEAR) {
    g.date_axis_ref.clear();
  }
  return 0;
}

// Sheet `sheet_index` for a write. Sparkline groups of an `.xlsb` sheet are read into the
// extension XML; groups the reader could not decode stay binary and are kept beside it.
fm_status_t writable_sheet(fm_workbook_t* wb, size_t sheet_index, formulon::Sheet** sheet) {
  *sheet = &wb->workbook().sheet(sheet_index);
  return 0;
}

// Resolves `group_id` to the group's position on sheet `sheet_index`. A non-zero return is the status to report;
// `*found` is false when the text names no group of the sheet.
fm_status_t find_group(const fm_workbook_t* wb, size_t sheet_index, const char* group_id, size_t* index, bool* found) {
  *found = false;
  if (auto rc = check_utf8(group_id, "field=group_id"); rc != 0) {
    return rc;
  }
  std::uint32_t id = 0;
  if (!parse_runtime_id(group_id, &id)) {
    return 0;
  }
  if (const auto position = wb->workbook().find_sparkline_group(sheet_index, id)) {
    *index = *position;
    *found = true;
  }
  return 0;
}

// `find_group` for a mutator: an id no group holds is not found.
fm_status_t require_group(const fm_workbook_t* wb, size_t sheet_index, const char* group_id, size_t* index) {
  bool found = false;
  if (auto rc = find_group(wb, sheet_index, group_id, index, &found); rc != 0) {
    return rc;
  }
  if (!found) {
    return not_found("no sparkline group has that id", quoted_context("group_id", group_id));
  }
  return 0;
}

// Runs `edit` on a copy of the sheet's extension list and keeps it on success.
template <typename Edit>
fm_status_t edit_ext_lst(fm_workbook_t* wb, size_t sheet_index, Edit edit) {
  formulon::Sheet* sheet = nullptr;
  if (auto rc = writable_sheet(wb, sheet_index, &sheet); rc != 0) {
    return rc;
  }
  std::string xml = sheet->ext_lst_xml();
  RETURN_IF_ERROR_WITH(edit(xml), set_last_error);
  sheet->set_ext_lst_xml(std::move(xml));
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_sparkline_group_count(const fm_workbook_t* wb, size_t sheet_index,
                                                          size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = io::sheet_sparkline_groups(wb->workbook().sheet(sheet_index)).size();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_sparkline_group_at(const fm_workbook_t* wb, size_t sheet_index, size_t idx,
                                                       fm_sparkline_group_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const std::vector<io::SparklineGroup>& groups = io::sheet_sparkline_groups(wb->workbook().sheet(sheet_index));
  if (auto rc = check_index(idx, groups.size(), "group_index"); rc != 0) {
    return rc;
  }
  const io::SparklineGroup& g = groups[idx];
  TextStore& store = fresh_read_scratch(wb);
  reset_record(out);
  out->id = store_cstr(store, format_runtime_id(wb->workbook().sparkline_group_runtime_id(sheet_index, idx)));
  out->color_series = color_spec_to_c(g.color_series);
  out->color_negative = color_spec_to_c(g.color_negative);
  out->color_axis = color_spec_to_c(g.color_axis);
  out->color_markers = color_spec_to_c(g.color_markers);
  out->color_first = color_spec_to_c(g.color_first);
  out->color_last = color_spec_to_c(g.color_last);
  out->color_high = color_spec_to_c(g.color_high);
  out->color_low = color_spec_to_c(g.color_low);
  out->manual_min = g.manual_min;
  out->manual_max = g.manual_max;
  out->line_width_pt = g.line_weight;
  out->type = static_cast<int32_t>(g.type);
  out->markers = g.markers ? 1 : 0;
  out->high = g.high ? 1 : 0;
  out->low = g.low ? 1 : 0;
  out->first = g.first ? 1 : 0;
  out->last = g.last ? 1 : 0;
  out->negative = g.negative ? 1 : 0;
  out->display_x_axis = g.display_x_axis ? 1 : 0;
  out->display_hidden = g.display_hidden ? 1 : 0;
  out->right_to_left = g.right_to_left ? 1 : 0;
  out->min_axis_type = static_cast<int32_t>(g.min_axis_type);
  out->max_axis_type = static_cast<int32_t>(g.max_axis_type);
  out->has_manual_min = g.has_manual_min ? 1 : 0;
  out->has_manual_max = g.has_manual_max ? 1 : 0;
  out->date_axis = g.date_axis ? 1 : 0;
  out->empty_cells_as = to_c(g.empty_cells_as);
  out->date_axis_ref = store_cstr_or_null(store, with_formula_prefix(g.date_axis_ref));
  out->sparkline_count = static_cast<std::uint32_t>(g.items.size());
  return 0;
}

extern "C" fm_status_t fm_sheet_get_sparkline_group(const fm_workbook_t* wb, size_t sheet_index, const char* group_id,
                                                    int32_t* out_present, fm_sparkline_group_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {group_id, out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  size_t index = 0;
  bool found = false;
  if (auto rc = find_group(wb, sheet_index, group_id, &index, &found); rc != 0 || !found) {
    return rc;
  }
  *out_present = 1;
  return fm_sheet_get_sparkline_group_at(wb, sheet_index, index, out);
}

extern "C" fm_status_t fm_sheet_get_sparkline_at(const fm_workbook_t* wb, size_t sheet_index, size_t group_index,
                                                 size_t idx, fm_sparkline_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  const std::vector<io::SparklineGroup>& groups = io::sheet_sparkline_groups(wb->workbook().sheet(sheet_index));
  if (auto rc = check_index(group_index, groups.size(), "group_index"); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(idx, groups[group_index].items.size(), "sparkline_index"); rc != 0) {
    return rc;
  }
  const io::SparklineItem& item = groups[group_index].items[idx];
  TextStore& store = fresh_read_scratch(wb);
  out->formula = store_cstr(store, with_formula_prefix(item.formula));
  out->location = store_cstr(store, item.location);
  return 0;
}

extern "C" fm_status_t fm_sheet_add_sparkline_group(fm_workbook_t* wb, size_t sheet_index,
                                                    const fm_sparkline_group_t* group, const fm_sparkline_t* items,
                                                    size_t count, const char** out_group_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {group, items, out_group_id}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*group); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({group->date_axis_ref}); rc != 0) {
    return rc;
  }
  if (group->date_axis_ref != nullptr && group->date_axis_ref[0] == '\0') {
    return invalid_argument("group.date_axis_ref must not be empty", "group.date_axis_ref=");
  }
  if (auto rc = check_reference_whitespace(wb, text_or_empty(group->date_axis_ref), "group.date_axis_ref",
                                           formulon::FormulonErrorCode::kInvalidArgument);
      rc != 0) {
    return rc;
  }
  if (auto rc = check_group_enums(*group, "group"); rc != 0) {
    return rc;
  }
  if (auto rc = check_finite(group->manual_min, "group", "manual_min"); rc != 0) {
    return rc;
  }
  if (auto rc = check_finite(group->manual_max, "group", "manual_max"); rc != 0) {
    return rc;
  }
  if (auto rc = check_finite_non_negative(group->line_width_pt, "group", "line_width_pt"); rc != 0) {
    return rc;
  }
  if (count == 0U) {
    return invalid_argument("items needs at least one sparkline", "items=[] count=0");
  }
  if (auto rc = check_items_utf8(wb, items, count, "items"); rc != 0) {
    return rc;
  }
  io::SparklineGroup model = group_from_c(*group);
  model.items = items_from_c(items, count);
  ASSIGN_OR_RETURN_WITH(auto id, io::add_sheet_sparkline_group(wb->workbook(), sheet_index, model), set_last_error);
  *out_group_id = publish_scratch(wb, format_runtime_id(id));
  return 0;
}

extern "C" fm_status_t fm_sheet_update_sparkline_group(fm_workbook_t* wb, size_t sheet_index, const char* group_id,
                                                       const fm_sparkline_group_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {group_id, patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  size_t group_index = 0;
  if (auto rc = require_group(wb, sheet_index, group_id, &group_index); rc != 0) {
    return rc;
  }
  io::SparklineGroup model = io::sheet_sparkline_groups(wb->workbook().sheet(sheet_index))[group_index];
  if (auto rc = apply_patch(wb, *patch, model); rc != 0) {
    return rc;
  }
  const bool replace_items = patch->items_op == FM_PATCH_OP_SET;
  std::vector<io::SparklineItem> replacement;
  if (replace_items) {
    if (patch->items == nullptr && patch->items_count > 0U) {
      return null_field("items");
    }
    if (patch->items_count == 0U) {
      return invalid_argument("items needs at least one sparkline", "items=[] count=0");
    }
    if (auto rc = check_items_utf8(wb, patch->items, patch->items_count, "items"); rc != 0) {
      return rc;
    }
    replacement = items_from_c(patch->items, patch->items_count);
  }
  return edit_ext_lst(wb, sheet_index, [&](std::string& xml) -> formulon::Expected<void, formulon::Error> {
    if (replace_items) {
      if (auto replaced = io::set_group_sparklines(xml, group_index, replacement); !replaced) {
        return replaced;
      }
    }
    return io::update_sparkline_group(xml, group_index, model);
  });
}

extern "C" fm_status_t fm_sheet_remove_sparkline_group(fm_workbook_t* wb, size_t sheet_index, const char* group_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {group_id}); rc != 0) {
    return rc;
  }
  size_t index = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = require_group(wb, sheet_index, group_id, &index); rc != 0) {
    return rc;
  }
  std::uint32_t id = 0;
  parse_runtime_id(group_id, &id);
  return formulon::c_api::parts::finish_status(io::remove_sheet_sparkline_group(wb->workbook(), sheet_index, id));
}
