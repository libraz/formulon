//
// C ABI - the shapes, connectors and groups of a sheet's drawing: listing,
// inserting, updating and removing them.

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/chart_patch_reader.h"
#include "c_api/parts/common.h"
#include "c_api/parts/drawing_anchor.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "drawing/drawing_edit.h"
#include "drawing/shape_edit.h"
#include "utils/error.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::AnchorPlan;
using formulon::c_api::parts::apply_placement_extras;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::chart_fill_to_c;
using formulon::c_api::parts::chart_line_to_c;
using formulon::c_api::parts::check_color_tint;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_patch_ops;
using formulon::c_api::parts::check_placement_name;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_tristate;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::drawing_color_from_c;
using formulon::c_api::parts::drawing_color_to_c;
using formulon::c_api::parts::drawing_patch_from_c;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::patch_op_is_set;
using formulon::c_api::parts::PatchReader;
using formulon::c_api::parts::plan_add_anchor;
using formulon::c_api::parts::read_fill;
using formulon::c_api::parts::read_line;
using formulon::c_api::parts::rotation_deg_from_units;
using formulon::c_api::parts::rotation_units_from_deg;
using formulon::c_api::parts::ScratchSink;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::store_cstr_or_null;
using formulon::c_api::parts::TextStore;

namespace {

// Rejects an adjust-value array that is NULL with entries or longer than the engine takes. `path` names the array.
fm_status_t check_adjust_array(const void* items, std::uint32_t count, const std::string& path) {
  if (count != 0U && items == nullptr) {
    return null_field(path);
  }
  if (count > formulon::kMaxAdjustPatches) {
    return set_binding_error(formulon::FormulonErrorCode::kSecurityResourceLimit,
                             (path + "_count is above the limit").c_str(),
                             formulon::limit_context("adjust_values", count, formulon::kMaxAdjustPatches));
  }
  return 0;
}

// The adjust-value edits of a patch as the model's; each entry must set or clear its guide.
fm_status_t adjust_values_of(const fm_shape_patch_t& p, const std::string& path,
                             std::vector<formulon::ShapeAdjustPatch>& out) {
  const std::string array = member_path(path, "adjust_values");
  if (auto rc = check_adjust_array(p.adjust_values, p.adjust_values_count, array); rc != 0) {
    return rc;
  }
  for (std::uint32_t i = 0; i < p.adjust_values_count; ++i) {
    const fm_shape_adjust_patch_t& e = p.adjust_values[i];
    if (e.name == nullptr) {
      return null_field(member_path(array, "name"));
    }
    if (auto rc = check_utf8(e.name, "field", member_path(array, "name")); rc != 0) {
      return rc;
    }
    if (auto rc = check_patch_op(e.value_op, member_path(array, "value").c_str(), true); rc != 0) {
      return rc;
    }
    if (e.value_op == FM_PATCH_OP_KEEP) {
      return invalid_argument((member_path(array, "value") + " must be set or cleared").c_str(),
                              "adjust_values.value_op=" + std::to_string(static_cast<int>(e.value_op)));
    }
    out.push_back(formulon::ShapeAdjustPatch{
        e.name, patch_op_is_set(e.value_op) ? std::optional<std::int32_t>(e.value) : std::nullopt});
  }
  return 0;
}

// The ops, strings and UTF-8 of the non-paint fields of `p`; none of them can be cleared.
fm_status_t check_patch(const fm_shape_patch_t& p) {
  if (auto rc = check_patch_ops({{p.rotation_deg_op, "rotation_deg", false},
                                 {p.text_box_op, "text_box", false},
                                 {p.flip_h_op, "flip_h", false},
                                 {p.flip_v_op, "flip_v", false}});
      rc != 0) {
    return rc;
  }
  const std::array<std::pair<fm_patch_op_t, const char*>, 2> texts = {
      {{p.preset_geometry_op, p.preset_geometry}, {p.text_op, p.text}}};
  const char* const names[] = {"preset_geometry", "text"};
  for (std::size_t i = 0; i < texts.size(); ++i) {
    if (auto rc = check_patch_op(texts[i].first, names[i], false); rc != 0) {
      return rc;
    }
    if (!patch_op_is_set(texts[i].first)) {
      continue;
    }
    if (texts[i].second == nullptr) {
      return null_field(names[i]);
    }
    if (auto rc = check_utf8(texts[i].second, "field", names[i]); rc != 0) {
      return rc;
    }
  }
  return 0;
}

// One enum-valued text key of a patch: SET is checked against `[0, max]` and states the key, CLEAR states it unset.
template <typename E>
fm_status_t text_enum_key(fm_patch_op_t op, std::int32_t value, std::int32_t max, const std::string& path,
                          std::uint32_t bit, std::uint32_t& fields, std::optional<E>& out) {
  if (auto rc = check_patch_op(op, path.c_str(), true); rc != 0) {
    return rc;
  }
  if (op == FM_PATCH_OP_CLEAR) {
    fields |= bit;
    out = std::nullopt;
  } else if (patch_op_is_set(op)) {
    if (auto rc = check_enum_domain(value, 0, max, path.c_str()); rc != 0) {
      return rc;
    }
    fields |= bit;
    out = static_cast<E>(value);
  }
  return 0;
}

// One numeric text key of a patch; the engine checks the range of a SET value.
fm_status_t text_number_key(fm_patch_op_t op, double value, const std::string& path, std::uint32_t bit,
                            std::uint32_t& fields, std::optional<double>& out) {
  if (auto rc = check_patch_op(op, path.c_str(), true); rc != 0) {
    return rc;
  }
  if (op == FM_PATCH_OP_CLEAR) {
    fields |= bit;
    out = std::nullopt;
  } else if (patch_op_is_set(op)) {
    fields |= bit;
    out = value;
  }
  return 0;
}

// The eight text keys of a patch as the model's `text_props` and field bits. `path` roots the patch members.
fm_status_t text_keys_of(const fm_shape_patch_t& p, const std::string& path, formulon::ShapeSpec& spec) {
  namespace field = formulon::shape_field;
  const auto at = [&path](const char* member) { return member_path(path, member); };
  formulon::ShapeTextProps& props = spec.text_props;
  if (auto rc = text_enum_key(p.text_anchor_op, p.text_anchor, FM_SHAPE_TEXT_ANCHOR_DISTRIBUTED, at("text_anchor"),
                              field::kTextAnchor, spec.fields, props.anchor);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_enum_key(p.text_align_op, p.text_align, FM_SHAPE_TEXT_ALIGN_THAI_DISTRIBUTED, at("text_align"),
                              field::kTextAlign, spec.fields, props.align);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_number_key(p.text_inset_left_pt_op, p.text_inset_left_pt, at("text_inset_left_pt"),
                                field::kTextInsetLeft, spec.fields, props.inset_left_pt);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_number_key(p.text_inset_top_pt_op, p.text_inset_top_pt, at("text_inset_top_pt"),
                                field::kTextInsetTop, spec.fields, props.inset_top_pt);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_number_key(p.text_inset_right_pt_op, p.text_inset_right_pt, at("text_inset_right_pt"),
                                field::kTextInsetRight, spec.fields, props.inset_right_pt);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_number_key(p.text_inset_bottom_pt_op, p.text_inset_bottom_pt, at("text_inset_bottom_pt"),
                                field::kTextInsetBottom, spec.fields, props.inset_bottom_pt);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_number_key(p.font_size_pt_op, p.font_size_pt, at("font_size_pt"), field::kFontSize, spec.fields,
                                props.font_size_pt);
      rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_op(p.font_color_op, at("font_color").c_str(), true); rc != 0) {
    return rc;
  }
  if (p.font_color_op == FM_PATCH_OP_CLEAR) {
    spec.fields |= field::kFontColor;
    props.font_color = std::nullopt;
  } else if (patch_op_is_set(p.font_color_op)) {
    PatchReader r(path);
    formulon::DrawingColor color = drawing_color_from_c(r, p.font_color, "font_color");
    if (r.status() != 0) {
      return r.status();
    }
    spec.fields |= field::kFontColor;
    props.font_color = std::move(color);
  }
  return 0;
}

// Converts `p` to the model spec's shape fields; a non-zero return is the status to report. `path` roots the patch
// members: empty for an update, the record parameter for an add.
fm_status_t to_spec(const fm_shape_patch_t& p, const std::string& path, formulon::ShapeSpec& spec) {
  namespace field = formulon::shape_field;
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (auto rc = check_patch(p); rc != 0) {
    return rc;
  }
  PatchReader r(path);
  spec.paint_fill = read_fill(r, p.fill, "fill");
  spec.paint_line = read_line(r, p.line, "line");
  if (r.status() != 0) {
    return r.status();
  }
  if (auto rc = adjust_values_of(p, path, spec.adjust_values); rc != 0) {
    return rc;
  }
  if (auto rc = text_enum_key(p.text_vert_op, p.text_vert, FM_SHAPE_TEXT_VERT_MONGOLIAN_VERT, at("text_vert"),
                              field::kTextVert, spec.fields, spec.text_vert);
      rc != 0) {
    return rc;
  }
  if (auto rc = text_keys_of(p, path, spec); rc != 0) {
    return rc;
  }
  if (patch_op_is_set(p.preset_geometry_op)) {
    spec.fields |= field::kPrst;
    spec.prst = p.preset_geometry;
  }
  if (patch_op_is_set(p.text_op)) {
    spec.fields |= field::kText;
    spec.text = p.text;
  }
  if (patch_op_is_set(p.text_box_op)) {
    if (auto rc = check_flag(p.text_box, at("text_box").c_str()); rc != 0) {
      return rc;
    }
    spec.fields |= field::kTextBox;
    spec.text_box = p.text_box != 0;
  }
  if (patch_op_is_set(p.rotation_deg_op)) {
    if (auto rc = rotation_units_from_deg(p.rotation_deg, at("rotation_deg"), &spec.rotation); rc != 0) {
      return rc;
    }
    spec.fields |= field::kRotation;
  }
  if (patch_op_is_set(p.flip_h_op)) {
    if (auto rc = check_flag(p.flip_h, at("flip_h").c_str()); rc != 0) {
      return rc;
    }
    spec.fields |= field::kFlipH;
    spec.flip_h = p.flip_h != 0;
  }
  if (patch_op_is_set(p.flip_v_op)) {
    if (auto rc = check_flag(p.flip_v, at("flip_v").c_str()); rc != 0) {
      return rc;
    }
    spec.fields |= field::kFlipV;
    spec.flip_v = p.flip_v != 0;
  }
  return 0;
}

// The fill record of a spec as the patch that writes it: each stated member is SET; all-zero states nothing.
fm_status_t fill_patch_of(const fm_chart_fill_t& f, const std::string& path, fm_chart_fill_patch_t& out) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (f.other != 0) {
    return invalid_argument((at("other") + " must be 0").c_str(), at("other") + "=" + std::to_string(f.other));
  }
  if (auto rc = check_flag(f.has_transparency_pct, at("has_transparency_pct").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(f.none, at("none").c_str()); rc != 0) {
    return rc;
  }
  // An omitted colour is not read below, so its tint is checked here.
  if (auto rc = check_color_tint(f.color.base, at("color.base")); rc != 0) {
    return rc;
  }
  out = fm_chart_fill_patch_t{};
  if (f.color.base.kind != FM_COLOR_KIND_NONE || f.color.transform_count != 0U) {
    out.color_op = FM_PATCH_OP_SET;
    out.color = f.color;
  }
  if (f.has_transparency_pct != 0) {
    out.transparency_pct_op = FM_PATCH_OP_SET;
    out.transparency_pct = f.transparency_pct;
  }
  if (f.none != 0) {
    out.none_op = FM_PATCH_OP_SET;
    out.none = 1;
  }
  return 0;
}

// The outline record of a spec as the patch that writes it, as `fill_patch_of`.
fm_status_t line_patch_of(const fm_chart_line_t& l, const std::string& path, fm_chart_line_patch_t& out) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (l.other != 0) {
    return invalid_argument((at("other") + " must be 0").c_str(), at("other") + "=" + std::to_string(l.other));
  }
  const std::array<std::pair<std::int32_t, const char*>, 6> flags = {{{l.has_transparency_pct, "has_transparency_pct"},
                                                                      {l.has_width_pt, "has_width_pt"},
                                                                      {l.has_dash, "has_dash"},
                                                                      {l.none, "none"},
                                                                      {l.has_head_end, "has_head_end"},
                                                                      {l.has_tail_end, "has_tail_end"}}};
  for (const auto& [value, member] : flags) {
    if (auto rc = check_flag(value, at(member).c_str()); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_color_tint(l.color.base, at("color.base")); rc != 0) {
    return rc;
  }
  out = fm_chart_line_patch_t{};
  if (l.color.base.kind != FM_COLOR_KIND_NONE || l.color.transform_count != 0U) {
    out.color_op = FM_PATCH_OP_SET;
    out.color = l.color;
  }
  if (l.has_transparency_pct != 0) {
    out.transparency_pct_op = FM_PATCH_OP_SET;
    out.transparency_pct = l.transparency_pct;
  }
  if (l.has_width_pt != 0) {
    out.width_pt_op = FM_PATCH_OP_SET;
    out.width_pt = l.width_pt;
  }
  if (l.has_dash != 0) {
    out.dash_op = FM_PATCH_OP_SET;
    out.dash = l.dash;
  }
  if (l.none != 0) {
    out.none_op = FM_PATCH_OP_SET;
    out.none = 1;
  }
  if (l.has_head_end != 0) {
    out.head_end_op = FM_PATCH_OP_SET;
    out.head_end = l.head_end;
  }
  if (l.has_tail_end != 0) {
    out.tail_end_op = FM_PATCH_OP_SET;
    out.tail_end = l.tail_end;
  }
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_shape(const fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                          int32_t* out_present, fm_shape_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument(out_present == nullptr ? "out_present" : "out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  ASSIGN_OR_RETURN_WITH(auto shapes, formulon::list_shapes(wb->workbook(), sheet_index), set_last_error);
  for (const formulon::ShapeInfo& info : shapes) {
    if (info.object.object_id != object_id) {
      continue;
    }
    TextStore& store = fresh_read_scratch(wb);
    ScratchSink sink{store, fresh_arena(wb, &fm_workbook_t::color_transform_scratch)};
    out->object_id = info.object.object_id;
    out->kind = static_cast<int32_t>(info.object.kind);
    out->fill = chart_fill_to_c(info.paint_fill, sink);
    out->line = chart_line_to_c(info.paint_line, sink);
    out->rotation_deg = rotation_deg_from_units(info.rotation);
    out->flip_h = info.flip_h ? 1 : 0;
    out->flip_v = info.flip_v ? 1 : 0;
    out->text_box = info.text_box ? 1 : 0;
    out->preset_geometry = store_cstr_or_null(store, info.prst);
    out->text = store_cstr(store, info.text);
    if (info.start_connection) {
      out->has_start_connection = 1;
      out->start_connection =
          fm_shape_connection_t{info.start_connection->object_id, info.start_connection->site_index};
    }
    if (info.end_connection) {
      out->has_end_connection = 1;
      out->end_connection = fm_shape_connection_t{info.end_connection->object_id, info.end_connection->site_index};
    }
    std::vector<fm_shape_adjust_t> adjust;
    adjust.reserve(info.adjust_values.size());
    for (const formulon::ShapeAdjust& a : info.adjust_values) {
      adjust.push_back(fm_shape_adjust_t{store_cstr(store, a.name), a.value});
    }
    out->adjust_values_count = static_cast<uint32_t>(adjust.size());
    out->adjust_values = fresh_arena(wb, &fm_workbook_t::shape_adjust_scratch).adopt(std::move(adjust));
    out->text_vert = info.text_vert ? static_cast<int32_t>(*info.text_vert) : FM_SHAPE_TEXT_VERT_ABSENT;
    const formulon::ShapeTextProps& props = info.text_props;
    out->text_anchor = props.anchor ? static_cast<int32_t>(*props.anchor) : FM_SHAPE_TEXT_ANCHOR_ABSENT;
    out->text_align = props.align ? static_cast<int32_t>(*props.align) : FM_SHAPE_TEXT_ALIGN_ABSENT;
    out->has_text_inset_left_pt = props.inset_left_pt ? 1 : 0;
    out->text_inset_left_pt = props.inset_left_pt.value_or(0.0);
    out->has_text_inset_top_pt = props.inset_top_pt ? 1 : 0;
    out->text_inset_top_pt = props.inset_top_pt.value_or(0.0);
    out->has_text_inset_right_pt = props.inset_right_pt ? 1 : 0;
    out->text_inset_right_pt = props.inset_right_pt.value_or(0.0);
    out->has_text_inset_bottom_pt = props.inset_bottom_pt ? 1 : 0;
    out->text_inset_bottom_pt = props.inset_bottom_pt.value_or(0.0);
    out->has_font_size_pt = props.font_size_pt ? 1 : 0;
    out->font_size_pt = props.font_size_pt.value_or(0.0);
    out->font_color = drawing_color_to_c(props.font_color, sink);
    *out_present = 1;
    break;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_add_shape(fm_workbook_t* wb, size_t sheet_index, const fm_shape_spec_t* spec,
                                          uint32_t* out_object_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {spec, out_object_id}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(spec->placement); rc != 0) {
    return rc;
  }
  const fm_drawing_placement_spec_t& placement = spec->placement;
  if (auto rc = check_utf8({placement.name, placement.description}); rc != 0) {
    return rc;
  }
  if (auto rc = check_placement_name(placement, "spec.placement"); rc != 0) {
    return rc;
  }
  if (spec->preset_geometry != nullptr && spec->preset_geometry[0] == '\0') {
    return empty_field("spec.preset_geometry");
  }
  if (auto rc = check_tristate(placement.hidden, "spec.placement.hidden"); rc != 0) {
    return rc;
  }
  AnchorPlan plan;
  if (auto rc = plan_add_anchor(wb->workbook(), sheet_index, placement.anchor, "spec.placement.anchor",
                                formulon::AnchorKind::kTwoCell, true, &plan);
      rc != 0) {
    return rc;
  }
  // Every field of the spec is a value: the patch that carries them all.
  fm_shape_patch_t fields{};
  fields.struct_size = sizeof(fields);
  if (auto rc = fill_patch_of(spec->fill, "spec.fill", fields.fill); rc != 0) {
    return rc;
  }
  if (auto rc = line_patch_of(spec->line, "spec.line", fields.line); rc != 0) {
    return rc;
  }
  fields.rotation_deg_op = FM_PATCH_OP_SET;
  fields.rotation_deg = spec->rotation_deg;
  // A connector or group holds no text, so the flag is written only when it is on.
  if (spec->text_box != 0) {
    fields.text_box_op = FM_PATCH_OP_SET;
    fields.text_box = spec->text_box;
  }
  if (auto rc = check_tristate(spec->flip_h, "spec.flip_h"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(spec->flip_v, "spec.flip_v"); rc != 0) {
    return rc;
  }
  if (spec->flip_h == FM_TRISTATE_TRUE) {
    fields.flip_h_op = FM_PATCH_OP_SET;
    fields.flip_h = 1;
  }
  if (spec->flip_v == FM_TRISTATE_TRUE) {
    fields.flip_v_op = FM_PATCH_OP_SET;
    fields.flip_v = 1;
  }
  if (spec->preset_geometry != nullptr) {
    fields.preset_geometry_op = FM_PATCH_OP_SET;
    fields.preset_geometry = spec->preset_geometry;
  }
  if (spec->text != nullptr) {
    fields.text_op = FM_PATCH_OP_SET;
    fields.text = spec->text;
  }
  if (auto rc = check_flag(spec->has_text_vert, "spec.has_text_vert"); rc != 0) {
    return rc;
  }
  if (spec->has_text_vert != 0) {
    fields.text_vert_op = FM_PATCH_OP_SET;
    fields.text_vert = spec->text_vert;
  }
  const struct {
    std::int32_t has;
    const char* has_name;
    fm_patch_op_t* op;
  } text_flags[] = {{spec->has_text_anchor, "spec.has_text_anchor", &fields.text_anchor_op},
                    {spec->has_text_align, "spec.has_text_align", &fields.text_align_op},
                    {spec->has_text_inset_left_pt, "spec.has_text_inset_left_pt", &fields.text_inset_left_pt_op},
                    {spec->has_text_inset_top_pt, "spec.has_text_inset_top_pt", &fields.text_inset_top_pt_op},
                    {spec->has_text_inset_right_pt, "spec.has_text_inset_right_pt", &fields.text_inset_right_pt_op},
                    {spec->has_text_inset_bottom_pt, "spec.has_text_inset_bottom_pt", &fields.text_inset_bottom_pt_op},
                    {spec->has_font_size_pt, "spec.has_font_size_pt", &fields.font_size_pt_op}};
  for (const auto& flag : text_flags) {
    if (auto rc = check_flag(flag.has, flag.has_name); rc != 0) {
      return rc;
    }
    if (flag.has != 0) {
      *flag.op = FM_PATCH_OP_SET;
    }
  }
  fields.text_anchor = spec->text_anchor;
  fields.text_align = spec->text_align;
  fields.text_inset_left_pt = spec->text_inset_left_pt;
  fields.text_inset_top_pt = spec->text_inset_top_pt;
  fields.text_inset_right_pt = spec->text_inset_right_pt;
  fields.text_inset_bottom_pt = spec->text_inset_bottom_pt;
  fields.font_size_pt = spec->font_size_pt;
  // An omitted font colour is not read below, so its tint is checked here.
  if (auto rc = check_color_tint(spec->font_color.base, "spec.font_color.base"); rc != 0) {
    return rc;
  }
  if (spec->font_color.base.kind != FM_COLOR_KIND_NONE || spec->font_color.transform_count != 0U) {
    fields.font_color_op = FM_PATCH_OP_SET;
    fields.font_color = spec->font_color;
  }
  if (auto rc = check_adjust_array(spec->adjust_values, spec->adjust_values_count, "spec.adjust_values"); rc != 0) {
    return rc;
  }
  std::vector<fm_shape_adjust_patch_t> adjust(spec->adjust_values_count);
  for (std::uint32_t i = 0; i < spec->adjust_values_count; ++i) {
    adjust[i] = fm_shape_adjust_patch_t{spec->adjust_values[i].name, FM_PATCH_OP_SET, spec->adjust_values[i].value};
  }
  fields.adjust_values = adjust.data();
  fields.adjust_values_count = spec->adjust_values_count;
  formulon::ShapeSpec model;
  if (auto rc = to_spec(fields, "spec", model); rc != 0) {
    return rc;
  }
  namespace field = formulon::shape_field;
  model.fields |= field::kAnchor;
  model.anchor_kind = plan.kind;
  model.edit_as = plan.edit_as;
  model.from = plan.from;
  model.to = plan.to;
  model.cx = plan.cx;
  model.cy = plan.cy;
  if (placement.name != nullptr) {
    model.fields |= field::kName;
    model.name = placement.name;
  }
  if (placement.hidden == FM_TRISTATE_TRUE) {
    model.fields |= field::kHidden;
    model.hidden = true;
  }
  ASSIGN_OR_RETURN_WITH(auto id, formulon::insert_shape(wb->workbook(), sheet_index, model), set_last_error);
  *out_object_id = id;
  fm_drawing_placement_spec_t description_only{};
  description_only.description = placement.description;
  return apply_placement_extras(wb->workbook(), sheet_index, id, description_only, true);
}

extern "C" fm_status_t fm_sheet_update_shape(fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                             const fm_drawing_patch_t* common, const fm_shape_patch_t* shape) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  formulon::DrawingCommonPatch common_model;
  if (common != nullptr) {
    if (auto rc = drawing_patch_from_c(*common, &common_model); rc != 0) {
      return rc;
    }
  }
  formulon::ShapeSpec shape_model;
  if (shape != nullptr) {
    if (auto rc = check_record_size(*shape); rc != 0) {
      return rc;
    }
    if (auto rc = to_spec(*shape, "", shape_model); rc != 0) {
      return rc;
    }
  }
  return finish_status(formulon::update_shape(wb->workbook(), sheet_index, object_id,
                                              common != nullptr ? &common_model : nullptr,
                                              shape != nullptr ? &shape_model : nullptr));
}
