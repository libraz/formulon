//
// C ABI - a sheet's drawing: probing images, listing the drawing's
// objects, reading and inserting pictures, and moving, reordering,
// capturing, restoring and removing pictures and charts.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/drawing_anchor.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_xml.h"
#include "drawing/image_header.h"
#include "drawing/shape_edit.h"
#include "drawing/slicer_edit.h"
#include "io/ooxml/part_dom.h"
#include "passthrough_part.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::anchor_kind_from_c;
using formulon::c_api::parts::AnchorPlan;
using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_ops;
using formulon::c_api::parts::check_placement_name;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_tristate;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::copy_owned_bytes;
using formulon::c_api::parts::drawing_patch_from_c;
using formulon::c_api::parts::edit_as_from_c;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::ensure_calculated;
using formulon::c_api::parts::fill_drawing_anchor;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::patch_op_is_set;
using formulon::c_api::parts::plan_add_anchor;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::TextStore;
using formulon::c_api::parts::to_c;

namespace {

// Fills `out` without touching its `struct_size`.
void fill_image_info(const formulon::ImageInfo& info, fm_image_info_t* out) {
  out->format = static_cast<int32_t>(info.format);
  out->width_px = info.px_width;
  out->height_px = info.px_height;
}

// Offsets and sizes of an anchor lie in [0, 2^31) EMU.
constexpr std::int64_t kEmuLimit = std::int64_t{1} << 31;

bool in_emu_range(std::int64_t value) {
  return value >= 0 && value < kEmuLimit;
}

bool cell_outside_sheet(const formulon::AnchorPoint& p) {
  return p.row >= formulon::Sheet::kMaxRows || p.col >= formulon::Sheet::kMaxCols;
}

bool point_is_zero(const formulon::AnchorPoint& p) {
  return p.row == 0U && p.col == 0U && p.row_off == 0 && p.col_off == 0;
}

// The object's own size; a two-cell anchor's size is its box.
void current_size(const formulon::Geometry& geo, const formulon::DrawingObject& obj, std::int64_t* cx,
                  std::int64_t* cy) {
  if (obj.anchor_kind == formulon::AnchorKind::kTwoCell) {
    *cx = geo.span(false, obj.from, obj.to);
    *cy = geo.span(true, obj.from, obj.to);
    return;
  }
  *cx = obj.cx;
  *cy = obj.cy;
}

// Reads the ops of `p` into the engine's partial anchor; the merge itself is the engine's.
fm_status_t anchor_patch_from_c(const fm_drawing_anchor_patch_t& p, formulon::DrawingAnchorPatch* out) {
  if (auto rc = check_patch_ops({{p.kind_op, "anchor.kind", false},
                                 {p.edit_as_op, "anchor.edit_as", false},
                                 {p.from_row_op, "anchor.from_row", false},
                                 {p.from_col_op, "anchor.from_col", false},
                                 {p.from_row_offset_emu_op, "anchor.from_row_offset_emu", false},
                                 {p.from_col_offset_emu_op, "anchor.from_col_offset_emu", false},
                                 {p.to_row_op, "anchor.to_row", false},
                                 {p.to_col_op, "anchor.to_col", false},
                                 {p.to_row_offset_emu_op, "anchor.to_row_offset_emu", false},
                                 {p.to_col_offset_emu_op, "anchor.to_col_offset_emu", false},
                                 {p.width_emu_op, "anchor.width_emu", false},
                                 {p.height_emu_op, "anchor.height_emu", false}});
      rc != 0) {
    return rc;
  }
  if (patch_op_is_set(p.kind_op)) {
    // An absolute kind is checked by the model, which keeps it only on an absolute anchor.
    if (auto rc = check_enum_domain(p.kind, FM_ANCHOR_KIND_ONE_CELL, FM_ANCHOR_KIND_ABSOLUTE, "anchor.kind"); rc != 0) {
      return rc;
    }
    out->kind = formulon::c_api::parts::anchor_kind_from_c(p.kind, formulon::AnchorKind::kOneCell);
  }
  if (patch_op_is_set(p.edit_as_op)) {
    if (auto rc = check_enum_domain(p.edit_as, FM_ANCHOR_EDIT_AS_DEFAULT, FM_ANCHOR_EDIT_AS_ABSOLUTE, "anchor.edit_as");
        rc != 0) {
      return rc;
    }
    out->edit_as = formulon::c_api::parts::edit_as_from_c(p.edit_as);
  }
  const auto take = [](fm_patch_op_t op, auto value, auto& field) {
    if (patch_op_is_set(op)) {
      field = value;
    }
  };
  take(p.from_row_op, p.from_row, out->from_row);
  take(p.from_col_op, p.from_col, out->from_col);
  take(p.from_row_offset_emu_op, p.from_row_offset_emu, out->from_row_off);
  take(p.from_col_offset_emu_op, p.from_col_offset_emu, out->from_col_off);
  take(p.to_row_op, p.to_row, out->to_row);
  take(p.to_col_op, p.to_col, out->to_col);
  take(p.to_row_offset_emu_op, p.to_row_offset_emu, out->to_row_off);
  take(p.to_col_offset_emu_op, p.to_col_offset_emu, out->to_col_off);
  take(p.width_emu_op, p.width_emu, out->width_emu);
  take(p.height_emu_op, p.height_emu, out->height_emu);
  return 0;
}

}  // namespace

namespace formulon {
namespace c_api {
namespace parts {

fm_status_t plan_add_anchor(const Workbook& wb, std::size_t sheet, const fm_drawing_anchor_t& a,
                            const std::string& path, AnchorKind default_kind, bool size_required, AnchorPlan* out) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (auto rc = check_enum_domain(a.kind, FM_ANCHOR_KIND_DEFAULT, FM_ANCHOR_KIND_ABSOLUTE, at("kind").c_str());
      rc != 0) {
    return rc;
  }
  if (auto rc =
          check_enum_domain(a.edit_as, FM_ANCHOR_EDIT_AS_DEFAULT, FM_ANCHOR_EDIT_AS_ABSOLUTE, at("edit_as").c_str());
      rc != 0) {
    return rc;
  }
  AnchorPlan plan;
  plan.kind = anchor_kind_from_c(a.kind, default_kind);
  if (plan.kind == AnchorKind::kAbsolute) {
    return invalid_argument((at("kind") + " must be one-cell or two-cell").c_str(),
                            "anchor.kind=" + std::to_string(a.kind));
  }
  plan.edit_as = edit_as_from_c(a.edit_as);
  plan.from = AnchorPoint{a.from_row, a.from_col, a.from_row_offset_emu, a.from_col_offset_emu};
  plan.to = AnchorPoint{a.to_row, a.to_col, a.to_row_offset_emu, a.to_col_offset_emu};
  if (!in_emu_range(plan.from.row_off) || !in_emu_range(plan.from.col_off) || !in_emu_range(plan.to.row_off) ||
      !in_emu_range(plan.to.col_off) || !in_emu_range(a.width_emu) || !in_emu_range(a.height_emu)) {
    return invalid_argument((path + " offset or size is out of range (maximum 2147483647)").c_str(), "field=anchor");
  }
  if (cell_outside_sheet(plan.from) || cell_outside_sheet(plan.to)) {
    return invalid_argument((path + " is outside the grid").c_str(), "field=anchor");
  }
  const Geometry geo(wb, wb.sheet(sheet));
  plan.cx = a.width_emu;
  plan.cy = a.height_emu;
  if (plan.kind == AnchorKind::kTwoCell) {
    if (!point_is_zero(plan.to)) {
      plan.cx = geo.span(false, plan.from, plan.to);
      plan.cy = geo.span(true, plan.from, plan.to);
      if (to_cell_precedes(plan.from, plan.to)) {
        return invalid_argument((at("to_row") + " and to_col must not precede from_row and from_col").c_str(),
                                "field=anchor");
      }
    } else {
      plan.to = plan.from;
      if (!geo.advance(true, plan.to.row, plan.to.row_off, plan.cy) ||
          !geo.advance(false, plan.to.col, plan.to.col_off, plan.cx)) {
        return invalid_argument((path + " extends past the grid").c_str(), "field=anchor");
      }
    }
  } else {
    plan.to = AnchorPoint{};
  }
  if (size_required && plan.cx <= 0 && plan.cy <= 0) {
    return invalid_argument((path + " needs a width or a height").c_str(), "field=anchor");
  }
  *out = plan;
  return 0;
}

fm_status_t check_placement_name(const fm_drawing_placement_spec_t& placement, const std::string& path) {
  if (placement.name != nullptr && placement.name[0] == '\0') {
    return empty_field(member_path(path, "name").c_str());
  }
  return 0;
}

fm_status_t apply_placement_extras(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                   const fm_drawing_placement_spec_t& placement, bool with_description) {
  DrawingCommonPatch patch;
  if (placement.hidden == FM_TRISTATE_TRUE) {
    patch.hidden = true;
  }
  if (with_description && placement.description != nullptr && placement.description[0] != '\0') {
    patch.description = std::string(placement.description);
  }
  if (!patch.hidden && !patch.description) {
    return 0;
  }
  return finish_status(update_drawing(wb, sheet, object_id, patch));
}

void fill_drawing_anchor(const Workbook& wb, std::size_t sheet, const DrawingObject& obj, fm_drawing_anchor_t* out) {
  const Geometry geo(wb, wb.sheet(sheet));
  std::int64_t cx = 0;
  std::int64_t cy = 0;
  current_size(geo, obj, &cx, &cy);
  *out = fm_drawing_anchor_t{};
  out->kind = to_c(obj.anchor_kind);
  out->edit_as = to_c(obj.anchor_kind == AnchorKind::kTwoCell ? obj.edit_as : EditAs::kTwoCell);
  out->from_row = obj.from.row;
  out->from_col = obj.from.col;
  out->from_row_offset_emu = obj.from.row_off;
  out->from_col_offset_emu = obj.from.col_off;
  if (obj.anchor_kind == AnchorKind::kTwoCell) {
    out->to_row = obj.to.row;
    out->to_col = obj.to.col;
    out->to_row_offset_emu = obj.to.row_off;
    out->to_col_offset_emu = obj.to.col_off;
  }
  out->width_emu = cx;
  out->height_emu = cy;
}

namespace {
/// `a:xfrm/@rot` counts 60000ths of a degree.
constexpr double kRotationUnitsPerDegree = 60000.0;
}  // namespace

fm_status_t rotation_units_from_deg(double degrees, const std::string& path, std::int32_t* out) {
  const double units = degrees * kRotationUnitsPerDegree;
  if (!std::isfinite(units) || std::fabs(units) >= 2147483648.0) {
    return invalid_argument((path + " must be finite and fit 60000ths of a degree in an int32").c_str(),
                            path + "=" + context_number(degrees));
  }
  const std::int64_t rounded = std::llround(units);
  if (rounded < std::numeric_limits<std::int32_t>::min() || rounded > std::numeric_limits<std::int32_t>::max()) {
    return invalid_argument((path + " must be finite and fit 60000ths of a degree in an int32").c_str(),
                            path + "=" + context_number(degrees));
  }
  *out = static_cast<std::int32_t>(rounded);
  return 0;
}

double rotation_deg_from_units(std::int32_t units) {
  return static_cast<double>(units) / kRotationUnitsPerDegree;
}

fm_status_t drawing_patch_from_c(const fm_drawing_patch_t& patch, formulon::DrawingCommonPatch* out) {
  if (auto rc = check_record_size(patch); rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_ops({{patch.name_op, "name", false},
                                 {patch.hidden_op, "hidden", false},
                                 {patch.description_op, "description", true}});
      rc != 0) {
    return rc;
  }
  if (patch_op_is_set(patch.name_op) && patch.name == nullptr) {
    return null_field("name");
  }
  if (patch_op_is_set(patch.name_op) && patch.name[0] == '\0') {
    return invalid_argument("name must not be empty", "name=");
  }
  if (patch_op_is_set(patch.description_op) && patch.description == nullptr) {
    return null_field("description");
  }
  if (auto rc = check_utf8({patch_op_is_set(patch.name_op) ? patch.name : nullptr,
                            patch_op_is_set(patch.description_op) ? patch.description : nullptr});
      rc != 0) {
    return rc;
  }
  if (patch_op_is_set(patch.hidden_op)) {
    if (auto rc = check_flag(patch.hidden, "hidden"); rc != 0) {
      return rc;
    }
  }

  if (patch_op_is_set(patch.name_op)) {
    out->name = std::string(patch.name);
  }
  if (patch_op_is_set(patch.description_op)) {
    out->description = std::string(patch.description);
  } else if (patch.description_op == FM_PATCH_OP_CLEAR) {
    out->description = std::string();
  }
  if (patch_op_is_set(patch.hidden_op)) {
    out->hidden = patch.hidden != 0;
  }
  if (auto rc = anchor_patch_from_c(patch.anchor, &out->anchor); rc != 0) {
    return rc;
  }
  return 0;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

extern "C" fm_status_t fm_get_image_info(const uint8_t* bytes, size_t len, fm_image_info_t* out) {
  clear_last_error();
  if (bytes == nullptr || out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  ASSIGN_OR_RETURN_WITH(auto info, formulon::probe_image(bytes, len), set_last_error);
  fill_image_info(info, out);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_drawing_object_count(const fm_workbook_t* wb, size_t sheet_index,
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
  ASSIGN_OR_RETURN_WITH(auto objects, formulon::list_drawing_objects(wb->workbook(), sheet_index), set_last_error);
  *out_count = objects.size();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_drawing_object_at(const fm_workbook_t* wb, size_t sheet_index, size_t idx,
                                                      fm_drawing_object_info_t* out) {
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
  ASSIGN_OR_RETURN_WITH(const std::vector<formulon::DrawingObject> list,
                        formulon::list_drawing_objects(wb->workbook(), sheet_index), set_last_error);
  if (auto rc = check_index(idx, list.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::DrawingObject& obj = list[idx];
  TextStore& store = fresh_read_scratch(wb);
  reset_record(out);
  out->object_id = obj.object_id;
  out->kind = static_cast<int32_t>(obj.kind);
  out->hidden = obj.hidden ? 1 : 0;
  fill_drawing_anchor(wb->workbook(), sheet_index, obj, &out->anchor);
  out->name = store_cstr(store, obj.name);
  out->description = store_cstr(store, obj.descr);
  out->media_path = obj.kind == formulon::DrawingObjectKind::kPicture ? store_cstr(store, obj.media_path) : nullptr;
  return 0;
}

extern "C" fm_status_t fm_sheet_get_drawing_object(const fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                                   int32_t* out_present, fm_drawing_object_info_t* out) {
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
  ASSIGN_OR_RETURN_WITH(const std::vector<formulon::DrawingObject> list,
                        formulon::list_drawing_objects(wb->workbook(), sheet_index), set_last_error);
  for (size_t i = 0; i < list.size(); ++i) {
    if (list[i].object_id == object_id) {
      *out_present = 1;
      return fm_sheet_get_drawing_object_at(wb, sheet_index, i, out);
    }
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_picture(const fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                            int32_t* out_present, const uint8_t** out_bytes, size_t* out_len,
                                            fm_image_info_t* out_info) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out_bytes == nullptr || out_len == nullptr || out_info == nullptr) {
    return null_argument(out_present == nullptr ? "out_present"
                         : out_bytes == nullptr ? "out_bytes"
                         : out_len == nullptr   ? "out_len"
                                                : "out_info");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out_info); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_bytes = nullptr;
  *out_len = 0;
  reset_record(out_info);
  ASSIGN_OR_RETURN_WITH(auto objects, formulon::list_drawing_objects(wb->workbook(), sheet_index), set_last_error);
  for (const formulon::DrawingObject& obj : objects) {
    if (obj.object_id != object_id || obj.kind != formulon::DrawingObjectKind::kPicture) {
      continue;
    }
    const formulon::PassthroughPart* media = formulon::io::ooxml::find_passthrough_part(wb->workbook(), obj.media_path);
    if (media == nullptr) {
      break;
    }
    ASSIGN_OR_RETURN_WITH(auto info, formulon::probe_image(media->bytes.data(), media->bytes.size()), set_last_error);
    *out_bytes = media->bytes.data();
    *out_len = media->bytes.size();
    fill_image_info(info, out_info);
    *out_present = 1;
    return 0;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_picture_info(const fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                                 int32_t* out_present, fm_picture_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  ASSIGN_OR_RETURN_WITH(auto transform, formulon::get_picture_transform(wb->workbook(), sheet_index, object_id),
                        set_last_error);
  if (transform) {
    out->object_id = object_id;
    out->rotation_deg = formulon::c_api::parts::rotation_deg_from_units(transform->rotation);
    out->flip_h = transform->flip_h ? 1 : 0;
    out->flip_v = transform->flip_v ? 1 : 0;
    *out_present = 1;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_update_picture(fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                               const fm_drawing_patch_t* common, const fm_picture_patch_t* picture) {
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
  formulon::PictureTransformPatch picture_model;
  if (picture != nullptr) {
    if (auto rc = check_record_size(*picture); rc != 0) {
      return rc;
    }
    if (auto rc = check_patch_ops({{picture->rotation_deg_op, "rotation_deg", false},
                                   {picture->flip_h_op, "flip_h", false},
                                   {picture->flip_v_op, "flip_v", false}});
        rc != 0) {
      return rc;
    }
    if (picture->rotation_deg_op == FM_PATCH_OP_SET) {
      std::int32_t units = 0;
      if (auto rc = formulon::c_api::parts::rotation_units_from_deg(picture->rotation_deg, "rotation_deg", &units);
          rc != 0) {
        return rc;
      }
      picture_model.rotation = units;
    }
    if (picture->flip_h_op == FM_PATCH_OP_SET) {
      if (auto rc = check_flag(picture->flip_h, "flip_h"); rc != 0) {
        return rc;
      }
      picture_model.flip_h = picture->flip_h != 0;
    }
    if (picture->flip_v_op == FM_PATCH_OP_SET) {
      if (auto rc = check_flag(picture->flip_v, "flip_v"); rc != 0) {
        return rc;
      }
      picture_model.flip_v = picture->flip_v != 0;
    }
  }
  return finish_status(formulon::update_picture(wb->workbook(), sheet_index, object_id,
                                                common != nullptr ? &common_model : nullptr,
                                                picture != nullptr ? &picture_model : nullptr));
}

namespace {

// Publishes `found` through the handle's shared cell-picture scratch.
void fill_cell_picture(const fm_workbook_t* wb, formulon::CellPicture&& found, int32_t* out_present,
                       fm_cell_picture_t* out) {
  wb->cell_picture_scratch = std::move(found);
  const formulon::CellPicture& picture = *wb->cell_picture_scratch;
  out->bytes = picture.bytes.data();
  out->len = static_cast<std::uint64_t>(picture.bytes.size());
  out->alt_text = picture.alt_text ? picture.alt_text->c_str() : nullptr;
  out->format = static_cast<int32_t>(picture.format);
  out->width_px = picture.width;
  out->height_px = picture.height;
  *out_present = 1;
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_cell_picture(const fm_workbook_t* wb, size_t sheet_index, uint32_t row,
                                                 uint32_t col, int32_t* out_present, fm_cell_picture_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument(out_present == nullptr ? "out_present" : "out");
  }
  *out_present = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  std::optional<formulon::CellPicture> found = wb->workbook().cell_picture(sheet_index, row, col);
  if (found) {
    fill_cell_picture(wb, std::move(*found), out_present, out);
  }
  return 0;
}

extern "C" fm_status_t fm_workbook_get_cell_picture(const fm_workbook_t* wb, uint32_t picture_id, int32_t* out_present,
                                                    fm_cell_picture_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument(out_present == nullptr ? "out_present" : "out");
  }
  *out_present = 0;
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  std::optional<formulon::CellPicture> found = wb->workbook().picture_by_id(picture_id);
  if (found) {
    fill_cell_picture(wb, std::move(*found), out_present, out);
  }
  return 0;
}

static fm_status_t apply_set_cell_picture(fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                          std::uint32_t col, const fm_cell_picture_t* picture) {
  if (picture == nullptr) {
    return finish_status(wb->workbook().clear_cell_picture(sheet_index, row, col));
  }
  std::optional<std::string_view> alt_text;
  if (picture->alt_text != nullptr) {
    alt_text = std::string_view(picture->alt_text);
  }
  return finish_status(wb->workbook().set_cell_picture(sheet_index, row, col, picture->bytes,
                                                       static_cast<std::size_t>(picture->len), alt_text));
}

extern "C" fm_status_t fm_sheet_set_cell_picture(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                                 const fm_cell_picture_t* picture) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (picture != nullptr) {
    if (auto rc = check_record_size(*picture); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  if (picture != nullptr) {
    if (picture->bytes == nullptr) {
      return null_field("picture.bytes");
    }
    // A length past the address space is over the engine's ceiling whatever the platform's `size_t` holds.
    if (picture->len > std::numeric_limits<std::size_t>::max()) {
      return set_binding_error(formulon::FormulonErrorCode::kSecurityResourceLimit, "picture.len is too large");
    }
    if (auto rc = check_utf8({picture->alt_text}); rc != 0) {
      return rc;
    }
    RETURN_IF_ERROR_WITH(wb->workbook().check_set_cell_picture(sheet_index, row, col, picture->bytes,
                                                               static_cast<std::size_t>(picture->len)),
                         set_last_error);
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_cell_picture(wb, sheet_index, row, col, picture);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_sheet_add_picture(fm_workbook_t* wb, size_t sheet_index, const uint8_t* bytes, size_t len,
                                            const fm_drawing_placement_spec_t* opts, uint32_t* out_object_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {bytes, opts, out_object_id}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*opts); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({opts->name, opts->description}); rc != 0) {
    return rc;
  }
  if (auto rc = check_placement_name(*opts, "opts"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(opts->hidden, "opts.hidden"); rc != 0) {
    return rc;
  }
  AnchorPlan plan;
  if (auto rc = plan_add_anchor(wb->workbook(), sheet_index, opts->anchor, "opts.anchor",
                                formulon::AnchorKind::kOneCell, false, &plan);
      rc != 0) {
    return rc;
  }
  formulon::ImageInsertOptions model;
  model.name = text_or_empty(opts->name);
  model.descr = text_or_empty(opts->description);
  model.anchor_kind = plan.kind;
  model.edit_as = plan.edit_as;
  model.row = plan.from.row;
  model.col = plan.from.col;
  model.row_off = plan.from.row_off;
  model.col_off = plan.from.col_off;
  model.width_emu = plan.cx;
  model.height_emu = plan.cy;
  ASSIGN_OR_RETURN_WITH(auto id, formulon::insert_image(wb->workbook(), sheet_index, bytes, len, model),
                        set_last_error);
  *out_object_id = id;
  return formulon::c_api::parts::apply_placement_extras(wb->workbook(), sheet_index, id, *opts, false);
}

extern "C" fm_status_t fm_sheet_remove_drawing(fm_workbook_t* wb, size_t sheet_index, uint32_t object_id) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_remove_drawing(sheet_index, object_id)); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(formulon::remove_drawing(wb->workbook(), sheet_index, object_id));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_sheet_update_drawing(fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                               const fm_drawing_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  formulon::DrawingCommonPatch model;
  if (auto rc = drawing_patch_from_c(*patch, &model); rc != 0) {
    return rc;
  }
  return finish_status(formulon::update_drawing(wb->workbook(), sheet_index, object_id, model));
}

extern "C" fm_status_t fm_sheet_set_drawing_z_order(fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                                    size_t z_order_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  return finish_status(formulon::set_drawing_z_order(wb->workbook(), sheet_index, object_id,
                                                     formulon::c_api::parts::saturate_index(z_order_index)));
}

extern "C" fm_status_t fm_sheet_snapshot_drawing(const fm_workbook_t* wb, size_t sheet_index, uint32_t object_id,
                                                 uint8_t** out_bytes, size_t* out_len) {
  clear_last_error();
  if (out_bytes != nullptr) {
    *out_bytes = nullptr;
  }
  if (out_len != nullptr) {
    *out_len = 0;
  }
  if (auto rc = check_wb_pointers(wb, {out_bytes, out_len}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  ASSIGN_OR_RETURN_WITH(const std::vector<std::uint8_t> bytes,
                        formulon::snapshot_drawing(wb->workbook(), sheet_index, object_id), set_last_error);
  copy_owned_bytes(bytes, out_bytes, out_len);
  return 0;
}

extern "C" fm_status_t fm_sheet_restore_drawing(fm_workbook_t* wb, size_t sheet_index, const uint8_t* bytes, size_t len,
                                                uint32_t flags, uint32_t* out_object_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {bytes, out_object_id}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  ASSIGN_OR_RETURN_WITH(auto id, formulon::restore_drawing(wb->workbook(), sheet_index, bytes, len, flags),
                        set_last_error);
  *out_object_id = id;
  return 0;
}
