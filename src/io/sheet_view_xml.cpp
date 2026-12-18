#include "io/sheet_view_xml.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <string>
#include <string_view>

#include "io/sqref_text.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {

void read_sheet_view_element(const pugi::xml_node& sheet_view, SheetView& view) {
  if (sheet_view.attribute("zoomScale")) {
    const std::uint32_t raw = attr_u32(sheet_view, "zoomScale", 0U);
    if (raw >= SheetView::kMinZoomScale && raw <= SheetView::kMaxZoomScale) {
      view.zoom_scale = raw;
    }
  }
  // Display attributes: an absent one takes its own schema default, which is
  // true for most of them, rather than a blanket false.
  for (const SheetViewFlag& flag : kSheetViewFlags) {
    view.*flag.member = read_xsd_bool(sheet_view, flag.attr, flag.default_value);
  }
  view.color_id = attr_u32(sheet_view, "colorId", SheetView::kDefaultColorId);
  // A scale outside the usable zoom band reads as 0, which stands for absent.
  const auto read_zoom = [&](const char* name) {
    const std::uint32_t raw = attr_u32(sheet_view, name, 0U);
    return raw >= SheetView::kMinZoomScale && raw <= SheetView::kMaxZoomScale ? raw : 0U;
  };
  view.zoom_scale_normal = read_zoom("zoomScaleNormal");
  view.zoom_scale_sheet_layout_view = read_zoom("zoomScaleSheetLayoutView");
  view.zoom_scale_page_layout_view = read_zoom("zoomScalePageLayoutView");
  // Excel opens any other `view` value, "Normal" and "" included, as normal,
  // which the model keeps empty.
  const std::string_view mode = attr_str(sheet_view, "view");
  if (mode == "pageBreakPreview" || mode == "pageLayout") {
    view.view_mode.assign(mode);
  }
  view.top_left_cell = attr_str(sheet_view, "topLeftCell");
  if (std::uint32_t row = 0, col = 0; a1::parse_a1_ref(view.top_left_cell, &row, &col)) {
    view.top_left_cell = a1::encode_a1(row, col);
  }
  for (pugi::xml_node sel = sheet_view.child("selection"); sel; sel = sel.next_sibling("selection")) {
    const std::string_view pane_name = attr_str(sel, "pane");
    view.selections.push_back(SheetSelection{pane_name.empty() ? std::string("topLeft") : std::string(pane_name),
                                             std::string(attr_str(sel, "activeCell")),
                                             std::string(attr_str(sel, "sqref")), attr_u32(sel, "activeCellId", 0U)});
  }
  // Excel keeps no `<pivotSelection>` in either format, so it is not read.
  if (pugi::xml_node ext = sheet_view.child("extLst"); ext) {
    append_raw_xml(view.tail_xml, ext);
  }
  pugi::xml_node pane = sheet_view.child("pane");
  if (pane) {
    // `ST_PaneState` has three values; two of them freeze. `frozenSplit`
    // is a frozen pane that also remembers a movable split position, so
    // its xSplit/ySplit bind the frozen extent exactly like `frozen`.
    const std::string_view state = attr_str(pane, "state");
    if (state == "frozen" || state == "frozenSplit") {
      const std::int32_t y = attr_i32(pane, "ySplit", 0);
      const std::int32_t x = attr_i32(pane, "xSplit", 0);
      if (y > 0) {
        view.freeze_rows = static_cast<std::uint32_t>(y);
      }
      if (x > 0) {
        view.freeze_cols = static_cast<std::uint32_t>(x);
      }
      view.frozen_split = state == "frozenSplit";
    } else if (state.empty() || state == "split") {
      const double y = attr_f64(pane, "ySplit", 0.0);
      const double x = attr_f64(pane, "xSplit", 0.0);
      view.split_y = std::isfinite(y) && y > 0.0 ? y : 0.0;
      view.split_x = std::isfinite(x) && x > 0.0 ? x : 0.0;
    }
    if (view.divides_rows() || view.divides_cols()) {
      view.pane_top_left_cell = attr_str(pane, "topLeftCell");
      // An absent `activePane` is the schema default, `topLeft`.
      const std::string_view active = attr_str(pane, "activePane");
      view.active_pane = active.empty() ? std::string("topLeft") : std::string(active);
    } else {
      view.frozen_split = false;
    }
  }
}

std::string build_pane_and_selections_xml(const SheetView& view, bool listed_only) {
  std::string children;
  if (view.divides_rows() || view.divides_cols()) {
    children.append("<pane");
    if (view.is_frozen()) {
      if (view.freeze_cols != 0U) {
        append_xml_attr_uint(children, "xSplit", view.freeze_cols);
      }
      if (view.freeze_rows != 0U) {
        append_xml_attr_uint(children, "ySplit", view.freeze_rows);
      }
    } else {
      if (view.split_x > 0.0) {
        append_xml_attr_number(children, "xSplit", view.split_x);
      }
      if (view.split_y > 0.0) {
        append_xml_attr_number(children, "ySplit", view.split_y);
      }
    }
    std::uint32_t pane_row = 0;
    std::uint32_t pane_col = 0;
    pane_origin(view, &pane_row, &pane_col);
    append_xml_attr(children, "topLeftCell", a1::encode_a1(pane_row, pane_col));
    // `topLeft` is the schema default, which Excel leaves unspelled.
    if (view.effective_active_pane() != "topLeft") {
      append_xml_attr(children, "activePane", view.effective_active_pane());
    }
    if (view.is_frozen()) {
      append_xml_attr(children, "state", view.frozen_split ? "frozenSplit" : "frozen");
    }
    children.append("/>");
  }
  // Excel omits an A1 active cell, an A1 sqref, and a top-left selection that is both.
  for (const ResolvedSelection& selection : resolve_view_selections(view)) {
    if (listed_only && std::none_of(view.selections.begin(), view.selections.end(), [&](const SheetSelection& s) {
          return SheetView::pane_key(s.pane) == selection.pane;
        })) {
      continue;
    }
    const bool a1_active = selection.active_row == 0U && selection.active_col == 0U;
    const bool a1_ranges = selection.ranges.size() == 1U && selection.ranges.front() == MergeRange{};
    if (selection.pane == "topLeft" && a1_active && a1_ranges) {
      continue;
    }
    children.append("<selection");
    if (selection.pane != "topLeft") {
      append_xml_attr(children, "pane", selection.pane);
    }
    if (!a1_active) {
      append_xml_attr(children, "activeCell", a1::encode_a1(selection.active_row, selection.active_col));
    }
    if (selection.active_cell_id != 0U) {
      append_xml_attr_uint(children, "activeCellId", selection.active_cell_id);
    }
    if (!a1_ranges) {
      append_xml_attr(children, "sqref", format_sqref_text(selection.ranges));
    }
    children.append("/>");
  }
  return children;
}

std::string build_sheet_view_element_xml(const SheetView& view, std::uint32_t workbook_view_id) {
  std::string children = build_pane_and_selections_xml(view, false);
  children.append(view.tail_xml);
  std::string out;
  out.reserve(192);
  out.append("<sheetView");
  // Display attributes precede workbookViewId in Excel's own emission
  // order. Emit each only when it differs from its schema default so a
  // near-default sheet stays compact.
  for (const SheetViewFlag& flag : kSheetViewFlags) {
    if (view.*flag.member != flag.default_value) {
      emit_xsd_bool_attr(out, flag.attr, view.*flag.member);
    }
  }
  if (!view.view_mode.empty()) {
    append_xml_attr(out, "view", view.view_mode);
  }
  if (!view.top_left_cell.empty()) {
    append_xml_attr(out, "topLeftCell", view.top_left_cell);
  }
  if (view.color_id != SheetView::kDefaultColorId) {
    append_xml_attr_uint(out, "colorId", view.color_id);
  }
  append_xml_attr_uint(out, "workbookViewId", workbook_view_id);
  if (view.zoom_scale != SheetView::kDefaultZoomScale) {
    append_xml_attr_uint(out, "zoomScale", view.zoom_scale);
  }
  if (view.zoom_scale_normal != 0U) {
    append_xml_attr_uint(out, "zoomScaleNormal", view.zoom_scale_normal);
  }
  if (view.zoom_scale_sheet_layout_view != 0U) {
    append_xml_attr_uint(out, "zoomScaleSheetLayoutView", view.zoom_scale_sheet_layout_view);
  }
  if (view.zoom_scale_page_layout_view != 0U) {
    append_xml_attr_uint(out, "zoomScalePageLayoutView", view.zoom_scale_page_layout_view);
  }
  if (children.empty()) {
    out.append("/>");
  } else {
    out.push_back('>');
    out.append(children);
    out.append("</sheetView>");
  }
  return out;
}

}  // namespace io
}  // namespace formulon
