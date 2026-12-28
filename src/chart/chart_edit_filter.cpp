#include <cmath>
#include <cstdint>
#include <initializer_list>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "chart/chart_edit_internal.h"
#include "chart/chart_ns.h"
#include "chart/chart_source.h"
#include "chart/chart_template.h"
#include "drawing/drawing_xml.h"
#include "eval/function_registry.h"
#include "io/num_fmt_astral.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "sheet.h"
#include "sheet_rect.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon {
namespace chart_edit {

namespace {

// ---------------------------------------------------------------------------
// References and filters
// ---------------------------------------------------------------------------

/// Replaces `ser`'s `tag` input with a reference to `formula` and an empty cache.
void put_ref(xml_node ser, const char* tag, const std::string& formula, bool multi, bool filtered) {
  drop(ser, local_name(tag));
  const bool name = local_name(tag) == "tx";
  std::string esc;
  io::AppendXmlRawTextEscaped(esc, formula);
  const std::string formula_xml = filtered ? std::string("<c:extLst><c:ext uri=\"") + kUriC15 +
                                                 "\"><c15:formulaRef><c15:sqref>" + esc +
                                                 "</c15:sqref></c15:formulaRef></c:ext></c:extLst>"
                                           : "<c:f>" + esc + "</c:f>";
  std::string x;
  append_source_ref(x, local_name(tag),
                    name    ? ChartRefKind::kStr
                    : multi ? ChartRefKind::kMulti
                            : ChartRefKind::kNum,
                    formula_xml);
  pugi::xml_document frag;
  copy_at(ser, fragment(frag, x), kSerOrder);
}

/// Replaces `ser`'s `tag` input with literal `points`, in the forms Excel writes a typed-in array: the name as one
/// `c:v`; a value input as `c:numLit` (General); a category input as `c:numLit` when every point is a number,
/// else `c:strLit`. `c:ptCount` is one past the highest idx; blank points are left out.
Expected<void, Error> put_literal(xml_node ser, const char* tag, std::vector<ChartValue> points, bool numeric) {
  if (points.empty()) {
    return bad_arg("literal must hold at least one point");
  }
  sort_by_index(points, [](const ChartValue& l, const ChartValue& r) { return l.idx < r.idx; });
  bool all_numbers = true;
  for (std::size_t i = 0; i < points.size(); ++i) {
    if (i > 0 && points[i].idx == points[i - 1].idx) {
      return bad_arg("literal indices must be distinct");
    }
    if (points[i].kind == ChartValue::Kind::kNumber && !std::isfinite(points[i].number)) {
      return bad_arg("literal numbers must be finite");
    }
    all_numbers = all_numbers && points[i].kind != ChartValue::Kind::kText;
  }
  const auto text_of = [](const ChartValue& v) {
    std::string out;
    if (v.kind == ChartValue::Kind::kNumber) {
      io::append_xml_number(out, v.number);
    } else {
      io::AppendOoxmlTextEscaped(out, v.text);
    }
    return out;
  };
  const bool name = local_name(tag) == "tx";
  if (name && (points.size() != 1 || points[0].kind == ChartValue::Kind::kBlank)) {
    return bad_arg("literal must hold exactly one point for a series name");
  }
  if (numeric && !all_numbers) {
    return bad_arg("literal must hold numbers for a value input");
  }
  drop(ser, local_name(tag));
  xml_node holder = ensure(ser, tag, kSerOrder);
  if (name) {
    add_child(holder, "c:v").text().set(text_of(points[0]).c_str());
    return ok();
  }
  xml_node lit = add_child(holder, all_numbers ? "c:numLit" : "c:strLit");
  if (all_numbers) {
    add_child(lit, "c:formatCode").text().set("General");
  }
  const std::uint64_t count = static_cast<std::uint64_t>(points.back().idx) + 1U;
  add_child(lit, "c:ptCount").append_attribute("val").set_value(std::to_string(count).c_str());
  for (const ChartValue& v : points) {
    if (v.kind == ChartValue::Kind::kBlank) {
      continue;
    }
    xml_node pt = add_child(lit, "c:pt");
    pt.append_attribute("idx").set_value(std::to_string(v.idx).c_str());
    if (all_numbers && !v.format_code.empty()) {
      pt.append_attribute("formatCode").set_value(io::xlsx_format_code_text(v.format_code).c_str());
    }
    add_child(pt, "c:v").text().set(text_of(v).c_str());
  }
  return ok();
}

/// Moves a ref's `c:f` into `c15:formulaRef` (a series entering the filtered group).
void hide_ref(xml_node ref) {
  const xml_node f = child_local(ref, "f");
  if (!f) {
    return;
  }
  const std::string text = f.child_value();
  ref.remove_child(f);
  add_child(add_child(c15_ext(ref, true), "c15:formulaRef"), "c15:sqref").text().set(text.c_str());
}

void show_ref(xml_node ref) {
  xml_node ext = c15_ext(ref, false);
  const xml_node fr = child_local(ext, "formulaRef");
  if (!fr) {
    return;
  }
  const std::string text = child_local(fr, "sqref").child_value();
  ext.remove_child(fr);
  prune_ext(ref);
  const xml_node list = child_local(ref, "extLst");
  (list ? add_after(ref, "c:f", list) : add_first(ref, "c:f")).text().set(text.c_str());
}

void each_ref(const xml_node& ser, void (*fn)(xml_node)) {
  for (const char* role : kRoles) {
    if (const xml_node ref = ref_of(child_local(ser, role))) {
      fn(ref);
    }
  }
}

std::string filtered_group_name(std::string_view plot) {
  static const char* const kKinds[][2] = {{"bar", "Bar"},     {"line", "Line"},       {"stock", "Line"},
                                          {"area", "Area"},   {"pie", "Pie"},         {"doughnut", "Pie"},
                                          {"ofPie", "Pie"},   {"scatter", "Scatter"}, {"bubble", "Bubble"},
                                          {"radar", "Radar"}, {"surface", "Surface"}};
  for (const auto& k : kKinds) {
    if (strings::starts_with(plot, k[0])) {
      return std::string("c15:filtered") + k[1] + "Series";
    }
  }
  return "c15:filteredBarSeries";
}

}  // namespace

void drop_empty_group(xml_node plot) {
  xml_node group = filter_group(plot);
  if (!group || io::first_element_child(group)) {
    return;
  }
  xml_node ext = group.parent();
  ext.remove_child(group);
  if (!io::first_element_child(ext)) {
    xml_node list = ext.parent();
    list.remove_child(ext);
    if (!io::first_element_child(list)) {
      plot.remove_child(list);
    }
  }
}

void patch_series_filter(const Chart& c, const std::set<std::uint32_t>& hidden) {
  for (xml_node plot : plots_of(c)) {
    for (xml_node ser : children_local(plot, "ser")) {
      if (hidden.count(val_u(ser, "idx")) == 0) {
        continue;
      }
      xml_node group = filter_group(plot);
      if (!group) {
        xml_node ext = add_child(ensure(plot, "c:extLst", kPlotOrder), "c:ext");
        ext.append_attribute("uri").set_value(kUriC15);
        bind_c15(ext);
        group = add_child(ext, filtered_group_name(local_name(plot)).c_str());
      }
      bind_c15(group);
      xml_node moved = group.append_move(ser);
      retag(moved, "c15:ser");
      each_ref(moved, hide_ref);
    }
    for (xml_node ser : children_local(filter_group(plot), "ser")) {
      if (hidden.count(val_u(ser, "idx")) != 0) {
        continue;
      }
      each_ref(ser, show_ref);
      const std::uint32_t order = val_u(ser, "order");
      xml_node before;
      for (const xml_node& s : children_local(plot, "ser")) {
        if (val_u(s, "order") > order) {
          before = s;
          break;
        }
      }
      if (!before) {
        before = slot(plot, "ser", kPlotOrder);
      }
      retag(before ? plot.insert_move_before(ser, before) : plot.append_move(ser), "c:ser");
    }
    drop_empty_group(plot);
  }
}

Expected<void, Error> patch_category_filter(const Workbook& wb, const Chart& c, const std::set<std::uint32_t>& hidden) {
  struct Cell {
    std::size_t area;
    std::size_t sheet;
    std::uint32_t row;
    std::uint32_t col;
  };
  for (xml_node plot : plots_of(c)) {
    for (xml_node ser : plot_series(plot)) {
      for (const std::string_view role : kRoles) {
        if (role == "tx") {
          continue;  // the series name is not per category
        }
        xml_node ref = ref_of(child_local(ser, role));
        xml_node text = formula_node(ref);
        if (!text) {
          continue;
        }
        xml_node ext = c15_ext(ref, false);
        xml_node full = child_local(child_local(ext, "fullRef"), "sqref");
        const std::string full_text = full ? full.child_value() : text.child_value();
        if (hidden.empty()) {
          if (full) {
            text.text().set(full_text.c_str());
            ext.remove_child(full.parent());
            prune_ext(ref);
          }
          continue;
        }
        ASSIGN_OR_RETURN(ResolvedSource src, resolve_stored_chart_ref(wb, c.host, full_text, eval::default_registry()));
        std::vector<Cell> cells;
        ResourceBudget cell_budget(kMaxRangeExpansionCells, "chart_range_cells");
        for (std::size_t a = 0; a < src.areas.size(); ++a) {
          const SheetRect& r = src.areas[a];
          if (r.top != r.bottom && r.left != r.right) {
            return unsupported("A two-dimensional reference cannot be filtered");
          }
          if (!cell_budget.consume(cell_count(r))) {
            return chart_cell_budget_error(cell_budget.used() + cell_count(r));
          }
          for (std::uint32_t col = r.left; col <= r.right; ++col) {
            for (std::uint32_t row = r.top; row <= r.bottom; ++row) {
              cells.push_back(Cell{a, r.sheet, row, col});
            }
          }
        }
        if (*hidden.rbegin() >= cells.size() || hidden.size() >= cells.size()) {
          return bad_arg("hidden_categories must leave at least one category of the chart");
        }
        std::vector<std::string> runs;
        for (std::size_t i = 0; i < cells.size();) {
          if (hidden.count(static_cast<std::uint32_t>(i)) != 0) {
            ++i;
            continue;
          }
          std::size_t j = i;
          while (j + 1 < cells.size() && hidden.count(static_cast<std::uint32_t>(j + 1)) == 0 &&
                 cells[j + 1].area == cells[i].area) {
            ++j;
          }
          runs.push_back(
              chart_rect_ref(wb.sheet(cells[i].sheet).name(), cells[i].row, cells[i].col, cells[j].row, cells[j].col));
          i = j + 1;
        }
        std::string joined;
        for (const std::string& run : runs) {
          joined += (joined.empty() ? "" : ",") + run;
        }
        text.text().set((runs.size() > 1 ? "(" + joined + ")" : joined).c_str());
        if (!full) {
          ext = c15_ext(ref, true);
          full = add_child(add_first(ext, "c15:fullRef"), "c15:sqref");
          full.text().set(full_text.c_str());
        }
      }
    }
  }
  return ok();
}

std::set<std::uint32_t> filtered_series(const Chart& c) {
  std::set<std::uint32_t> out;
  for (const xml_node& plot : plots_of(c)) {
    for (const xml_node& s : children_local(filter_group(plot), "ser")) {
      out.insert(val_u(s, "idx"));
    }
  }
  return out;
}

// ---------------------------------------------------------------------------
// Patches (shared by the edits and `preview_chart_data`)
// ---------------------------------------------------------------------------

Expected<void, Error> patch_series(const Workbook& wb, const Chart& c, xml_node plot, xml_node ser,
                                   const ChartSeriesPatch& p, bool* refs) {
  const std::string_view pl = local_name(plot);
  const bool xy = pl == "scatterChart" || pl == "bubbleChart";
  struct Field {
    const std::optional<ChartSeriesSource>* source;
    const char* tag;
    bool required;  // A value input: it cannot be removed, and a literal holds numbers.
    bool allowed;
    bool categories;  // A category input: a 2-D source is a multi-level reference.
  };
  const Field fields[] = {
      {&p.name, "c:tx", false, true, false}, {&p.cat, "c:cat", false, !xy, true},
      {&p.val, "c:val", true, !xy, false},   {&p.x, "c:xVal", false, xy, true},
      {&p.y, "c:yVal", true, xy, false},     {&p.size, "c:bubbleSize", true, pl == "bubbleChart", false}};
  for (const Field& f : fields) {
    if (!f.source->has_value()) {
      continue;
    }
    if (c.pivot()) {
      return unsupported("A pivot chart's series follow its pivot table");
    }
    if (!f.allowed) {
      return bad_arg("The plot has no such series input");
    }
    *refs = true;
    const ChartSeriesSource& source = **f.source;
    switch (source.kind) {
      case ChartDataSource::Kind::kNone:
        if (f.required) {
          return bad_arg("values must be set for a series (y for a scatter plot)");
        }
        drop(ser, local_name(f.tag));
        break;
      case ChartDataSource::Kind::kLiteral:
        RETURN_IF_ERROR(put_literal(ser, f.tag, source.literal, f.required));
        break;
      case ChartDataSource::Kind::kRef: {
        if (source.formula.empty()) {
          return bad_arg("formula must not be empty for a reference source");
        }
        ASSIGN_OR_RETURN(ResolvedSource src,
                         resolve_chart_source(wb, c.host, source.formula, eval::default_registry()));
        const bool multi = f.categories && src.areas.size() == 1 && src.areas[0].top != src.areas[0].bottom &&
                           src.areas[0].left != src.areas[0].right;
        put_ref(ser, f.tag, chart_ref_storage(wb, c.host, source.formula, eval::default_registry()), multi,
                ser.parent() != plot);
        break;
      }
    }
  }
  if (p.marker.is_set() && !has_markers(plot)) {
    return bad_arg("marker needs a line, stock, scatter or radar plot");
  }
  if (p.smooth.has_value() && !has_smooth(plot)) {
    return bad_arg("smooth needs a line, stock or scatter plot");
  }
  if (p.labels.is_set() && is_surface(plot)) {
    return bad_arg("labels need a plot other than surface");
  }
  RETURN_IF_ERROR(apply_shape(ser, kSerOrder, marker_filled(plot) ? ChartFillPatch{} : p.fill, p.line));
  const chart_xml_detail::ColorEnv env{wb, child_local(c.root(), "clrMapOvr")};
  ASSIGN_OR_RETURN(const bool marked, apply_marker(env, ser, kSerOrder, p.marker));
  if (marked) {
    Palette palette;
    load_palette(wb, c.path, palette);
    settle_marker(ser, ser, palette);
  }
  if (p.smooth.has_value()) {
    put_val(ser, "c:smooth", kSerOrder, xsd_bool_text(*p.smooth));
  }
  return apply_labels(env, ser, is_pie(plot), c.lang(), p.labels);
}

xml_node insert_point(xml_node ser, const xml_node& src, std::uint32_t idx) {
  for (const xml_node& d : children_local(ser, "dPt")) {
    if (val_u(d, "idx") > idx) {
      return copy_before(ser, src, d);
    }
  }
  return copy_at(ser, src, kSerOrder);
}

xml_node find_point(const xml_node& ser, std::uint32_t idx) {
  for (const xml_node& d : children_local(ser, "dPt")) {
    if (val_u(d, "idx") == idx) {
      return d;
    }
  }
  return {};
}

Expected<void, Error> vary_bar(xml_node plot, bool on, const Palette& palette) {
  if (on) {
    for (const xml_node& ser : plot_series(plot)) {
      if (point_count(ser) > Sheet::kMaxRows) {
        return chart_point_limit_error(point_count(ser));
      }
    }
  }
  for (xml_node ser : plot_series(plot)) {
    if (on) {
      drop(ser, "spPr");
      const std::uint32_t n = point_count(ser);
      const std::vector<xml_node> original_points = children_local(ser, "dPt");
      std::vector<std::uint32_t> original_indices;
      original_indices.reserve(original_points.size());
      std::unordered_set<std::uint32_t> existing_ids;
      existing_ids.reserve(original_points.size());
      for (const xml_node& point : original_points) {
        const std::uint32_t idx = val_u(point, "idx");
        original_indices.push_back(idx);
        existing_ids.insert(idx);
      }
      const xml_node later_schema_slot = slot(ser, "dPt", kSerOrder);
      std::size_t next_original = 0;
      for (std::uint32_t p = 0; p < n; ++p) {
        if (existing_ids.find(p) != existing_ids.end()) {
          continue;
        }
        while (next_original < original_points.size() && original_indices[next_original] <= p) {
          ++next_original;
        }
        pugi::xml_document frag;
        const xml_node point = fragment(frag, data_point_xml(p, std::optional<std::string_view>("0"),
                                                             accent_sppr(palette.colors.document_element(), p)));
        if (next_original < original_points.size()) {
          copy_before(ser, point, original_points[next_original]);
        } else if (later_schema_slot) {
          copy_before(ser, point, later_schema_slot);
        } else {
          copy_child(ser, point);
        }
      }
      continue;
    }
    for (const xml_node& d : children_local(ser, "dPt")) {
      const std::string_view clr =
          child_local(child_local(child_local(d, "spPr"), "solidFill"), "schemeClr").attribute("val").value();
      if (strings::starts_with(clr, "accent")) {
        ser.remove_child(d);
      }
    }
    if (!child_local(ser, "spPr")) {
      pugi::xml_document frag;
      copy_at(ser, fragment(frag, accent_sppr(palette.colors.document_element(), val_u(ser, "idx"))), kSerOrder);
    }
  }
  return {};
}

namespace {

void patch_na_as_blank(xml_node chart, const ChartPatchField<bool>& field) {
  if (field.is_keep()) {
    return;
  }
  xml_node ext_list = child_local(chart, "extLst");
  xml_node ext = ext_list ? find_ext(ext_list, chart_ns::kUriDataDisplayOptions16) : xml_node();
  if (field.is_set() && field.value) {
    if (ext) {
      if (xml_node flag = child_local(child_local(ext, "dataDisplayOptions16"), "dispNaAsBlank")) {
        io::set_attr(flag, "val", "1");
        return;
      }
      ext_list.remove_child(ext);
    }
    pugi::xml_document frag;
    copy_child(ensure(chart, "c:extLst", kChartOrder), fragment(frag, chart_ns::data_display_ext_xml()));
    return;
  }
  if (ext) {
    ext_list.remove_child(ext);
    if (!io::first_element_child(ext_list)) {
      chart.remove_child(ext_list);
    }
  }
}

}  // namespace

Expected<void, Error> patch_display(const Chart& c, const ChartDisplayPatch& patch) {
  xml_node chart = c.chart();
  RETURN_IF_ERROR(apply_shape(c.root(), kSpaceOrder, patch.chart_area.fill, patch.chart_area.line));
  RETURN_IF_ERROR(
      apply_shape(child_local(chart, "plotArea"), kPlotAreaOrder, patch.plot_area.fill, patch.plot_area.line));
  if (!patch.blanks_as.is_keep()) {
    const int b = static_cast<int>(patch.blanks_as.value);
    if (patch.blanks_as.is_set() && chart_token_valid(kChartBlanksTokens, b, 1)) {
      put_val(chart, "c:dispBlanksAs", kChartOrder, kChartBlanksTokens[b]);
    } else {
      drop(chart, "dispBlanksAs");
    }
  }
  if (!patch.plot_vis_only.is_keep()) {
    if (patch.plot_vis_only.is_clear()) {
      drop(chart, "plotVisOnly");
    } else {
      put_val(chart, "c:plotVisOnly", kChartOrder, xsd_bool_text(patch.plot_vis_only.value));
    }
  }
  patch_na_as_blank(chart, patch.na_as_blank);
  if (!patch.style.is_keep()) {
    xml_node root = c.root();
    bool kept_pair = false;
    for (xml_node alt : children_local(root, "AlternateContent")) {
      xml_node choice = child_local(child_local(alt, "Choice"), "style");
      if (!choice) {
        continue;
      }
      if (!patch.style.is_set()) {
        root.remove_child(alt);
        continue;
      }
      // Keep the 2010 style pair: the Choice holds 100 + n, the Fallback n.
      choice.attribute("val").set_value(std::to_string(kC14StyleBase + patch.style.value).c_str());
      if (xml_node fallback = child_local(child_local(alt, "Fallback"), "style")) {
        fallback.attribute("val").set_value(std::to_string(patch.style.value).c_str());
      }
      kept_pair = true;
    }
    if (!kept_pair) {
      drop(root, "style");
      if (patch.style.is_set()) {
        put_val(root, "c:style", kSpaceOrder, std::to_string(patch.style.value));
      }
    }
  }
  return ok();
}

}  // namespace chart_edit
}  // namespace formulon
