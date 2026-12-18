#include <algorithm>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "chart/chart_cache.h"
#include "chart/chart_edit_internal.h"
#include "chart/chart_ns.h"
#include "chart/chart_ref.h"
#include "chart/chart_source.h"
#include "chart/chart_template.h"
#include "chart/chart_xml.h"
#include "drawing/drawing_xml.h"
#include "eval/function_registry.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_defs.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace chart_edit {

// ---------------------------------------------------------------------------
// DOM helpers
// ---------------------------------------------------------------------------

int rank(Order order, std::string_view name) {
  for (int i = 0; order[i] != nullptr; ++i) {
    if (name == order[i]) {
      return i;
    }
  }
  return -1;
}

xml_node slot(const xml_node& parent, std::string_view name, Order order) {
  const int r = rank(order, name);
  for (xml_node c = parent.first_child(); c; c = c.next_sibling()) {
    if (c.type() == pugi::node_element && rank(order, local_name(c)) > r) {
      return c;
    }
  }
  return {};
}

namespace {

const char* house_uri(std::string_view house) {
  return house == "c" ? kNsC : house == "a" ? kNsA : house == "c15" ? kNsC15 : nullptr;
}

const char* house_of(std::string_view uri) {
  return uri == kNsC ? "c" : uri == kNsA ? "a" : uri == kNsC15 ? "c15" : nullptr;
}

/// The prefix (with its colon) that spells `house` at `scope`; unset where nothing binds it and `scope` lies in a
/// scratch fragment, which declares nothing.
std::optional<std::string> resolved_prefix(xml_node scope, std::string_view house) {
  const std::string_view uri = house_uri(house);
  if (const auto bound = io::bound_prefix(scope, uri)) {
    return bound;
  }
  if (uri == kNsC15 || !io::bound_prefix(scope, kNsC)) {
    return std::nullopt;
  }
  return io::prefix_for(scope, uri, house);
}

/// Respells the house-namespace names of `copy`, a fresh copy of `src`, with the prefixes bound where it now sits.
void adopt_names(xml_node copy, xml_node src) {
  if (copy.type() == pugi::node_element) {
    const std::string_view prefix = io::qname_prefix(copy.name());
    std::string_view uri = io::find_namespace_binding(src, prefix);
    if (uri.empty() && !prefix.empty()) {
      const char* house = house_uri(prefix);
      uri = house != nullptr ? house : std::string_view();
    }
    if (const char* house = house_of(uri)) {
      const std::optional<std::string> want = resolved_prefix(copy, house);
      if (want && *want != io::qname_prefix_colon(copy.name())) {
        copy.set_name((*want + std::string(local_name(copy))).c_str());
      }
    }
  }
  xml_node s = src.first_child();
  for (xml_node d = copy.first_child(); d && s; d = d.next_sibling(), s = s.next_sibling()) {
    adopt_names(d, s);
  }
}

}  // namespace

std::string prefix_at(xml_node scope, std::string_view house) {
  if (house_uri(house) == nullptr) {
    return std::string(house) + ":";
  }
  return resolved_prefix(scope, house).value_or(std::string(house) + ":");
}

std::string spell(xml_node scope, std::string_view qname) {
  const std::string_view prefix = io::qname_prefix(qname);
  if (house_uri(prefix) == nullptr) {
    return std::string(qname);
  }
  return prefix_at(scope, prefix) + std::string(qname.substr(prefix.size() + 1U));
}

xml_node add_child(xml_node parent, const char* qname) {
  return parent.append_child(spell(parent, qname).c_str());
}

xml_node add_first(xml_node parent, const char* qname) {
  return parent.prepend_child(spell(parent, qname).c_str());
}

xml_node add_before(xml_node parent, const char* qname, const xml_node& before) {
  return parent.insert_child_before(spell(parent, qname).c_str(), before);
}

xml_node add_after(xml_node parent, const char* qname, const xml_node& after) {
  return parent.insert_child_after(spell(parent, qname).c_str(), after);
}

void retag(xml_node node, const char* qname) {
  node.set_name(spell(node.parent(), qname).c_str());
}

xml_node copy_child(xml_node parent, const xml_node& src) {
  xml_node node = parent.append_copy(src);
  adopt_names(node, src);
  return node;
}

xml_node copy_before(xml_node parent, const xml_node& src, const xml_node& before) {
  xml_node node = parent.insert_copy_before(src, before);
  adopt_names(node, src);
  return node;
}

xml_node copy_after(xml_node parent, const xml_node& src, const xml_node& after) {
  xml_node node = parent.insert_copy_after(src, after);
  adopt_names(node, src);
  return node;
}

xml_node copy_at(xml_node parent, const xml_node& src, Order order, const char* qname) {
  xml_node node = copy_child(parent, src);
  if (qname != nullptr) {
    retag(node, qname);
  }
  const xml_node before = slot(parent, local_name(node), order);
  return before ? parent.insert_move_before(node, before) : node;
}

std::string bind_c15(xml_node node) {
  if (const auto bound = io::bound_prefix(node, kNsC15)) {
    return *bound;
  }
  std::string prefix = "c15";
  for (std::size_t n = 1;; ++n) {
    const std::string declaration = "xmlns:" + prefix;
    bool taken = false;
    for (xml_node scope = node; scope && !taken; scope = scope.parent()) {
      taken = static_cast<bool>(scope.attribute(declaration.c_str()));
    }
    if (!taken) {
      node.append_attribute(declaration.c_str()).set_value(kNsC15);
      return prefix + ":";
    }
    prefix = "c15" + std::to_string(n);
  }
}

// ---------------------------------------------------------------------------
// The chart being read or edited
// ---------------------------------------------------------------------------

Expected<void, Error> open_chart(const Workbook& wb, std::size_t sheet, std::uint32_t object_id, Chart& c) {
  ASSIGN_OR_RETURN(std::vector<ChartPartRef> parts, list_chart_parts(wb, sheet));
  const auto it =
      std::find_if(parts.begin(), parts.end(), [&](const ChartPartRef& p) { return p.object_id == object_id; });
  if (it == parts.end()) {
    return no_such("No chart with that id");
  }
  const PassthroughPart* part = it->part_path.empty() ? nullptr : io::ooxml::find_passthrough_part(wb, it->part_path);
  if (part == nullptr) {
    return unparseable("Chart part is missing");
  }
  RETURN_IF_ERROR(parse_chart_part(part->bytes, c.doc));
  c.path = it->part_path;
  c.chartex = it->is_chartex || static_cast<bool>(child_local(c.root(), "chartData"));
  c.host = chart_host_sheet(sheet, wb.sheet(sheet).is_opaque_ooxml_sheet());
  return ok();
}

Expected<void, Error> open_edit(const Workbook& wb, std::size_t sheet, std::uint32_t object_id, Chart& c,
                                bool series_op) {
  RETURN_IF_ERROR(open_chart(wb, sheet, object_id, c));
  const auto& rels = wb.sheet(sheet).unknown_relationships();
  if (std::any_of(rels.begin(), rels.end(), [](const UnknownRelationship& r) { return r.type == io::kRelDrawing; })) {
    return make_error(FormulonErrorCode::kIoDrawingUnparseable, "A chart retained from xlsb is not editable");
  }
  if (c.chartex) {
    return unsupported("Chartex charts are not editable");
  }
  if (series_op && c.pivot()) {
    return unsupported("A pivot chart's series follow its pivot table");
  }
  c.before = io::raw_xml(c.root());
  return ok();
}

Expected<void, Error> commit(Workbook& wb, Chart& c, bool refresh) {
  xml_node root = c.root();
  if (io::raw_xml(root) == c.before) {
    return ok();
  }
  // Excel's save stores every resolvable A1-area reference qualified and absolute; an unqualified one stays as is.
  for (xml_node site : chart_ref::enumerate_sites(c.doc)) {
    const std::string stored = chart_ref_storage(wb, kChartNoHostSheet, site.child_value(), eval::default_registry());
    if (stored != site.child_value()) {
      site.text().set(stored.c_str());
    }
  }
  if (refresh) {
    refresh_chart_caches(wb, c.host, c.doc);
  }
  return io::ooxml::store_part_dom(wb, c.path, c.doc);
}

std::vector<xml_node> plots_of(const Chart& c) {
  std::vector<xml_node> out;
  for (xml_node n = c.area().first_child(); n; n = n.next_sibling()) {
    if (is_plot(n)) {
      out.push_back(n);
    }
  }
  return out;
}

int kind_of(const xml_node& plot) {
  const std::string_view name = local_name(plot);
  if (name == kChartInsertPlotTokens[static_cast<int>(ChartInsertKind::kColumn)]) {
    return std::string_view(child_local(plot, "barDir").attribute("val").value()) == "bar"
               ? static_cast<int>(ChartInsertKind::kBar)
               : static_cast<int>(ChartInsertKind::kColumn);
  }
  return chart_token_index(kChartInsertPlotTokens, std::size(kChartInsertPlotTokens), name,
                           static_cast<std::size_t>(ChartInsertKind::kLine));
}

xml_node filter_group(const xml_node& plot) {
  for (const xml_node& ext : children_local(child_local(plot, "extLst"), "ext")) {
    for (xml_node g = ext.first_child(); g; g = g.next_sibling()) {
      if (is_filtered_series_group(g)) {
        return g;
      }
    }
  }
  return {};
}

Expected<xml_node, Error> series_at(const xml_node& plot, std::uint32_t idx) {
  for (const xml_node& s : plot_series(plot)) {
    if (val_u(s, "idx") == idx) {
      return s;
    }
  }
  return no_such("No series with that idx");
}

xml_node find_ext(const xml_node& ext_list, std::string_view uri) {
  for (const xml_node& ext : children_local(ext_list, "ext")) {
    if (std::string_view(ext.attribute("uri").value()) == uri) {
      return ext;
    }
  }
  return {};
}

xml_node c15_ext(xml_node ref, bool create) {
  xml_node list = child_local(ref, "extLst");
  if (xml_node ext = find_ext(list, kUriC15)) {
    if (create) {
      bind_c15(ext);
    }
    return ext;
  }
  if (!create) {
    return {};
  }
  if (!list) {
    list = add_first(ref, "c:extLst");
  }
  xml_node ext = add_first(list, "c:ext");
  ext.append_attribute("uri").set_value(kUriC15);
  bind_c15(ext);
  return ext;
}

void prune_ext(xml_node ref) {
  xml_node list = child_local(ref, "extLst");
  for (const xml_node& ext : children_local(list, "ext")) {
    if (!io::first_element_child(ext)) {
      list.remove_child(ext);
    }
  }
  if (list && !io::first_element_child(list)) {
    ref.remove_child(list);
  }
}

std::uint32_t point_count(const xml_node& ser) {
  const xml_node val = value_input(ser);
  const xml_node ref = ref_of(val);
  for (xml_node c = ref.first_child(); c; c = c.next_sibling()) {
    if (child_local(c, "ptCount")) {
      return val_u(c, "ptCount");
    }
  }
  return 0;
}

void load_palette(const Workbook& wb, const std::string& chart_path, Palette& out) {
  const PassthroughPart* rels = io::ooxml::find_passthrough_part(wb, io::ooxml::rels_path_for_part(chart_path));
  pugi::xml_document doc;
  std::string colors;
  if (rels != nullptr && doc.load_buffer(rels->bytes.data(), rels->bytes.size())) {
    for (const xml_node& r : children_local(doc.document_element(), "Relationship")) {
      const std::string_view type = r.attribute("Type").value();
      const auto ends = [&](std::string_view tail) { return strings::ends_with(type, tail); };
      if (ends("/chartStyle")) {
        out.styled = true;
      } else if (ends("/chartColorStyle")) {
        auto path = io::ooxml::resolve_relative_path(io::ooxml::dir_of(chart_path), r.attribute("Target").value());
        const PassthroughPart* part = path ? io::ooxml::find_passthrough_part(wb, path.value()) : nullptr;
        if (part != nullptr) {
          colors.assign(part->bytes.begin(), part->bytes.end());
        }
      }
    }
  }
  if (colors.empty() || !load_xml(out.colors, colors) ||
      std::string_view(out.colors.document_element().attribute("meth").value()) != "cycle") {
    load_xml(out.colors, kDefaultChartColorStyle);
  }
}

Expected<void, Error> template_doc(const Workbook& wb, const Chart& c, ChartInsertKind kind, ChartGrouping grouping,
                                   const std::optional<std::string>& title, ChartLegendPosition legend,
                                   ChartSplit split, pugi::xml_document& out) {
  Palette palette;
  load_palette(wb, c.path, palette);
  return template_doc(wb, palette, kind, grouping, title, legend, std::move(split), out);
}

Expected<void, Error> template_doc(const Workbook& wb, const Palette& palette, ChartInsertKind kind,
                                   ChartGrouping grouping, const std::optional<std::string>& title,
                                   ChartLegendPosition legend, ChartSplit split, pugi::xml_document& out) {
  if (split.series.empty()) {
    split.series.push_back(ChartSeriesRefs{"", "", "A1", "A1", "A1"});
  }
  ChartInsertOptions options;
  options.kind = kind;
  options.grouping = grouping;
  options.title = title;
  options.legend = legend;
  ASSIGN_OR_RETURN(std::string xml, build_chart_xml(wb, options, split, palette.colors.document_element()));
  if (!load_xml(out, xml)) {
    return unparseable("Template does not parse");
  }
  return ok();
}

std::vector<xml_node> template_axes(const pugi::xml_document& t) {
  std::vector<xml_node> out;
  for (xml_node n = child_local(template_chart(t), "plotArea").first_child(); n; n = n.next_sibling()) {
    if (strings::ends_with(local_name(n), "Ax")) {
      out.push_back(n);
    }
  }
  return out;
}

xml_node template_plot(const pugi::xml_document& t) {
  for (xml_node n = child_local(template_chart(t), "plotArea").first_child(); n; n = n.next_sibling()) {
    if (is_plot(n)) {
      return n;
    }
  }
  return {};
}

}  // namespace chart_edit
}  // namespace formulon
