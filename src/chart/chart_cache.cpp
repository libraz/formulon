#include "chart/chart_cache.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <cstring>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "chart/chart_model.h"
#include "chart/chart_ns.h"
#include "chart/chart_source.h"
#include "chart/chart_template.h"
#include "chart/chart_xml.h"
#include "chart/chart_xml_internal.h"
#include "drawing/drawing_xml.h"
#include "eval/function_registry.h"
#include "eval/text_format/display_text.h"
#include "io/num_fmt_astral.h"
#include "io/passthrough_part_index.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "io/xsd_double.h"
#include "num_fmt_locale.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "utils/resource_budget.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon {
namespace {

/// One `c:pt`. A numeric point compares bit-exact; any other value as text.
struct CachePt {
  std::uint64_t idx = 0;
  bool numeric = false;
  double number = 0.0;
  std::string text;
  std::string format_code;  ///< `pt@formatCode`; empty when absent.
};

struct Cache {
  bool present = true;
  std::uint64_t point_count = 0;
  std::string format_code;                 ///< Cache level; numCache only.
  std::vector<std::vector<CachePt>> lvls;  ///< Lowest level first; one entry unless multi-level.
};

bool is_role(std::string_view n) {
  return std::find(std::begin(kRoles), std::end(kRoles), n) != std::end(kRoles);
}

bool ref_kind_of(std::string_view n, ChartRefKind& kind) {
  const int i = chart_token_index(kChartRefTags, std::size(kChartRefTags), n);
  if (i < 0) {
    return false;
  }
  kind = static_cast<ChartRefKind>(i);
  return true;
}

/// Series references: `ser/<role>/<ref>`, including `c15:ser` of filtered series,
/// and the `title/tx/<ref>` of a linked chart or axis title.
void collect_refs(const pugi::xml_node& node, std::vector<pugi::xml_node>& out) {
  for (pugi::xml_node c = node.first_child(); c && c != node;) {
    if (c.type() == pugi::node_element) {
      ChartRefKind kind;
      const pugi::xml_node role = c.parent();
      const std::string_view role_name = local_name(role.name());
      const std::string_view holder = local_name(role.parent().name());
      if (ref_kind_of(local_name(c.name()), kind) && is_role(role_name) &&
          (holder == "ser" || (holder == "title" && role_name == "tx"))) {
        out.push_back(c);
      } else if (pugi::xml_node child = c.first_child()) {
        c = child;
        continue;
      }
    }

    while (c && c != node && !c.next_sibling()) {
      c = c.parent();
    }
    if (!c || c == node) {
      break;
    }
    c = c.next_sibling();
  }
}

/// `c:f`, or the `c15:formulaRef/c15:sqref` a filtered series keeps instead.
std::string ref_formula(const pugi::xml_node& ref) {
  std::string text = child_local(ref, "f").text().get();
  if (text.empty()) {
    pugi::xml_node ext = child_local(ref, "extLst");
    for (pugi::xml_node e = ext.first_child(); e && text.empty(); e = e.next_sibling()) {
      text = child_local(child_local(e, "formulaRef"), "sqref").text().get();
    }
  }
  return text;
}

struct Pos {
  std::size_t sheet;
  std::uint32_t row;
  std::uint32_t col;
};

class Gatherer {
 public:
  Gatherer(const Workbook& wb, bool vis_only) : wb_(wb), vis_only_(vis_only) {}

  /// Builds into `cache` the cache `ref` would carry on save. `kind` may
  /// change from numeric to string when a category holds text. False, with
  /// `kind` untouched, when the populated cells exceed
  /// `kMaxRangeExpansionCells`; the existing cache then stays as it is.
  /// `square_across` orients a square multi-level category.
  bool build(const std::vector<SheetRect>& areas, ChartRefKind& kind, std::string_view role, bool apply_hidden,
             bool square_across, Cache& cache) const {
    const bool hide = vis_only_ && apply_hidden;
    if (kind == ChartRefKind::kMulti && areas.size() == 1 && areas[0].top != areas[0].bottom &&
        areas[0].left != areas[0].right) {
      return build_levels(areas[0], hide, square_across, cache);
    }
    std::vector<Item> items;
    bool had_cells = false;
    if (!flatten(areas, hide, items, had_cells, cache.point_count)) {
      return false;
    }
    if (kind == ChartRefKind::kNum && (role == "cat" || role == "xVal") && has_text(items)) {
      kind = ChartRefKind::kStr;
    }
    cache.lvls.emplace_back();
    if (kind == ChartRefKind::kNum) {
      const SheetRect at = chart_format_cell(areas);
      cache.format_code = chart_cell_format_code(wb_, at.sheet, at.top, at.left);
      if (items.empty() && had_cells && hide) {
        cache.present = false;  // every cell hidden: the ref keeps `c:f` alone
        return true;
      }
      for (const Item& it : items) {
        numeric_point(it, cache);
      }
    } else if (role == "tx") {
      std::string name;  // a multi-cell name is one point, cells joined by a space
      for (const Item& it : items) {
        const std::string text = display(it.pos, value_at(it.pos));
        name += (name.empty() || text.empty() ? "" : " ") + text;
      }
      cache.point_count = 1;
      if (!name.empty()) {
        cache.lvls[0].push_back(CachePt{0, false, 0.0, name, {}});
      }
    } else if (items.empty() && had_cells && hide) {
      cache.present = false;  // every cell hidden
    } else {
      for (const Item& it : items) {
        const std::string text = display(it.pos, value_at(it.pos));
        if (!text.empty()) {
          cache.lvls[0].push_back(CachePt{it.idx, false, 0.0, text, {}});
        }
      }
    }
    return true;
  }

 private:
  struct Item {
    std::uint64_t idx;
    Pos pos;
  };

  Value value_at(const Pos& p) const { return chart_cell_value(wb_.sheet(p.sheet), p.row, p.col); }

  std::string display(const Pos& p, const Value& v) const {
    // Text is cached through its format, as Excel caches `"Item "@` over `x` as `Item x`.
    if (v.is_blank() || (v.is_text() && v.as_text().empty())) {
      return {};
    }
    return text_format::format_cell_for_display(wb_, wb_.sheet(p.sheet), p.row, p.col).text;
  }

  bool has_text(const std::vector<Item>& items) const {
    for (const Item& it : items) {
      const Value v = value_at(it.pos);
      if (v.is_text() && !v.as_text().empty()) {
        return true;
      }
    }
    return false;
  }

  void numeric_point(const Item& it, Cache& cache) const {
    const Value v = value_at(it.pos);
    if (v.is_blank()) {
      return;  // a formula's "" is text, plotted as 0
    }
    CachePt pt;
    pt.idx = it.idx;
    pt.numeric = true;
    if (v.is_number()) {
      const double number = v.as_number();
      // Non-finite, signed-zero and subnormal values all cache as +0.
      pt.number = std::isnormal(number) ? number : 0.0;
    } else if (v.is_boolean()) {
      pt.number = v.as_boolean() ? 1.0 : 0.0;
    } else if (v.is_error() && v.as_error() == ErrorCode::NA) {
      pt.numeric = false;
      pt.text = "#N/A";
    }
    const std::string code = format_code_at(it.pos);
    if (code != cache.format_code) {
      pt.format_code = code;
    }
    cache.lvls[0].push_back(std::move(pt));
  }

  /// A 2-D category: the last column (or row) is the lowest level. Only the
  /// part `category_points` keeps is read and charged against the cell budget.
  bool build_levels(const SheetRect& r, bool hide, bool square_across, Cache& cache) const {
    const SheetRect t = category_points(wb_, r, square_across);
    const bool populated = t.top <= t.bottom && t.left <= t.right;
    ResourceBudget cells(kMaxRangeExpansionCells, "chart_range_cells");
    if (populated && !cells.consume(cell_count(t))) {
      return false;
    }
    const CategoryAxis axis = category_axis(r, t, square_across);
    const bool down = axis.down;
    const std::uint32_t first = axis.first;
    const std::uint32_t lvl_first = axis.lvl_first;
    const std::uint32_t lvl_last = axis.lvl_last;
    const std::uint64_t end = populated ? std::uint64_t{axis.last} + 1U : first;
    const Sheet& sheet = wb_.sheet(r.sheet);
    cache.lvls.assign(lvl_last - lvl_first + 1U, {});
    std::uint64_t next = 0;
    for (std::uint32_t i = first; i < end; ++i) {
      if (hide && (down ? row_hidden(sheet, i) : col_hidden(sheet, i))) {
        continue;
      }
      for (std::uint32_t lv = lvl_last + 1U; lv-- > lvl_first;) {
        const Pos p = down ? Pos{r.sheet, i, lv} : Pos{r.sheet, lv, i};
        const std::string text = display(p, value_at(p));
        if (!text.empty()) {
          cache.lvls[lvl_last - lv].push_back(CachePt{next, false, 0.0, text, {}});
        }
      }
      ++next;
    }
    cache.point_count = next;
    cache.present = next > 0 || !hide;  // every point hidden
    return true;
  }

  /// Cells in point order (column by column) with hidden ones dropped
  /// and the rest renumbered, and the point count in `point_count`. False
  /// when the populated cells exceed the cell budget.
  bool flatten(const std::vector<SheetRect>& areas, bool hide, std::vector<Item>& items, bool& had_cells,
               std::uint64_t& point_count) const {
    std::vector<SheetRect> trimmed;
    trimmed.reserve(areas.size());
    ResourceBudget cells(kMaxRangeExpansionCells, "chart_range_cells");
    for (const SheetRect& area : areas) {
      trimmed.push_back(trim_to_populated(wb_, area));
      if (!cells.consume(cell_count(trimmed.back()))) {
        return false;
      }
    }
    std::uint64_t next = 0;
    for (std::size_t a = 0; a < areas.size(); ++a) {
      const SheetRect& area = areas[a];
      const Sheet& sheet = wb_.sheet(area.sheet);
      const SheetRect& r = trimmed[a];
      std::uint64_t kept = 0;
      for (std::uint32_t col = r.left; col <= r.right && r.top <= r.bottom; ++col) {
        if (hide && col_hidden(sheet, col)) {
          continue;
        }
        for (std::uint32_t row = r.top; row <= r.bottom; ++row) {
          if (!hide || !row_hidden(sheet, row)) {
            items.push_back(Item{next + kept++, Pos{area.sheet, row, col}});
          }
        }
      }
      const std::uint64_t full = cell_count(area);
      const std::uint64_t seen = cell_count(r);
      had_cells = had_cells || seen > 0;
      next += kept + (full - seen);
    }
    point_count = next;
    return true;
  }

  std::string format_code_at(const Pos& p) const { return chart_cell_format_code(wb_, p.sheet, p.row, p.col); }

  const Workbook& wb_;
  bool vis_only_;
};

std::vector<CachePt> read_points(const pugi::xml_node& parent) {
  std::vector<CachePt> pts;
  for (pugi::xml_node c = parent.first_child(); c; c = c.next_sibling()) {
    if (c.type() == pugi::node_element && local_name(c.name()) == "pt") {
      CachePt pt;
      pt.idx = io::parse_xml_u32_attr(c.attribute("idx"), 0);
      pt.format_code = c.attribute("formatCode").value();
      io::AppendOoxmlTextUnescaped(pt.text, child_local(c, "v").text().get());
      pts.push_back(std::move(pt));
    }
  }
  return pts;
}

/// The cache element under `ref`, or an empty node.
pugi::xml_node find_cache(const pugi::xml_node& ref) {
  for (pugi::xml_node c = ref.first_child(); c; c = c.next_sibling()) {
    if (c.type() != pugi::node_element) {
      continue;
    }
    if (chart_token_index(kChartCacheTags, std::size(kChartCacheTags), local_name(c.name())) >= 0) {
      return c;
    }
  }
  return {};
}

Cache read_cache(const pugi::xml_node& node) {
  Cache cache;
  cache.present = static_cast<bool>(node);
  if (!node) {
    return cache;
  }
  cache.point_count = io::parse_xml_u32_attr(child_local(node, "ptCount").attribute("val"), 0);
  cache.format_code = child_local(node, "formatCode").text().get();
  if (local_name(node.name()) == "multiLvlStrCache") {
    for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling()) {
      if (c.type() == pugi::node_element && local_name(c.name()) == "lvl") {
        cache.lvls.push_back(read_points(c));
      }
    }
  } else {
    cache.lvls.push_back(read_points(node));
  }
  return cache;
}

bool same_point(const CachePt& fresh, const CachePt& old) {
  if (fresh.idx != old.idx || fresh.format_code != old.format_code) {
    return false;
  }
  if (!fresh.numeric) {
    return fresh.text == old.text;
  }
  double parsed = 0.0;
  if (!io::parse_xsd_double(old.text, &parsed)) {
    return false;
  }
  return std::memcmp(&parsed, &fresh.number, sizeof(double)) == 0;
}

bool same_cache(const Cache& fresh, const Cache& old, ChartRefKind kind) {
  if (fresh.present != old.present) {
    return false;
  }
  if (!fresh.present) {
    return true;
  }
  if (fresh.point_count != old.point_count || (kind == ChartRefKind::kNum && fresh.format_code != old.format_code) ||
      fresh.lvls.size() != old.lvls.size()) {
    return false;
  }
  for (std::size_t l = 0; l < fresh.lvls.size(); ++l) {
    if (fresh.lvls[l].size() != old.lvls[l].size()) {
      return false;
    }
    for (std::size_t i = 0; i < fresh.lvls[l].size(); ++i) {
      if (!same_point(fresh.lvls[l][i], old.lvls[l][i])) {
        return false;
      }
    }
  }
  return true;
}

void write_points(pugi::xml_node parent, const std::string& prefix, const std::vector<CachePt>& pts) {
  const std::string pt_name = prefix + "pt";
  const std::string v_name = prefix + "v";
  for (const CachePt& pt : pts) {
    pugi::xml_node node = parent.append_child(pt_name.c_str());
    node.append_attribute("idx") = count_text(pt.idx).c_str();
    if (!pt.format_code.empty()) {
      node.append_attribute("formatCode") = io::xlsx_format_code_text(pt.format_code).c_str();
    }
    std::string value;
    if (pt.numeric) {
      io::append_xml_number(value, pt.number);
    } else {
      io::AppendOoxmlTextEscaped(value, pt.text);
    }
    node.append_child(v_name.c_str()).append_child(pugi::node_pcdata).set_value(value.c_str());
  }
}

/// Replaces the cache under `ref` (or inserts one after `c:f`) with `cache`.
void write_cache(pugi::xml_node ref, const std::string& prefix, ChartRefKind kind, const Cache& cache) {
  const pugi::xml_node old = find_cache(ref);
  if (!cache.present) {
    if (old) {
      ref.remove_child(old);
    }
    return;
  }
  const std::string qualified = prefix + chart_cache_tag(kind);
  pugi::xml_node node;
  if (old) {
    node = ref.insert_child_after(qualified.c_str(), old);
    ref.remove_child(old);
  } else if (const pugi::xml_node f = child_local(ref, "f"); f) {
    node = ref.insert_child_after(qualified.c_str(), f);
  } else {
    node = ref.append_child(qualified.c_str());
  }
  if (kind == ChartRefKind::kNum) {
    node.append_child((prefix + "formatCode").c_str())
        .append_child(pugi::node_pcdata)
        .set_value(io::xlsx_format_code_text(cache.format_code).c_str());
  }
  node.append_child((prefix + "ptCount").c_str()).append_attribute("val") = count_text(cache.point_count).c_str();
  if (kind == ChartRefKind::kMulti) {
    for (const std::vector<CachePt>& lvl : cache.lvls) {
      write_points(node.append_child((prefix + "lvl").c_str()), prefix, lvl);
    }
  } else {
    write_points(node, prefix, cache.lvls[0]);
  }
}

/// Whether the values of the series holding category `ref` run across a row.
bool square_values_across(const Workbook& wb, std::size_t host_sheet, const pugi::xml_node& ref) {
  const pugi::xml_node val = child_local(ref.parent().parent(), "val");
  const std::string formula = ref_formula(val.first_child());
  if (formula.empty()) {
    return false;
  }
  auto values = resolve_stored_chart_ref(wb, host_sheet, formula, eval::default_registry());
  return values && values_run_across(values.value().areas);
}

/// Whether `plot` lists axis id `id`.
bool names_axis(const pugi::xml_node& plot, std::uint32_t id) {
  for (pugi::xml_node c = plot.first_child(); c; c = c.next_sibling()) {
    if (local_name(c.name()) == "axId" && io::chart_attr_u32(c.attribute("val")) == id) {
      return true;
    }
  }
  return false;
}

std::size_t value_axis_count(const pugi::xml_node& plot_area, const pugi::xml_node& plot) {
  std::size_t count = 0;
  for (pugi::xml_node ax = plot_area.first_child(); ax; ax = ax.next_sibling()) {
    if (local_name(ax.name()) == "valAx" &&
        names_axis(plot, io::chart_attr_u32(child_local(ax, "axId").attribute("val")))) {
      ++count;
    }
  }
  return count;
}

}  // namespace

std::string chart_cell_format_code(const Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const std::vector<CellXf>& xfs = wb.styles().cell_xfs;
  if (xfs.empty()) {
    return {};
  }
  const EffectiveXf choice = select_effective_xf(wb.sheet(sheet), row, col);
  const CellXf& xf = xfs[choice.xf_index < xfs.size() ? choice.xf_index : 0U];
  if (std::string cached = cached_builtin_num_fmt(xf.num_fmt_id, wb.excel_profile()); !cached.empty()) {
    return cached;
  }
  const std::string_view code = text_format::number_format_code_for_xf(wb.styles(), &xf, mac_365_en_us_profile());
  constexpr std::uint16_t kShortDateId = 14;
  if (code == localized_builtin_num_fmt(kShortDateId, wb.excel_profile())) {
    return std::string(localized_builtin_num_fmt(kShortDateId, mac_365_en_us_profile()));
  }
  return std::string(code);
}

std::optional<std::string> chart_linked_value_format(const Workbook& wb, std::size_t host_sheet,
                                                     const pugi::xml_node& plot_area, const pugi::xml_node& val_ax) {
  const pugi::xml_node fmt = child_local(val_ax, "numFmt");
  if (!fmt || !read_xsd_bool(fmt, "sourceLinked", false)) {
    return std::nullopt;
  }
  const std::uint32_t id = io::chart_attr_u32(child_local(val_ax, "axId").attribute("val"));
  pugi::xml_node series;
  // The first series, in document order, of the plots on this axis; axes carry no `c:ser`.
  for (pugi::xml_node plot = plot_area.first_child(); plot; plot = plot.next_sibling()) {
    const pugi::xml_node ser = child_local(plot, "ser");
    if (!ser || !names_axis(plot, id)) {
      continue;
    }
    // A percent-stacked axis is in percent whatever its cells hold.
    const std::string_view grouping = child_local(plot, "grouping").attribute("val").value();
    if (value_axis_count(plot_area, plot) != 1U ||
        grouping == kChartGroupingTokens[static_cast<int>(ChartGrouping::kPercentStacked)]) {
      return std::nullopt;
    }
    if (!series) {
      series = ser;
    }
  }
  const std::string formula = ref_formula(child_local(child_local(series, "val"), "numRef"));
  if (formula.empty()) {
    return std::nullopt;
  }
  auto source = resolve_stored_chart_ref(wb, host_sheet, formula, eval::default_registry());
  if (!source || source.value().areas.empty()) {
    return std::nullopt;
  }
  const SheetRect& first = source.value().areas.front();
  std::string code = chart_cell_format_code(wb, first.sheet, first.top, first.left);
  return code.empty() ? std::string("General") : code;
}

bool refresh_chart_caches(const Workbook& wb, std::size_t host_sheet, pugi::xml_document& doc) {
  const pugi::xml_node root = doc.document_element();
  const std::string_view root_prefix = io::qname_prefix(root.name());
  if (local_name(root.name()) != "chartSpace" || io::find_namespace_binding(root, root_prefix) == chart_ns::kNsCx) {
    return false;
  }
  // A stated `c:date1904` is saved as the workbook's date system, pivot charts included.
  bool changed = false;
  if (pugi::xml_node date1904 = child_local(root, "date1904");
      date1904 && read_ct_boolean(date1904).value_or(true) != wb.date1904()) {
    set_xsd_bool_attr(date1904, "val", wb.date1904());
    changed = true;
  }
  if (child_local(root, "pivotSource")) {
    return changed;
  }
  const Gatherer gatherer(wb, read_ct_boolean(child_local(child_local(root, "chart"), "plotVisOnly")).value_or(true));
  std::vector<pugi::xml_node> refs;
  collect_refs(root, refs);
  for (pugi::xml_node ref : refs) {
    ChartRefKind kind = ChartRefKind::kNum;
    ref_kind_of(local_name(ref.name()), kind);
    const std::string_view role = local_name(ref.parent().name());
    const std::string formula = ref_formula(ref);
    if (formula.empty()) {
      continue;
    }
    auto source = resolve_stored_chart_ref(wb, host_sheet, formula, eval::default_registry());
    if (!source || source.value().areas.empty()) {
      continue;
    }
    const ChartRefKind original = kind;
    const bool square_across = kind == ChartRefKind::kMulti && square_values_across(wb, host_sheet, ref);
    // A series name is not plotted, so hidden cells do not drop out of it.
    Cache fresh;
    if (!gatherer.build(source.value().areas, kind, role, role != "tx", square_across, fresh)) {
      continue;
    }
    const pugi::xml_node cache_node = find_cache(ref);
    const Cache old = read_cache(cache_node);
    if (kind == original && same_cache(fresh, old, kind)) {
      continue;
    }
    const std::string prefix(io::qname_prefix_colon(ref.name()));
    if (kind != original) {
      ref.set_name((prefix + "strRef").c_str());
    }
    write_cache(ref, prefix, kind, fresh);
    changed = true;
  }
  // A linked value axis is saved with the code of its source.
  const pugi::xml_node plot_area = child_local(child_local(root, "chart"), "plotArea");
  for (pugi::xml_node ax = plot_area.first_child(); ax; ax = ax.next_sibling()) {
    if (local_name(ax.name()) != "valAx") {
      continue;
    }
    if (const auto code = chart_linked_value_format(wb, host_sheet, plot_area, ax)) {
      const pugi::xml_node fmt = child_local(ax, "numFmt");
      const std::string stored = io::xlsx_format_code_text(*code);
      if (stored != fmt.attribute("formatCode").value()) {
        io::set_attr(fmt, "formatCode", stored);
        changed = true;
      }
    }
  }
  return changed;
}

std::vector<PassthroughPart> refreshed_chart_parts(const Workbook& wb) {
  const std::vector<SheetChartPartRef> charts = all_chart_parts(wb);
  std::vector<PassthroughPart> out;
  const io::PassthroughPartIndex source_index(wb.passthrough_parts());
  for (const SheetChartPartRef* chart :
       unique_chart_parts(charts, [](const SheetChartPartRef& e) { return e.ref.is_chartex; })) {
    const SheetChartPartRef& entry = *chart;
    const std::string& path = entry.ref.part_path;
    const PassthroughPart* part = source_index.find(path);
    pugi::xml_document doc;
    if (part == nullptr || !parse_chart_part(part->bytes, doc)) {
      continue;
    }
    const std::size_t host = chart_host_sheet(entry.sheet, wb.sheet(entry.sheet).is_opaque_ooxml_sheet());
    if (!refresh_chart_caches(wb, host, doc)) {
      continue;
    }
    std::string xml(io::kXmlDecl);
    io::append_raw_xml(xml, doc.document_element());
    PassthroughPart updated = *part;
    updated.bytes.assign(xml.begin(), xml.end());
    out.push_back(std::move(updated));
  }
  return out;
}

}  // namespace formulon
