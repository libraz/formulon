#include "chart/chart_xml.h"

#include <algorithm>
#include <initializer_list>
#include <iterator>
#include <limits>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <utility>

#include "chart/chart_xml_internal.h"
#include "color_resolve.h"
#include "drawing/drawing_color.h"
#include "drawing/drawing_xml.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "utils/a1_ref.h"
#include "utils/double_parse.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon {
namespace chart_xml_detail {

using pugi::xml_node;

constexpr double kNaN = std::numeric_limits<double>::quiet_NaN();

Error unparseable(std::string_view what, std::string_view detail) {
  return make_error(FormulonErrorCode::kIoChartUnparseable, std::string(what), std::string(detail));
}

xml_node path(xml_node node, std::initializer_list<std::string_view> names) {
  for (const std::string_view name : names) {
    node = child_local(node, name);
  }
  return node;
}

std::string_view val_of(const xml_node& node) {
  return node.attribute("val").value();
}

/// `CT_Boolean` reading as a tri-state: no element is absent.
Tri tri_of(const xml_node& node) {
  const std::optional<bool> value = read_ct_boolean(node);
  return !value ? Tri::kAbsent : *value ? Tri::kTrue : Tri::kFalse;
}

// The `val` of `node`; `absent` (the schema default) when `val` is absent or malformed, unset without `node`.
std::optional<std::uint32_t> uint_of(const xml_node& node, std::uint32_t absent = 0) {
  if (!node) {
    return std::nullopt;
  }
  return io::parse_chart_u32(node.attribute("val").value()).value_or(absent);
}

std::optional<std::int32_t> int_of(const xml_node& node, std::int32_t absent = 0) {
  if (!node) {
    return std::nullopt;
  }
  return io::parse_chart_i32(node.attribute("val").value()).value_or(absent);
}

// Schema defaults of the optional chart `val`s.
constexpr std::uint32_t kDefaultMarkerSize = 5;
constexpr std::uint32_t kDefaultGapWidth = 150;
constexpr std::uint32_t kDefaultHoleSize = 10;

double double_text(std::string_view text) {
  double out = 0.0;
  return parse_double_exact(text, &out) ? out : kNaN;
}

double double_of(const xml_node& node) {
  return node ? double_text(val_of(node)) : kNaN;
}

// ---------------------------------------------------------------------------
// Colours and line / fill / marker formatting
// ---------------------------------------------------------------------------

struct Paint {
  std::optional<DrawingColor> color;
  std::optional<std::uint32_t> alpha;
  bool other = false;  ///< A solid fill whose colour element `color` cannot state, or one with no colour.
};

/// Colour of an `a:solidFill`; a colour element the model cannot state reads as no colour.
Paint read_solid(const ColorEnv& env, const xml_node& solid_fill) {
  Paint paint;
  const xml_node clr = child_local(solid_fill, "");
  paint.color = clr ? drawing_color::read_drawing_color(env.wb, clr, env.clr_map_ovr) : std::nullopt;
  paint.other = static_cast<bool>(solid_fill) && !paint.color;
  if (paint.color.has_value()) {
    if (const xml_node alpha = child_local(clr, "alpha")) {
      paint.alpha = io::chart_attr_u32(alpha.attribute("val"));
    }
  }
  return paint;
}

/// A text colour as a Theme or rendered Rgb.
std::optional<ColorSpec> read_text_color(const ColorEnv& env, const xml_node& solid_fill) {
  const xml_node clr = child_local(solid_fill, "");
  return clr ? drawing_color::read_color(env.wb, clr, drawing_color::remaps_color_map(env.clr_map_ovr)) : std::nullopt;
}

// True when `holder` states its paint with a fill element the paint records cannot carry.
bool has_other_fill(const xml_node& holder) {
  for (const std::string_view name : {"gradFill", "pattFill", "blipFill", "grpFill"}) {
    if (child_local(holder, name)) {
      return true;
    }
  }
  return false;
}

ChartFill read_fill(const ColorEnv& env, const xml_node& sp_pr) {
  const Paint paint = read_solid(env, child_local(sp_pr, "solidFill"));
  ChartFill fill;
  fill.color = paint.color;
  fill.alpha = paint.alpha;
  fill.none = static_cast<bool>(child_local(sp_pr, "noFill"));
  fill.other = has_other_fill(sp_pr) || paint.other;
  return fill;
}

ChartLineDash dash_of(std::string_view name) {
  const int i = chart_token_index(kChartDashTokens, std::size(kChartDashTokens), name);
  return i < 0 ? ChartLineDash::kOther : static_cast<ChartLineDash>(i);
}

std::optional<ChartLineEndSize> end_size_of(const xml_node& end, const char* name, bool& known) {
  const pugi::xml_attribute a = end.attribute(name);
  if (!a) {
    return std::nullopt;
  }
  const int i = chart_token_index(kChartLineEndSizeTokens, std::size(kChartLineEndSizeTokens), a.value());
  known = known && i >= 0;
  return i < 0 ? std::nullopt : std::optional<ChartLineEndSize>(static_cast<ChartLineEndSize>(i));
}

/// An absent `type` is the schema default `none`; an unknown token reads as no end.
std::optional<ChartLineEnd> read_line_end(const xml_node& end) {
  if (!end) {
    return std::nullopt;
  }
  ChartLineEnd out;
  bool known = true;
  if (const pugi::xml_attribute type = end.attribute("type")) {
    const int i = chart_token_index(kChartLineEndTokens, std::size(kChartLineEndTokens), type.value());
    known = i >= 0;
    out.type = static_cast<ChartLineEndType>(i < 0 ? 0 : i);
  }
  out.width = end_size_of(end, "w", known);
  out.length = end_size_of(end, "len", known);
  return known ? std::optional<ChartLineEnd>(out) : std::nullopt;
}

ChartLine read_line(const ColorEnv& env, const xml_node& sp_pr) {
  ChartLine line;
  const xml_node ln = child_local(sp_pr, "ln");
  if (!ln) {
    return line;
  }
  // A malformed width reads as an absent one: not set.
  if (const std::optional<std::int64_t> w = io::parse_chart_i64(ln.attribute("w").value())) {
    line.width_emu = *w;
  }
  line.none = static_cast<bool>(child_local(ln, "noFill"));
  const Paint paint = read_solid(env, child_local(ln, "solidFill"));
  line.other = has_other_fill(ln) || paint.other;
  line.color = paint.color;
  line.alpha = paint.alpha;
  if (const xml_node dash = child_local(ln, "prstDash")) {
    line.dash_name = val_of(dash);
    line.dash = dash_of(line.dash_name);
  } else if (child_local(ln, "custDash")) {
    line.dash = ChartLineDash::kOther;
  }
  line.head_end = read_line_end(child_local(ln, "headEnd"));
  line.tail_end = read_line_end(child_local(ln, "tailEnd"));
  return line;
}

ChartMarkerSymbol symbol_of(std::string_view name) {
  const int i = chart_token_index(kChartSymbolTokens, std::size(kChartSymbolTokens), name);
  return i < 0 ? ChartMarkerSymbol::kAuto  // Not an ST_MarkerStyle value.
               : static_cast<ChartMarkerSymbol>(i);
}

ChartMarker read_marker(const ColorEnv& env, const xml_node& marker) {
  ChartMarker out;
  if (const xml_node symbol = child_local(marker, "symbol")) {
    out.symbol_name = val_of(symbol);
    out.symbol = symbol_of(out.symbol_name);
  }
  out.size = uint_of(child_local(marker, "size"), kDefaultMarkerSize);
  read_shape(env, child_local(marker, "spPr"), out);
  return out;
}

std::optional<ChartLabelPosition> label_position_of(std::string_view name) {
  const int i = chart_token_index(kChartLabelPositionTokens, std::size(kChartLabelPositionTokens), name);
  if (i < 0) {
    return std::nullopt;
  }
  return static_cast<ChartLabelPosition>(i);
}

ChartNumFmt read_num_fmt(const xml_node& node) {
  ChartNumFmt fmt;
  fmt.code = node.attribute("formatCode").value();
  fmt.source_linked = read_xsd_bool(node, "sourceLinked", false);
  return fmt;
}

/// `c:dLbls` of a series. Per-point `c:dLbl` children are not modelled.
ChartLabels read_labels(const ColorEnv& env, const xml_node& dlbls) {
  ChartLabels labels;
  labels.deleted = read_ct_boolean(child_local(dlbls, "delete")).value_or(false);
  labels.show_val = read_ct_boolean(child_local(dlbls, "showVal")).value_or(false);
  labels.show_cat = read_ct_boolean(child_local(dlbls, "showCatName")).value_or(false);
  labels.show_ser = read_ct_boolean(child_local(dlbls, "showSerName")).value_or(false);
  labels.show_pct = read_ct_boolean(child_local(dlbls, "showPercent")).value_or(false);
  labels.show_legend_key = read_ct_boolean(child_local(dlbls, "showLegendKey")).value_or(false);
  if (const xml_node sep = child_local(dlbls, "separator")) {
    labels.separator = std::string(sep.child_value());
  }
  labels.position = label_position_of(val_of(child_local(dlbls, "dLblPos")));
  if (const xml_node fmt = child_local(dlbls, "numFmt")) {
    labels.num_fmt = read_num_fmt(fmt);
  }
  const xml_node def_rpr = path(dlbls, {"txPr", "p", "pPr", "defRPr"});
  if (def_rpr) {
    if (const std::optional<std::uint32_t> sz = io::parse_chart_u32(def_rpr.attribute("sz").value())) {
      labels.font_size_hundredths_pt = *sz;
    }
    labels.font_color = read_text_color(env, child_local(def_rpr, "solidFill"));
  }
  return labels;
}

// ---------------------------------------------------------------------------
// Data sources
// ---------------------------------------------------------------------------

ChartValue make_value(std::string_view text, bool numeric) {
  ChartValue value;
  double number = 0.0;
  if (numeric && parse_double_exact(text, &number)) {
    value.kind = ChartValue::Kind::kNumber;
    value.number = number;
  } else {
    value.kind = ChartValue::Kind::kText;
    value.text = std::string(text);
  }
  return value;
}

/// Reads `ptCount` plus `pt` children; a point without a `pt` stays blank.
/// `direct_text` selects the chartex shape (`cx:pt` holds the text itself).
void read_points(const xml_node& cache, bool numeric, bool direct_text, std::vector<ChartValue>& out,
                 std::uint32_t& point_count) {
  if (const xml_node count_node = child_local(cache, "ptCount")) {
    point_count = io::chart_attr_u32(count_node.attribute("val"));
  } else {
    point_count = io::chart_attr_u32(cache.attribute("ptCount"));
  }
  out.clear();
  std::string decoded;
  for (const xml_node& pt : children_local(cache, "pt")) {
    const std::string_view raw_text =
        direct_text ? std::string_view(pt.child_value()) : std::string_view(child_local(pt, "v").child_value());
    decoded.clear();
    if (!direct_text) {
      io::AppendOoxmlTextUnescaped(decoded, raw_text);
    }
    ChartValue value = make_value(direct_text ? raw_text : std::string_view(decoded), numeric);
    value.idx = io::chart_attr_u32(pt.attribute("idx"));
    value.format_code = pt.attribute("formatCode").value();
    out.push_back(std::move(value));
  }
  sort_by_index(out, [](const ChartValue& l, const ChartValue& r) { return l.idx < r.idx; });
}

xml_node ext_child(const xml_node& ref, std::string_view name) {
  for (const xml_node& ext : children_local(child_local(ref, "extLst"), "ext")) {
    if (const xml_node found = child_local(ext, name)) {
      return found;
    }
  }
  return {};
}

/// A series' name / category / value input: `c:tx`, `c:cat`, `c:val`, ...
ChartDataSource read_data_source(const xml_node& holder) {
  ChartDataSource src;
  const xml_node body = child_local(holder, "");
  if (!body) {
    return src;
  }
  const std::string_view kind = local_name(body);
  if (kind == "strRef" || kind == "numRef" || kind == "multiLvlStrRef" || kind == "multiLvlNumRef") {
    src.kind = ChartDataSource::Kind::kRef;
    src.ref_element = kind == "strRef"   ? ChartDataSource::RefElement::kStrRef
                      : kind == "numRef" ? ChartDataSource::RefElement::kNumRef
                                         : ChartDataSource::RefElement::kMultiLvlStrRef;
    if (const xml_node f = child_local(body, "f")) {
      src.formula = f.child_value();
    } else {
      src.formula = child_local(ext_child(body, "formulaRef"), "sqref").child_value();
    }
    src.full_formula = child_local(ext_child(body, "fullRef"), "sqref").child_value();
    if (kind == "multiLvlStrRef" || kind == "multiLvlNumRef") {
      const xml_node cache = child_local(body, kind == "multiLvlStrRef" ? "multiLvlStrCache" : "multiLvlNumCache");
      std::uint32_t unused = 0;
      src.point_count = io::chart_attr_u32(child_local(cache, "ptCount").attribute("val"));
      const std::vector<xml_node> levels = children_local(cache, "lvl");
      for (std::size_t i = 0; i < levels.size(); ++i) {
        std::vector<ChartValue> level;
        read_points(levels[i], false, false, level, unused);
        if (i == 0) {
          src.cache = std::move(level);
        } else {
          src.cache_levels.insert(src.cache_levels.begin(), std::move(level));
        }
      }
    } else {
      const xml_node cache = child_local(body, kind == "strRef" ? "strCache" : "numCache");
      if (cache) {
        read_points(cache, kind == "numRef", false, src.cache, src.point_count);
        src.cache_format_code = child_local(cache, "formatCode").child_value();
      }
    }
  } else if (kind == "numLit" || kind == "strLit") {
    src.kind = ChartDataSource::Kind::kLiteral;
    read_points(body, kind == "numLit", false, src.literal, src.point_count);
    src.cache_format_code = child_local(body, "formatCode").child_value();
  } else if (kind == "v") {
    src.kind = ChartDataSource::Kind::kLiteral;
    std::string decoded;
    io::AppendOoxmlTextUnescaped(decoded, body.child_value());
    src.literal.push_back(make_value(decoded, false));
    src.point_count = 1;
  }
  return src;
}

// ---------------------------------------------------------------------------
// Titles, legend, axes
// ---------------------------------------------------------------------------

std::string flatten_rich(const xml_node& rich) {
  std::string out;
  bool first = true;
  for (const xml_node& p : children_local(rich, "p")) {
    if (!first) {
      out += '\n';
    }
    first = false;
    for (xml_node run = p.first_child(); run; run = run.next_sibling()) {
      if (run.type() != pugi::node_element) {
        continue;
      }
      const std::string_view name = local_name(run);
      if (name == "r" || name == "fld") {
        out += child_local(run, "t").child_value();
      } else if (name == "br") {
        out += '\n';
      }
    }
  }
  return out;
}

ChartTitle read_title(const xml_node& title) {
  ChartTitle out;
  if (!title) {
    return out;
  }
  out.kind = ChartTitleKind::kAuto;
  const xml_node tx = child_local(title, "tx");
  if (const xml_node rich = child_local(tx, "rich")) {
    out.kind = ChartTitleKind::kText;
    out.text = flatten_rich(rich);
  } else if (const xml_node str_ref = child_local(tx, "strRef")) {
    out.kind = ChartTitleKind::kRef;
    out.ref_formula = child_local(str_ref, "f").child_value();
  }
  return out;
}

ChartLegendPosition legend_position_of(std::string_view name, ChartLegendPosition fallback) {
  const int i = chart_token_index(kChartLegendTokens, std::size(kChartLegendTokens), name, 1);
  return i < 0 ? fallback : static_cast<ChartLegendPosition>(i);
}

ChartLegend read_legend(const xml_node& legend) {
  ChartLegend out;
  if (!legend) {
    return out;
  }
  out.present = true;
  out.position = legend_position_of(val_of(child_local(legend, "legendPos")), ChartLegendPosition::kRight);
  out.overlay = read_ct_boolean(child_local(legend, "overlay")).value_or(false);
  for (const xml_node& entry : children_local(legend, "legendEntry")) {
    if (read_ct_boolean(child_local(entry, "delete")).value_or(false)) {
      out.hidden_series_idx.push_back(uint_of(child_local(entry, "idx")).value_or(0U));
    }
  }
  return out;
}

ChartAxisPosition axis_position_of(std::string_view name) {
  const int i = chart_token_index(kChartAxisPositionTokens, std::size(kChartAxisPositionTokens), name);
  return i < 0 ? ChartAxisPosition::kBottom : static_cast<ChartAxisPosition>(i);
}

ChartAxis read_axis(const xml_node& node, ChartAxisKind kind) {
  ChartAxis axis;
  axis.kind = kind;
  axis.id = uint_of(child_local(node, "axId")).value_or(0U);
  axis.position = axis_position_of(val_of(child_local(node, "axPos")));
  axis.deleted = read_ct_boolean(child_local(node, "delete")).value_or(false);
  axis.cross_ax = uint_of(child_local(node, "crossAx")).value_or(0U);
  const std::string_view crosses = val_of(child_local(node, "crosses"));
  if (const int i = chart_token_index(kChartCrossesTokens, std::size(kChartCrossesTokens), crosses, 1); i > 0) {
    axis.crosses = static_cast<ChartAxisCrosses>(i);
  }
  if (const xml_node at = child_local(node, "crossesAt")) {
    axis.crosses = ChartAxisCrosses::kAt;
    axis.crosses_at = double_of(at);
  }
  const xml_node scaling = child_local(node, "scaling");
  axis.reversed = val_of(child_local(scaling, "orientation")) == "maxMin";
  axis.log_base = double_of(child_local(scaling, "logBase"));
  axis.min = double_of(child_local(scaling, "min"));
  axis.max = double_of(child_local(scaling, "max"));
  axis.major_unit = double_of(child_local(node, "majorUnit"));
  axis.minor_unit = double_of(child_local(node, "minorUnit"));
  if (const xml_node fmt = child_local(node, "numFmt")) {
    axis.num_fmt = read_num_fmt(fmt);
  }
  axis.title = read_title(child_local(node, "title"));
  axis.major_gridlines = static_cast<bool>(child_local(node, "majorGridlines"));
  axis.minor_gridlines = static_cast<bool>(child_local(node, "minorGridlines"));
  axis.tick_label_pos = val_of(child_local(node, "tickLblPos"));
  axis.major_tick = val_of(child_local(node, "majorTickMark"));
  axis.minor_tick = val_of(child_local(node, "minorTickMark"));
  axis.base_time_unit = val_of(child_local(node, "baseTimeUnit"));
  return axis;
}

// ---------------------------------------------------------------------------
// DrawingML chart (c:)
// ---------------------------------------------------------------------------

std::optional<ChartPlotType> plot_type_of(std::string_view name) {
  const int i = chart_token_index(kChartPlotTokens, std::size(kChartPlotTokens), name);
  return i < 0 ? std::nullopt : std::optional<ChartPlotType>(static_cast<ChartPlotType>(i));
}

std::optional<ChartGrouping> grouping_of(std::string_view name) {
  const int i = chart_token_index(kChartGroupingTokens, std::size(kChartGroupingTokens), name);
  return i < 0 ? std::nullopt : std::optional<ChartGrouping>(static_cast<ChartGrouping>(i));
}

/// Appends the `val` of each `name` child of `parent` to `plot.axis_ids`.
void read_axis_ids(const xml_node& parent, std::string_view name, ChartPlot& plot) {
  for (const xml_node& ax_id : children_local(parent, name)) {
    const std::uint32_t id = io::chart_attr_u32(ax_id.attribute("val"));
    // Chartex series each name their axes, so a plot meets the same id once per series.
    if (std::find(plot.axis_ids.begin(), plot.axis_ids.end(), id) == plot.axis_ids.end()) {
      plot.axis_ids.push_back(id);
    }
  }
}

ChartSeries read_series(const ColorEnv& env, const xml_node& ser, bool filtered) {
  ChartSeries s;
  s.idx = uint_of(child_local(ser, "idx")).value_or(0U);
  s.order = uint_of(child_local(ser, "order")).value_or(0U);
  s.filtered = filtered;
  s.name = read_data_source(child_local(ser, "tx"));
  s.cat = read_data_source(child_local(ser, "cat"));
  s.val = read_data_source(child_local(ser, "val"));
  s.x = read_data_source(child_local(ser, "xVal"));
  s.y = read_data_source(child_local(ser, "yVal"));
  s.size = read_data_source(child_local(ser, "bubbleSize"));
  read_shape(env, child_local(ser, "spPr"), s);
  if (const xml_node marker = child_local(ser, "marker")) {
    s.marker = read_marker(env, marker);
  }
  s.smooth = tri_of(child_local(ser, "smooth"));
  for (const xml_node& dpt : children_local(ser, "dPt")) {
    ChartPoint point;
    point.idx = uint_of(child_local(dpt, "idx")).value_or(0U);
    read_shape(env, child_local(dpt, "spPr"), point);
    if (const xml_node marker = child_local(dpt, "marker")) {
      point.marker = read_marker(env, marker);
    }
    s.points.push_back(std::move(point));
  }
  if (const xml_node dlbls = child_local(ser, "dLbls")) {
    s.labels = read_labels(env, dlbls);
  }
  return s;
}

ChartPlot read_plot(const ColorEnv& env, const xml_node& node, ChartPlotType type) {
  ChartPlot plot;
  plot.type = type;
  const std::string_view bar_dir = val_of(child_local(node, "barDir"));
  plot.bar_dir = bar_dir == "col"   ? ChartBarDirection::kCol
                 : bar_dir == "bar" ? ChartBarDirection::kBar
                                    : ChartBarDirection::kAbsent;
  plot.grouping = grouping_of(val_of(child_local(node, "grouping")));
  plot.vary_colors = tri_of(child_local(node, "varyColors"));
  plot.gap_width = uint_of(child_local(node, "gapWidth"), kDefaultGapWidth);
  plot.overlap = int_of(child_local(node, "overlap"));
  plot.hole_size = uint_of(child_local(node, "holeSize"), kDefaultHoleSize);
  plot.first_slice_angle = uint_of(child_local(node, "firstSliceAng"));
  plot.scatter_style = val_of(child_local(node, "scatterStyle"));
  plot.radar_style = val_of(child_local(node, "radarStyle"));
  if (const xml_node dlbls = child_local(node, "dLbls")) {
    plot.labels = read_labels(env, dlbls);
  }
  read_axis_ids(node, "axId", plot);
  for (const xml_node& ser : children_local(node, "ser")) {
    plot.series.push_back(read_series(env, ser, false));
  }
  // Series hidden through the chart filter move to `c15:filtered*Series`.
  for (const xml_node& ext : children_local(child_local(node, "extLst"), "ext")) {
    for (xml_node group = ext.first_child(); group; group = group.next_sibling()) {
      if (is_filtered_series_group(group)) {
        for (const xml_node& ser : children_local(group, "ser")) {
          plot.series.push_back(read_series(env, ser, true));
        }
      }
    }
  }
  return plot;
}

/// Cells of an A1 reference list (`Sheet1!$A$2:$A$5` or a parenthesised
/// union), row-major. False for forms other than single-row / column areas.
bool expand_cells(std::string_view text, std::vector<std::pair<std::uint32_t, std::uint32_t>>& out) {
  if (text.size() >= 2 && text.front() == '(' && text.back() == ')') {
    text = text.substr(1, text.size() - 2);
  }
  std::vector<std::string> parts(1);
  bool quoted = false;
  for (const char ch : text) {
    if (ch == '\'') {
      quoted = !quoted;
    }
    if (ch == ',' && !quoted) {
      parts.emplace_back();
    } else {
      parts.back() += ch;
    }
  }
  for (std::string& part : parts) {
    bool in_quote = false;
    std::size_t bang = std::string::npos;
    for (std::size_t i = 0; i < part.size(); ++i) {
      if (part[i] == '\'') {
        in_quote = !in_quote;
      } else if (part[i] == '!' && !in_quote) {
        bang = i;
      }
    }
    std::string area = bang == std::string::npos ? part : part.substr(bang + 1);
    area.erase(std::remove(area.begin(), area.end(), '$'), area.end());
    const std::size_t colon = area.find(':');
    std::uint32_t r1 = 0;
    std::uint32_t c1 = 0;
    std::uint32_t r2 = 0;
    std::uint32_t c2 = 0;
    if (!a1::parse_a1_ref(std::string_view(area).substr(0, colon), &r1, &c1)) {
      return false;
    }
    if (colon == std::string::npos) {
      r2 = r1;
      c2 = c1;
    } else if (!a1::parse_a1_ref(std::string_view(area).substr(colon + 1), &r2, &c2)) {
      return false;
    }
    if (r2 < r1 || c2 < c1 || (r2 > r1 && c2 > c1)) {
      return false;
    }
    for (std::uint32_t r = r1; r <= r2; ++r) {
      for (std::uint32_t c = c1; c <= c2; ++c) {
        out.emplace_back(r, c);
      }
    }
  }
  return true;
}

/// Positions of the full range (`c15:fullRef`) that the visible union in
/// `c:f` leaves out.
std::vector<std::uint32_t> hidden_positions(const xml_node& ref) {
  std::vector<std::uint32_t> hidden;
  const std::string_view full_text = child_local(ext_child(ref, "fullRef"), "sqref").child_value();
  const std::string_view visible_text = child_local(ref, "f").child_value();
  std::vector<std::pair<std::uint32_t, std::uint32_t>> full;
  std::vector<std::pair<std::uint32_t, std::uint32_t>> visible;
  if (full_text.empty() || !expand_cells(full_text, full) || !expand_cells(visible_text, visible)) {
    return hidden;
  }
  const std::set<std::pair<std::uint32_t, std::uint32_t>> shown(visible.begin(), visible.end());
  for (std::size_t i = 0; i < full.size(); ++i) {
    if (shown.count(full[i]) == 0) {
      hidden.push_back(static_cast<std::uint32_t>(i));
    }
  }
  return hidden;
}

std::vector<std::uint32_t> read_category_filter(const xml_node& plot_area) {
  for (xml_node plot = plot_area.first_child(); plot; plot = plot.next_sibling()) {
    if (plot.type() != pugi::node_element || !plot_type_of(local_name(plot))) {
      continue;
    }
    std::vector<xml_node> sers = children_local(plot, "ser");
    for (const xml_node& ext : children_local(child_local(plot, "extLst"), "ext")) {
      for (xml_node group = ext.first_child(); group; group = group.next_sibling()) {
        for (const xml_node& ser : children_local(group, "ser")) {
          sers.push_back(ser);
        }
      }
    }
    for (const xml_node& ser : sers) {
      for (const std::string_view tag : kRoles) {
        if (tag == "tx") {
          continue;
        }
        const xml_node holder = child_local(ser, tag);
        std::vector<std::uint32_t> hidden = hidden_positions(child_local(holder, ""));
        if (!hidden.empty()) {
          return hidden;
        }
      }
    }
  }
  return {};
}

/// The chart style on the `ST_Style` scale 1..48: a plain or fallback `c:style` first, else a `c14:style` choice,
/// whose 100+n reads as n.
std::optional<std::int32_t> read_style(const xml_node& root) {
  if (const xml_node style = child_local(root, "style")) {
    return int_of(style);
  }
  for (const xml_node& alt : children_local(root, "AlternateContent")) {
    if (const xml_node style = child_local(child_local(alt, "Fallback"), "style")) {
      return int_of(style);
    }
  }
  for (const xml_node& alt : children_local(root, "AlternateContent")) {
    if (const xml_node style = child_local(child_local(alt, "Choice"), "style")) {
      const std::optional<std::int32_t> value = int_of(style);
      return value && *value > kC14StyleBase ? std::optional<std::int32_t>(*value - kC14StyleBase) : value;
    }
  }
  return std::nullopt;
}

void read_drawingml_chart(const Workbook& wb, const xml_node& root, ChartModel& model) {
  model.is_pivot_chart = static_cast<bool>(child_local(root, "pivotSource"));
  const xml_node date1904 = child_local(root, "date1904");
  model.date1904 = read_ct_boolean(date1904).value_or(wb.date1904());
  model.style = read_style(root);
  const ColorEnv env{wb, child_local(root, "clrMapOvr")};

  const xml_node chart = child_local(root, "chart");
  model.title = read_title(child_local(chart, "title"));
  model.auto_title_deleted = tri_of(child_local(chart, "autoTitleDeleted"));
  model.legend = read_legend(child_local(chart, "legend"));
  model.plot_vis_only = tri_of(child_local(chart, "plotVisOnly"));
  for (const xml_node& ext : children_local(child_local(chart, "extLst"), "ext")) {
    if (const Tri na = tri_of(path(ext, {"dataDisplayOptions16", "dispNaAsBlank"})); na != Tri::kAbsent) {
      model.disp_na_as_blank = na;
    }
  }
  const std::string_view blanks = val_of(child_local(chart, "dispBlanksAs"));
  const int blanks_idx = chart_token_index(kChartBlanksTokens, std::size(kChartBlanksTokens), blanks, 1);
  model.disp_blanks_as = blanks_idx < 0 ? ChartBlanksAs::kAbsent : static_cast<ChartBlanksAs>(blanks_idx);

  read_shape(env, child_local(root, "spPr"), model.chart_area);
  const xml_node plot_area = child_local(chart, "plotArea");
  read_shape(env, child_local(plot_area, "spPr"), model.plot_area);
  for (xml_node node = plot_area.first_child(); node; node = node.next_sibling()) {
    if (node.type() != pugi::node_element) {
      continue;
    }
    const std::string_view name = local_name(node);
    if (const auto type = plot_type_of(name)) {
      model.plots.push_back(read_plot(env, node, *type));
    } else if (name == "catAx") {
      model.axes.push_back(read_axis(node, ChartAxisKind::kCategory));
    } else if (name == "valAx") {
      model.axes.push_back(read_axis(node, ChartAxisKind::kValue));
    } else if (name == "dateAx") {
      model.axes.push_back(read_axis(node, ChartAxisKind::kDate));
    } else if (name == "serAx") {
      model.axes.push_back(read_axis(node, ChartAxisKind::kSeries));
    }
  }
  model.category_filter = read_category_filter(plot_area);

  // A single visible series with titles not deleted shows the series name as an automatic title.
  if (model.title.kind == ChartTitleKind::kNone && model.auto_title_deleted == Tri::kFalse) {
    std::size_t visible = 0;
    for (const ChartPlot& plot : model.plots) {
      for (const ChartSeries& series : plot.series) {
        visible += series.filtered ? 0U : 1U;
      }
    }
    if (visible == 1U) {
      model.title.kind = ChartTitleKind::kAuto;
    }
  }
}

}  // namespace chart_xml_detail

using chart_xml_detail::ColorEnv;
using chart_xml_detail::read_chartex;
using chart_xml_detail::read_drawingml_chart;
using chart_xml_detail::read_fill;
using chart_xml_detail::read_line;
using chart_xml_detail::unparseable;
using chart_xml_detail::xml_node;

Expected<void, Error> parse_chart_part(const std::vector<std::uint8_t>& bytes, pugi::xml_document& doc) {
  if (!io::load_xml_buffer(doc, bytes, "chart", "chart")) {
    return unparseable("Chart part is not well-formed XML", {});
  }
  if (local_name(doc.document_element()) != "chartSpace") {
    return unparseable("Chart part root is not chartSpace", doc.document_element().name());
  }
  return Expected<void, Error>::Ok();
}

bool is_filtered_series_group(const pugi::xml_node& node) {
  const std::string_view name = local_name(node);
  return node.type() == pugi::node_element && name.size() > 14 && strings::starts_with(name, "filtered") &&
         strings::ends_with(name, "Series");
}

Expected<ChartModel, Error> read_chart_model(const Workbook& wb, const pugi::xml_document& doc) {
  const xml_node root = doc.document_element();
  if (local_name(root) != "chartSpace") {
    return unparseable("Chart part root is not chartSpace", root.name());
  }
  ChartModel model;
  if (child_local(root, "chartData")) {
    read_chartex(wb, root, model);
  } else {
    read_drawingml_chart(wb, root, model);
  }
  return model;
}

ChartFill read_paint_fill(const Workbook& wb, const pugi::xml_node& sp_pr) {
  return read_fill(ColorEnv{wb, xml_node()}, sp_pr);
}

ChartLine read_paint_line(const Workbook& wb, const pugi::xml_node& sp_pr) {
  return read_line(ColorEnv{wb, xml_node()}, sp_pr);
}

}  // namespace formulon
