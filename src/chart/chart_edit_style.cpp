#include <algorithm>
#include <iterator>
#include <optional>
#include <string>

#include "chart/chart_edit_internal.h"
#include "chart/chart_ns.h"
#include "chart/chart_template.h"
#include "drawing/drawing_color.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_xml.h"
#include "io/xml_utils.h"
#include "utils/status_macros.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace chart_edit {

// ---------------------------------------------------------------------------
// Shape properties, markers, labels
// ---------------------------------------------------------------------------

namespace {

/// The `c:spPr` of `owner`, created with the `a:effectLst` Excel writes in every shape-properties element.
xml_node ensure_shape_properties(xml_node owner, Order order) {
  const bool fresh = !child_local(owner, "spPr");
  xml_node sp = ensure(owner, "c:spPr", order);
  if (fresh) {
    add_child(sp, "a:effectLst");
  }
  return sp;
}

/// Applies a hidden / shown flag to `holder`: hidden swaps the fills for `a:noFill`, shown removes it.
Expected<void, Error> apply_hidden(xml_node holder, Order order, const std::optional<bool>& none, bool color_set,
                                   const char* colour_message) {
  if (!none.has_value()) {
    return ok();
  }
  if (*none && color_set) {
    return bad_arg(colour_message);
  }
  if (*none) {
    drop_fills(holder);
    ensure(holder, "a:noFill", order);
  } else {
    drop(holder, "noFill");
  }
  return ok();
}

/// Removes every child of `node` not named `keep`.
void remove_children_except(xml_node node, std::string_view keep) {
  for (xml_node n = node.first_child(); n;) {
    const xml_node next = n.next_sibling();
    if (local_name(n) != keep) {
      node.remove_child(n);
    }
    n = next;
  }
}

std::string alpha_val(double transparency_pct) {
  return rounded((100.0 - transparency_pct) * 1000.0);
}

/// Sets or removes the `a:alpha` of `holder`'s solid colour.
Expected<void, Error> apply_transparency(xml_node holder, const ChartPatchField<double>& transparency) {
  if (transparency.is_keep()) {
    return ok();
  }
  xml_node clr = io::first_element_child(child_local(holder, "solidFill"));
  if (transparency.is_clear()) {
    drop(clr, "alpha");
    return ok();
  }
  if (!clr) {
    return bad_arg("transparency_pct needs a solid colour");
  }
  if (!in_range(transparency.value, 0.0, 100.0)) {
    return bad_arg("transparency_pct must be 0..100");
  }
  xml_node alpha = child_local(clr, "alpha");
  io::set_attr(alpha ? alpha : add_child(clr, "a:alpha"), "val", alpha_val(transparency.value));
  return ok();
}

/// Colour and transparency of `holder`'s solid fill as a Theme or Rgb (`a:defRPr`).
Expected<void, Error> apply_paint(xml_node holder, Order order, const ChartPatchField<ColorSpec>& color,
                                  const ChartPatchField<double>& transparency) {
  if (color.is_set() && color.value.kind != ColorSpec::Kind::kRgb && color.value.kind != ColorSpec::Kind::kTheme) {
    return bad_arg("A colour to set takes an Rgb or Theme base; CLEAR removes one");
  }
  if (color.is_clear()) {
    drop(holder, "solidFill");
  } else if (color.is_set()) {
    const xml_node current = io::first_element_child(child_local(holder, "solidFill"));
    // An unchanged colour keeps its stored element (`lt1` stays `lt1` rather than becoming `bg1`).
    const auto stored = drawing_color::read_exact(current, false);
    if (!stored || !drawing_color::same_color(*stored, color.value)) {
      const std::string alpha = drawing_color::alpha_of(current);
      drop_fills(holder);
      const xml_node fill = ensure(holder, "a:solidFill", order);
      drawing_color::write_color(fill, prefix_at(fill, "a"), color.value, alpha);
    }
  }
  return apply_transparency(holder, transparency);
}

/// `color` without its `alpha` transforms, which `transparency_pct` owns when the colour states none.
DrawingColor without_alpha(DrawingColor color) {
  auto& t = color.transforms;
  t.erase(std::remove_if(t.begin(), t.end(), [](const ColorTransform& x) { return x.name == "alpha"; }), t.end());
  return color;
}

/// Colour (base and transforms) and transparency of `holder`'s solid fill (`a:spPr` or `a:ln`). An `alpha`
/// transform the colour states must equal a `transparency` set beside it; a colour without one keeps the
/// stored alpha.
Expected<void, Error> apply_paint(xml_node holder, Order order, const ChartPatchField<DrawingColor>& color,
                                  const ChartPatchField<double>& transparency) {
  if (color.is_set()) {
    RETURN_IF_ERROR(drawing_color::validate_input(color.value));
    for (const ColorTransform& t : color.value.transforms) {
      if (t.name == "alpha" && transparency.is_set() &&
          (!t.value || std::to_string(*t.value) != alpha_val(transparency.value))) {
        return bad_arg("An alpha transform and transparency_pct state different opacities");
      }
    }
  }
  if (color.is_clear()) {
    drop(holder, "solidFill");
  } else if (color.is_set()) {
    const xml_node current = io::first_element_child(child_local(holder, "solidFill"));
    const DrawingColor& wanted = color.value;
    const bool own_alpha = wanted.transforms.size() != without_alpha(wanted).transforms.size();
    // An unchanged colour keeps its stored element (`lt1` stays `lt1` rather than becoming `bg1`).
    const auto stored = drawing_color::read_written_color(current);
    const bool same = stored && (own_alpha ? drawing_color::same_drawing_color(*stored, wanted)
                                           : drawing_color::same_drawing_color(without_alpha(*stored), wanted));
    if (!same) {
      const std::string alpha = own_alpha ? std::string() : drawing_color::alpha_of(current);
      drop_fills(holder);
      const xml_node fill = ensure(holder, "a:solidFill", order);
      drawing_color::write_drawing_color(fill, prefix_at(fill, "a"), wanted, alpha);
    }
  }
  return apply_transparency(holder, transparency);
}

/// Replaces `a:headEnd` / `a:tailEnd` whole, so a size the patch omits is dropped rather than kept stale.
Expected<void, Error> apply_line_end(xml_node ln, const char* qname, const ChartPatchField<ChartLineEnd>& end) {
  if (end.is_keep()) {
    return ok();
  }
  const ChartLineEnd& e = end.value;
  if (end.is_set() && (!chart_token_valid(kChartLineEndTokens, static_cast<int>(e.type)) ||
                       (e.width && !chart_token_valid(kChartLineEndSizeTokens, static_cast<int>(*e.width))) ||
                       (e.length && !chart_token_valid(kChartLineEndSizeTokens, static_cast<int>(*e.length))))) {
    return bad_arg("A line end must be none, triangle, stealth, diamond, oval or arrow, sized sm, med or lg");
  }
  drop(ln, std::string_view(qname).substr(2));
  if (end.is_clear()) {
    return ok();
  }
  xml_node node = ensure(ln, qname, kLineOrder);
  io::set_attr(node, "type", kChartLineEndTokens[static_cast<int>(e.type)]);
  if (e.width) {
    io::set_attr(node, "w", kChartLineEndSizeTokens[static_cast<int>(*e.width)]);
  }
  if (e.length) {
    io::set_attr(node, "len", kChartLineEndSizeTokens[static_cast<int>(*e.length)]);
  }
  return ok();
}

/// Whether writing `color` and `transparency` over the solid fill of `holder`, read as `stored` and `alpha`,
/// changes nothing.
bool paint_stored(const xml_node& holder, const std::optional<DrawingColor>& stored,
                  const std::optional<std::uint32_t>& alpha, const ChartPatchField<DrawingColor>& color,
                  const ChartPatchField<double>& transparency) {
  const xml_node solid = child_local(holder, "solidFill");
  if (color.is_clear() && solid) {
    return false;
  }
  if (color.is_set()) {
    const bool own_alpha = color.value.transforms.size() != without_alpha(color.value).transforms.size();
    if (!stored || !drawing_color::same_drawing_color(own_alpha ? *stored : without_alpha(*stored), color.value)) {
      return false;
    }
  }
  if (transparency.is_clear()) {
    return !child_local(io::first_element_child(solid), "alpha");
  }
  return !transparency.is_set() || (alpha && std::to_string(*alpha) == alpha_val(transparency.value));
}

bool fill_stored(const xml_node& sp, const ChartFill& stored, const ChartFillPatch& p) {
  return (!p.none || *p.none == stored.none) &&
         paint_stored(sp, stored.color, stored.alpha, p.color, p.transparency_pct);
}

bool line_stored(const xml_node& sp, const ChartLine& stored, const ChartLinePatch& p) {
  const xml_node ln = child_local(sp, "ln");
  if ((p.none && *p.none != stored.none) ||
      !paint_stored(ln, stored.color, stored.alpha, p.color, p.transparency_pct)) {
    return false;
  }
  if (p.width_pt.is_clear() && ln.attribute("w")) {
    return false;
  }
  if (p.width_pt.is_set() && (!stored.width_emu || std::to_string(*stored.width_emu) !=
                                                       rounded(p.width_pt.value * static_cast<double>(kEmuPerPoint)))) {
    return false;
  }
  if (p.dash.is_clear() && (child_local(ln, "prstDash") || child_local(ln, "custDash"))) {
    return false;
  }
  if (p.dash.is_set() && stored.dash != p.dash.value) {
    return false;
  }
  const auto end_stored = [&ln](const char* name, const std::optional<ChartLineEnd>& end,
                                const ChartPatchField<ChartLineEnd>& patch) {
    if (patch.is_clear()) {
      return !child_local(ln, name);
    }
    return !patch.is_set() || (end && *end == patch.value);
  };
  return end_stored("headEnd", stored.head_end, p.head_end) && end_stored("tailEnd", stored.tail_end, p.tail_end);
}

/// Whether every member `m` sets equals what the marker of `owner` reads and every member it clears is absent.
/// Without a marker, only a patch that sets nothing qualifies.
bool marker_stored(const chart_xml_detail::ColorEnv& env, const xml_node& owner, const ChartMarkerPatch& m) {
  const xml_node node = child_local(owner, "marker");
  if (!node) {
    return !marker_patch_sets(m);
  }
  const ChartMarker stored = chart_xml_detail::read_marker(env, node);
  if (m.symbol && stored.symbol != *m.symbol) {
    return false;
  }
  if (m.size.is_clear() && child_local(node, "size")) {
    return false;
  }
  if (m.size.is_set() && (!stored.size || std::to_string(*stored.size) != rounded(m.size.value))) {
    return false;
  }
  const xml_node sp = child_local(node, "spPr");
  return fill_stored(sp, stored.fill, m.fill) && line_stored(sp, stored.line, m.line);
}

/// The `marker_stored` rule for the labels `d` of a series.
bool labels_stored(const chart_xml_detail::ColorEnv& env, const xml_node& d, const ChartLabelsPatch& p) {
  if (!d) {
    return !(p.show_val || p.show_cat || p.show_ser || p.show_pct || p.show_legend_key || p.source_linked ||
             p.deleted || p.separator.is_set() || p.position.is_set() || p.number_format.is_set() ||
             p.font_color.is_set() || p.font_size_pt.is_set());
  }
  const ChartLabels stored = chart_xml_detail::read_labels(env, d);
  const auto same = [](const std::optional<bool>& set, bool value) { return !set || *set == value; };
  if (!same(p.show_val, stored.show_val) || !same(p.show_cat, stored.show_cat) || !same(p.show_ser, stored.show_ser) ||
      !same(p.show_pct, stored.show_pct) || !same(p.show_legend_key, stored.show_legend_key) ||
      !same(p.deleted, stored.deleted)) {
    return false;
  }
  if (p.separator.is_clear() ? static_cast<bool>(child_local(d, "separator"))
                             : p.separator.is_set() && stored.separator != p.separator.value) {
    return false;
  }
  if (p.position.is_clear() ? static_cast<bool>(child_local(d, "dLblPos"))
                            : p.position.is_set() && stored.position != p.position.value) {
    return false;
  }
  const bool linked = stored.num_fmt && stored.num_fmt->source_linked;
  if (p.number_format.is_set()) {
    // Writing a number format unlinks it unless the patch links it again.
    if (!stored.num_fmt || stored.num_fmt->code != p.number_format.value || linked != p.source_linked.value_or(false)) {
      return false;
    }
  } else if ((p.number_format.is_clear() && child_local(d, "numFmt")) || !same(p.source_linked, linked)) {
    return false;
  }
  const xml_node def_rpr = child_local(child_local(child_local(child_local(d, "txPr"), "p"), "pPr"), "defRPr");
  if (p.font_color.is_clear()
          ? static_cast<bool>(child_local(def_rpr, "solidFill"))
          : p.font_color.is_set() &&
                (!stored.font_color || !drawing_color::same_color(*stored.font_color, p.font_color.value))) {
    return false;
  }
  if (p.font_size_pt.is_clear()) {
    return !def_rpr.attribute("sz");
  }
  return !p.font_size_pt.is_set() ||
         (stored.font_size_hundredths_pt &&
          std::to_string(*stored.font_size_hundredths_pt) == rounded(p.font_size_pt.value * 100.0));
}

}  // namespace

Expected<void, Error> apply_paint_properties(xml_node sp, const ChartFillPatch& fill, const ChartLinePatch& line) {
  RETURN_IF_ERROR(apply_hidden(sp, kShapeOrder, fill.none, fill.color.is_set(), "A hidden fill takes no colour"));
  RETURN_IF_ERROR(apply_paint(sp, kShapeOrder, fill.color, fill.transparency_pct));
  if (line_empty(line) || (!line_patch_sets(line) && !child_local(sp, "ln"))) {
    return ok();
  }
  xml_node ln = ensure(sp, "a:ln", kShapeOrder);
  RETURN_IF_ERROR(apply_hidden(ln, kLineOrder, line.none, line.color.is_set(), "A hidden line takes no colour"));
  RETURN_IF_ERROR(apply_paint(ln, kLineOrder, line.color, line.transparency_pct));
  if (line.width_pt.is_clear()) {
    ln.remove_attribute("w");
  } else if (line.width_pt.is_set()) {
    if (!in_range(line.width_pt.value, 0.0, 1584.0)) {
      return bad_arg("width_pt must be 0..1584");
    }
    pugi::xml_attribute w = ln.attribute("w");
    (w ? w : ln.prepend_attribute("w"))
        .set_value(rounded(line.width_pt.value * static_cast<double>(kEmuPerPoint)).c_str());
  }
  if (line.dash.is_clear()) {
    drop(ln, "prstDash");
  } else if (line.dash.is_set()) {
    const int d = static_cast<int>(line.dash.value);
    if (!chart_token_valid(kChartDashTokens, d) || line.dash.value == ChartLineDash::kOther) {
      return bad_arg("dash must be a preset line dash");
    }
    drop(ln, "custDash");
    put_val(ln, "a:prstDash", kLineOrder, kChartDashTokens[d]);
  }
  RETURN_IF_ERROR(apply_line_end(ln, "a:headEnd", line.head_end));
  RETURN_IF_ERROR(apply_line_end(ln, "a:tailEnd", line.tail_end));
  return ok();
}

Expected<void, Error> apply_shape(xml_node owner, Order owner_order, const ChartFillPatch& fill,
                                  const ChartLinePatch& line) {
  if ((fill_empty(fill) && line_empty(line)) ||
      (!fill_patch_sets(fill) && !line_patch_sets(line) && !child_local(owner, "spPr"))) {
    return ok();
  }
  return apply_paint_properties(ensure_shape_properties(owner, owner_order), fill, line);
}

void link_number_format(xml_node owner, Order order, const std::optional<bool>& linked) {
  if (!linked.has_value()) {
    return;
  }
  xml_node fmt = child_local(owner, "numFmt");
  if (!fmt) {
    if (!*linked) {
      return;
    }
    fmt = ensure(owner, "c:numFmt", order);
    io::set_attr(fmt, "formatCode", "General");
  }
  set_xsd_bool_attr(fmt, "sourceLinked", *linked);
}

Expected<bool, Error> apply_marker(const chart_xml_detail::ColorEnv& env, xml_node owner, Order order,
                                   const ChartPatchField<ChartMarkerPatch>& patch) {
  if (patch.is_clear()) {
    drop(owner, "marker");
  }
  if (!patch.is_set()) {
    return false;
  }
  const ChartMarkerPatch& m = patch.value;
  if (marker_stored(env, owner, m)) {
    return false;
  }
  xml_node node = ensure(owner, "c:marker", order);
  // A picture marker keeps its symbol: writing one needs a blip the patch cannot carry.
  const bool keeps_picture = m.symbol == ChartMarkerSymbol::kPicture &&
                             std::string_view(child_local(node, "symbol").attribute("val").value()) == "picture";
  if (m.symbol.has_value() && !keeps_picture) {
    const int s = static_cast<int>(*m.symbol);
    if (s < 0 || s > static_cast<int>(ChartMarkerSymbol::kDash)) {
      return bad_arg("symbol must be a named marker shape");
    }
    put_val(node, "c:symbol", kMarkerOrder, kChartSymbolTokens[s]);
  }
  if (m.size.is_clear()) {
    drop(node, "size");
  } else if (m.size.is_set()) {
    if (!in_range(m.size.value, 2.0, 72.0)) {
      return bad_arg("size_pt must be 2..72");
    }
    put_val(node, "c:size", kMarkerOrder, rounded(m.size.value));
  }
  RETURN_IF_ERROR(apply_shape(node, kMarkerOrder, m.fill, m.line));
  return true;
}

namespace {

// Symbols Excel gives an automatic marker, by series idx.
constexpr ChartMarkerSymbol kAutoSymbols[] = {
    ChartMarkerSymbol::kDiamond, ChartMarkerSymbol::kSquare, ChartMarkerSymbol::kTriangle,
    ChartMarkerSymbol::kX,       ChartMarkerSymbol::kStar,   ChartMarkerSymbol::kCircle,
    ChartMarkerSymbol::kPlus,    ChartMarkerSymbol::kDot,    ChartMarkerSymbol::kDash};

/// Appends the automatic colour of series `idx` to `fill`.
void append_series_color(xml_node fill, const Palette& p, std::uint32_t idx) {
  pugi::xml_document frag;
  if (const xml_node clr = fragment(frag, chart_cycle_color(p.colors.document_element(), idx))) {
    copy_child(fill, clr);
  }
}

}  // namespace

void settle_marker(xml_node ser, xml_node owner, const Palette& p) {
  xml_node m = child_local(owner, "marker");
  if (!m) {
    return;
  }
  const std::uint32_t idx = val_u(ser, "idx");
  std::string symbol = child_local(m, "symbol").attribute("val").value();
  if (symbol.empty() || symbol == "auto") {
    symbol = owner == ser ? "" : child_local(child_local(ser, "marker"), "symbol").attribute("val").value();
    if (symbol.empty() || symbol == "auto") {
      symbol = kChartSymbolTokens[static_cast<int>(kAutoSymbols[idx % std::size(kAutoSymbols)])];
    }
    put_val(m, "c:symbol", kMarkerOrder, symbol);
  }
  if (symbol == "none") {
    remove_children_except(m, "symbol");
    return;
  }
  if (!child_local(m, "size")) {
    put_val(m, "c:size", kMarkerOrder, kChartMarkerSize);
  }
  if (!p.styled) {
    return;
  }
  // A styled chart keeps its style part only while every shown marker has both a fill and an outline.
  xml_node sp = ensure_shape_properties(m, kMarkerOrder);
  const auto filled = [](const xml_node& n) {
    return std::any_of(n.begin(), n.end(), [](const xml_node& c) { return is_fill_element(c); });
  };
  if (!filled(sp)) {
    append_series_color(ensure(sp, "a:solidFill", kShapeOrder), p, idx);
  }
  xml_node ln = ensure(sp, "a:ln", kShapeOrder);
  if (!ln.attribute("w")) {
    ln.prepend_attribute("w").set_value(kChartHairlineWidth);
  }
  if (!filled(ln)) {
    append_series_color(ensure(ln, "a:solidFill", kLineOrder), p, idx);
  }
}

namespace {

/// The series `c:dLbls` Excel writes when labels are turned on.
std::string labels_xml(bool pie, const std::string& lang) {
  std::string x =
      std::string("<c:dLbls>") + kNoFillSpPr +
      "<c:txPr><a:bodyPr rot=\"0\" "
      "spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" lIns=\"38100\" "
      "tIns=\"19050\" rIns=\"38100\" bIns=\"19050\" anchor=\"ctr\" anchorCtr=\"1\"><a:spAutoFit/></a:bodyPr>"
      "<a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"900\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\" "
      "baseline=\"0\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"75000\"/><a:lumOff val=\"25000\"/>"
      "</a:schemeClr></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/>"
      "<a:cs typeface=\"+mn-cs\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"" +
      lang + "\"/></a:p></c:txPr>" + kChartShowFlags;
  const std::string ext = std::string("<c:extLst><c:ext uri=\"") + kUriLeader + "\" xmlns:c15=\"" + kNsC15 + "\"";
  if (pie) {
    x += std::string("<c:showLeaderLines val=\"1\"/><c:leaderLines>") + leader_sp_pr() + "</c:leaderLines>" + ext +
         "/></c:extLst>";
  } else {
    x += "<c:showLeaderLines val=\"0\"/>" + ext + "><c15:showLeaderLines val=\"1\"/><c15:leaderLines>" +
         leader_sp_pr() + "</c15:leaderLines></c:ext></c:extLst>";
  }
  return x + "</c:dLbls>";
}

}  // namespace

Expected<void, Error> apply_labels(const chart_xml_detail::ColorEnv& env, xml_node ser, bool pie,
                                   const std::string& lang, const ChartPatchField<ChartLabelsPatch>& patch) {
  if (patch.is_clear()) {
    drop(ser, "dLbls");
  }
  if (!patch.is_set()) {
    return ok();
  }
  const ChartLabelsPatch& p = patch.value;
  pugi::xml_document frag;
  xml_node defaults;
  // The default labels are parsed on first use.
  const auto default_labels = [&]() {
    if (!defaults) {
      defaults = fragment(frag, labels_xml(pie, lang));
    }
    return defaults;
  };
  xml_node d = child_local(ser, "dLbls");
  if (d && read_ct_boolean(child_local(d, "delete")).value_or(false) && !p.deleted.has_value()) {
    // Deleted labels store no other key, so only an explicit `deleted` changes them.
    const bool touches = p.show_val || p.show_cat || p.show_ser || p.show_pct || p.show_legend_key ||
                         !p.separator.is_keep() || !p.position.is_keep() || !p.number_format.is_keep() ||
                         !p.font_color.is_keep() || !p.font_size_pt.is_keep() || p.source_linked;
    return touches ? bad_arg("deleted must be false to change labels that are deleted") : ok();
  }
  if (labels_stored(env, d, p)) {
    return ok();
  }
  if (!d) {
    d = copy_at(ser, default_labels(), kSerOrder);
  }
  drop(d, "delete");
  static const char* const kShow[] = {"c:showLegendKey", "c:showVal",     "c:showCatName",
                                      "c:showSerName",   "c:showPercent", "c:showBubbleSize"};
  const std::optional<bool>* flags[] = {&p.show_legend_key, &p.show_val, &p.show_cat, &p.show_ser, &p.show_pct};
  for (int i = 0; i < 6; ++i) {
    if (i < 5 && flags[i]->has_value()) {
      put_val(d, kShow[i], kLabelsOrder, xsd_bool_text(**flags[i]));
    } else if (!child_local(d, local_name(kShow[i]))) {
      put_val(d, kShow[i], kLabelsOrder, "0");
    }
  }
  if (p.separator.is_clear()) {
    drop(d, "separator");
  } else if (p.separator.is_set()) {
    ensure(d, "c:separator", kLabelsOrder).text().set(p.separator.value.c_str());
  }
  if (p.position.is_clear()) {
    drop(d, "dLblPos");
  } else if (p.position.is_set()) {
    const int i = static_cast<int>(p.position.value);
    if (!chart_token_valid(kChartLabelPositionTokens, i)) {
      return bad_arg("position must be a known label position");
    }
    put_val(d, "c:dLblPos", kLabelsOrder, kChartLabelPositionTokens[i]);
  }
  if (p.number_format.is_clear()) {
    drop(d, "numFmt");
  } else if (p.number_format.is_set()) {
    xml_node fmt = ensure(d, "c:numFmt", kLabelsOrder);
    io::set_attr(fmt, "formatCode", p.number_format.value);
    io::set_attr(fmt, "sourceLinked", "0");
  }
  link_number_format(d, kLabelsOrder, p.source_linked);
  // Clearing a run property that is not stored writes nothing.
  const bool sets_font = p.font_color.is_set() || p.font_size_pt.is_set();
  if ((!p.font_color.is_keep() || !p.font_size_pt.is_keep()) &&
      (sets_font || child_local(child_local(child_local(child_local(d, "txPr"), "p"), "pPr"), "defRPr"))) {
    xml_node tx = child_local(d, "txPr");
    if (!tx) {
      tx = copy_at(d, child_local(default_labels(), "txPr"), kLabelsOrder);
    }
    xml_node para = ensure(tx, "a:p", kTextOrder);
    xml_node ppr = child_local(para, "pPr");
    if (!ppr) {
      ppr = add_first(para, "a:pPr");
    }
    xml_node rpr = child_local(ppr, "defRPr");
    if (!rpr) {
      rpr = add_child(ppr, "a:defRPr");
    }
    if (p.font_size_pt.is_clear()) {
      rpr.remove_attribute("sz");
    } else if (p.font_size_pt.is_set()) {
      if (!in_range(p.font_size_pt.value, 1.0, 4000.0)) {
        return bad_arg("font_size_pt must be 1..4000");
      }
      io::set_attr(rpr, "sz", rounded(p.font_size_pt.value * 100.0));
    }
    RETURN_IF_ERROR(apply_paint(rpr, kRunOrder, p.font_color, ChartPatchField<double>{}));
  }
  if (p.deleted.value_or(false)) {
    // CT_DLbls holds either `c:delete` or the label group; only per-label `c:dLbl` entries stay beside it.
    remove_children_except(d, "dLbl");
    put_val(d, "c:delete", kLabelsOrder, "1");
  }
  return ok();
}

}  // namespace chart_edit

Expected<void, Error> write_paint_properties(pugi::xml_node sp_pr, const ChartFillPatch& fill,
                                             const ChartLinePatch& line) {
  return chart_edit::apply_paint_properties(sp_pr, fill, line);
}

}  // namespace formulon
