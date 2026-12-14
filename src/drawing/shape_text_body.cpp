#include "drawing/shape_text_body.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "drawing/drawing_color.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_prefix.h"
#include "drawing/drawing_xml.h"
#include "io/xml_utils.h"
#include "utils/status_macros.h"

namespace formulon {
namespace {

constexpr const char* kAnchorTokens[] = {"t", "ctr", "b", "just", "dist"};
constexpr const char* kAlignTokens[] = {"l", "ctr", "r", "just", "dist", "justLow", "thaiDist"};
constexpr std::string_view kFillNames[] = {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"};

// Schema order of the attributes a write may add, so a new one lands where Excel writes it.
constexpr std::string_view kBodyPrOrder[] = {"rot",          "spcFirstLastPara",
                                             "vertOverflow", "horzOverflow",
                                             "vert",         "wrap",
                                             "lIns",         "tIns",
                                             "rIns",         "bIns",
                                             "numCol",       "spcCol",
                                             "rtlCol",       "fromWordArt",
                                             "anchor",       "anchorCtr",
                                             "forceAA",      "upright",
                                             "compatLnSpc"};
constexpr std::string_view kPPrOrder[] = {"marL", "marR",    "lvl",      "indent",     "algn",        "defTabSz",
                                          "rtl",  "eaLnBrk", "fontAlgn", "latinLnBrk", "hangingPunct"};
constexpr std::string_view kRPrOrder[] = {"kumimoji", "lang", "altLang",  "sz",    "b",          "i",        "u",
                                          "strike",   "kern", "cap",      "spc",   "normalizeH", "baseline", "noProof",
                                          "dirty",    "err",  "smtClean", "smtId", "bmk"};

/// The language attributes of a new paragraph mark, by `ExcelLocale` ordinal.
struct LangAttrs {
  const char* lang;
  bool kumimoji;  ///< `kumimoji="1"`.
  bool alt_lang;  ///< `altLang="en-US"`.
};

constexpr LangAttrs kLangAttrs[] = {
    {"ja-JP", true, true},           // kJaJP
    {"en-US", false, false},         // kEnUS
    {"de-DE", false, false},         // kDeDE
    {"fr-FR", false, false},         // kFrFR
    {"zh-CN", false, true},          // kZhCN
    {"ko-KR", false, true},          // kKoKR
    {"th-TH", false, false},         // kThTH
    {"es-ES_tradnl", false, false},  // kEsES
    {"es-MX", false, false},         // kEsMX
    {"pt-BR", false, false},         // kPtBR
    {"ru-RU", false, false},         // kRuRU
    {"zh-TW", false, true},          // kZhTW
    {"it-IT", false, false},         // kItIT
    {"nl-NL", false, false},         // kNlNL
};
static_assert(std::size(kLangAttrs) == static_cast<std::size_t>(ExcelLocale::kNlNL) + 1U,
              "one language row per ExcelLocale");

/// One inset key: its field bit, record member, `a:bodyPr` attribute and range message.
struct InsetKey {
  std::uint32_t bit;
  std::optional<double> ShapeTextProps::*member;
  const char* attr;
  const char* message;
};

constexpr InsetKey kInsetKeys[] = {
    {text_prop_field::kInsetLeft, &ShapeTextProps::inset_left_pt, "lIns",
     "text_inset_left_pt must be finite and within the int32 EMU range"},
    {text_prop_field::kInsetTop, &ShapeTextProps::inset_top_pt, "tIns",
     "text_inset_top_pt must be finite and within the int32 EMU range"},
    {text_prop_field::kInsetRight, &ShapeTextProps::inset_right_pt, "rIns",
     "text_inset_right_pt must be finite and within the int32 EMU range"},
    {text_prop_field::kInsetBottom, &ShapeTextProps::inset_bottom_pt, "bIns",
     "text_inset_bottom_pt must be finite and within the int32 EMU range"},
};

template <typename E, std::size_t N>
std::optional<E> token_value(const pugi::xml_attribute& attr, const char* const (&tokens)[N]) {
  for (std::size_t i = 0; attr && i < N; ++i) {
    if (std::string_view(attr.value()) == tokens[i]) {
      return static_cast<E>(i);
    }
  }
  return std::nullopt;
}

template <typename E, std::size_t N>
bool token_valid(E value, const char* const (&)[N]) {
  return static_cast<std::size_t>(value) < N;
}

template <std::size_t N>
std::optional<std::size_t> rank_of(std::string_view name, const std::string_view (&order)[N]) {
  for (std::size_t i = 0; i < N; ++i) {
    if (order[i] == name) {
      return i;
    }
  }
  return std::nullopt;
}

/// Sets attribute `name` of `node`; a new one goes before the first attribute `order` ranks after it.
template <std::size_t N>
void set_ordered_attr(pugi::xml_node node, const char* name, const std::string& value,
                      const std::string_view (&order)[N]) {
  if (pugi::xml_attribute existing = node.attribute(name)) {
    existing.set_value(value.c_str());
    return;
  }
  const std::optional<std::size_t> rank = rank_of(name, order);
  for (pugi::xml_attribute attr = node.first_attribute(); attr && rank; attr = attr.next_attribute()) {
    const std::optional<std::size_t> other = rank_of(attr.name(), order);
    if (other && *other > *rank) {
      node.insert_attribute_before(name, attr).set_value(value.c_str());
      return;
    }
  }
  node.append_attribute(name).set_value(value.c_str());
}

/// The EMU value of an inset given in points; unset when not finite or outside int32.
std::optional<std::int64_t> inset_emu(double pt) {
  const double emu = std::round(pt * static_cast<double>(kEmuPerPoint));
  if (!std::isfinite(emu) || emu < static_cast<double>(INT32_MIN) || emu > static_cast<double>(INT32_MAX)) {
    return std::nullopt;
  }
  return static_cast<std::int64_t>(emu);
}

bool is_run(const pugi::xml_node& node) {
  const std::string_view name = local_name(node);
  return name == "r" || name == "fld";
}

std::vector<pugi::xml_node> runs_of(const pugi::xml_node& p) {
  std::vector<pugi::xml_node> out;
  // Only `a:r` / `a:fld` children of the paragraph count; content inside `mc:AlternateContent` is left as is.
  for (pugi::xml_node child = p.first_child(); child; child = child.next_sibling()) {
    if (is_run(child)) {
      out.push_back(child);
    }
  }
  return out;
}

void drop_fills(pugi::xml_node holder) {
  for (pugi::xml_node child = holder.first_child(); child;) {
    const pugi::xml_node next = child.next_sibling();
    if (std::find(std::begin(kFillNames), std::end(kFillNames), local_name(child)) != std::end(kFillNames)) {
      holder.remove_child(child);
    }
    child = next;
  }
}

/// Writes the run-level keys `fields` names into one `a:rPr` or `a:endParaRPr`.
void apply_run_keys(pugi::xml_node holder, const ShapeTextProps& props, std::uint32_t fields) {
  if ((fields & text_prop_field::kFontSize) != 0U) {
    if (props.font_size_pt) {
      set_ordered_attr(holder, "sz", std::to_string(std::llround(*props.font_size_pt * 100.0)), kRPrOrder);
    } else {
      holder.remove_attribute("sz");
    }
  }
  if ((fields & text_prop_field::kFontColor) != 0U) {
    drop_fills(holder);
    if (props.font_color) {
      const std::string ap = drawing::a_prefix(holder);
      const pugi::xml_node ln = child_local(holder, "ln");
      const std::string qname = ap + "solidFill";
      pugi::xml_node fill = ln ? holder.insert_child_after(qname.c_str(), ln) : holder.prepend_child(qname.c_str());
      drawing_color::write_drawing_color(fill, ap, *props.font_color, std::string());
    }
  }
}

Expected<void, Error> check_props(const ShapeTextProps& props, std::uint32_t fields) {
  if ((fields & text_prop_field::kAnchor) != 0U && props.anchor && !token_valid(*props.anchor, kAnchorTokens)) {
    return make_error(FormulonErrorCode::kInvalidArgument, "text_anchor must be a DrawingML text anchor");
  }
  if ((fields & text_prop_field::kAlign) != 0U && props.align && !token_valid(*props.align, kAlignTokens)) {
    return make_error(FormulonErrorCode::kInvalidArgument, "text_align must be a DrawingML paragraph alignment");
  }
  for (const InsetKey& key : kInsetKeys) {
    const std::optional<double>& value = props.*key.member;
    if ((fields & key.bit) != 0U && value && !inset_emu(*value)) {
      return make_error(FormulonErrorCode::kInvalidArgument, key.message);
    }
  }
  if ((fields & text_prop_field::kFontSize) != 0U && props.font_size_pt &&
      !(std::isfinite(*props.font_size_pt) && *props.font_size_pt >= 1.0 && *props.font_size_pt <= 4000.0)) {
    return make_error(FormulonErrorCode::kInvalidArgument, "font_size_pt must be 1..4000");
  }
  if ((fields & text_prop_field::kFontColor) != 0U && props.font_color) {
    const Expected<void, Error> checked = drawing_color::validate_input(*props.font_color);
    if (!checked) {
      const Error& e = checked.error();
      return make_error(e.code, "font_color is invalid: " + e.message, e.context);
    }
  }
  return Expected<void, Error>::Ok();
}

/// Whether `fields` sets (rather than clears) any key.
bool sets_any(const ShapeTextProps& props, std::uint32_t fields) {
  const auto set = [fields](std::uint32_t bit, bool has_value) { return (fields & bit) != 0U && has_value; };
  bool any = set(text_prop_field::kAnchor, props.anchor.has_value()) ||
             set(text_prop_field::kAlign, props.align.has_value()) ||
             set(text_prop_field::kFontSize, props.font_size_pt.has_value()) ||
             set(text_prop_field::kFontColor, props.font_color.has_value());
  for (const InsetKey& key : kInsetKeys) {
    any = any || set(key.bit, (props.*key.member).has_value());
  }
  return any;
}

}  // namespace

void append_default_paragraph(pugi::xml_node body, bool text_box, ExcelLocale locale) {
  const std::string ap = drawing::a_prefix(body);
  pugi::xml_node p = body.append_child((ap + "p").c_str());
  if (!text_box) {
    p.append_child((ap + "pPr").c_str()).append_attribute("algn").set_value("l");
  }
  const LangAttrs& lang = kLangAttrs[static_cast<std::size_t>(locale)];
  pugi::xml_node end = p.append_child((ap + "endParaRPr").c_str());
  if (lang.kumimoji) {
    end.append_attribute("kumimoji").set_value("1");
  }
  end.append_attribute("lang").set_value(lang.lang);
  if (lang.alt_lang) {
    end.append_attribute("altLang").set_value("en-US");
  }
  end.append_attribute("sz").set_value("1100");
}

void append_default_text_body(pugi::xml_node sp, bool text_box, ExcelLocale locale) {
  const std::string ap = drawing::a_prefix(sp);
  pugi::xml_node body = sp.append_child((drawing::xdr_prefix(sp) + "txBody").c_str());
  pugi::xml_node pr = body.append_child((ap + "bodyPr").c_str());
  pr.append_attribute("vertOverflow").set_value("clip");
  pr.append_attribute("horzOverflow").set_value("clip");
  if (text_box) {
    pr.append_attribute("vert").set_value("horz");
  }
  pr.append_attribute("rtlCol").set_value("0");
  pr.append_attribute("anchor").set_value("t");
  body.append_child((ap + "lstStyle").c_str());
  append_default_paragraph(body, text_box, locale);
}

ShapeTextProps read_text_props(const Workbook& wb, pugi::xml_node sp) {
  ShapeTextProps out;
  const pugi::xml_node body = child_local(sp, "txBody");
  if (!body) {
    return out;
  }
  const pugi::xml_node pr = child_local(body, "bodyPr");
  out.anchor = token_value<ShapeTextAnchor>(pr.attribute("anchor"), kAnchorTokens);
  for (const InsetKey& key : kInsetKeys) {
    if (const std::optional<std::int32_t> emu = io::parse_xml_i32(pr.attribute(key.attr).value())) {
      out.*key.member = static_cast<double>(*emu) / static_cast<double>(kEmuPerPoint);
    }
  }
  const pugi::xml_node p = child_local(body, "p");
  out.align = token_value<ShapeTextAlign>(child_local(p, "pPr").attribute("algn"), kAlignTokens);
  // The first run's properties, or the paragraph mark's when the paragraph has no run.
  pugi::xml_node run;
  for (pugi::xml_node child = p.first_child(); child && !run; child = child.next_sibling()) {
    run = is_run(child) ? child : pugi::xml_node();
  }
  const pugi::xml_node holder = run ? child_local(run, "rPr") : child_local(p, "endParaRPr");
  if (const std::optional<std::int32_t> hundredths = io::parse_xml_i32(holder.attribute("sz").value())) {
    out.font_size_pt = static_cast<double>(*hundredths) / 100.0;
  }
  if (const pugi::xml_node fill = child_local(holder, "solidFill")) {
    out.font_color = drawing_color::read_drawing_color(wb, io::first_element_child(fill), {});
  }
  return out;
}

Expected<void, Error> write_text_props(pugi::xml_node sp, const ShapeTextProps& props, std::uint32_t fields,
                                       bool text_box, ExcelLocale locale) {
  RETURN_IF_ERROR(check_props(props, fields));
  const bool setting = sets_any(props, fields);
  pugi::xml_node body = child_local(sp, "txBody");
  if (!body && !setting) {
    return Expected<void, Error>::Ok();
  }
  if (!body) {
    append_default_text_body(sp, text_box, locale);
    body = child_local(sp, "txBody");
  } else if (setting && !child_local(body, "p")) {
    append_default_paragraph(body, text_box, locale);
  }

  pugi::xml_node pr = child_local(body, "bodyPr");
  const std::uint32_t body_fields = text_prop_field::kAnchor | text_prop_field::kInsetLeft |
                                    text_prop_field::kInsetTop | text_prop_field::kInsetRight |
                                    text_prop_field::kInsetBottom;
  if (!pr && setting && (fields & body_fields) != 0U) {
    pr = body.prepend_child((drawing::a_prefix(body) + "bodyPr").c_str());
  }
  if ((fields & text_prop_field::kAnchor) != 0U) {
    if (props.anchor) {
      set_ordered_attr(pr, "anchor", kAnchorTokens[static_cast<std::size_t>(*props.anchor)], kBodyPrOrder);
    } else {
      pr.remove_attribute("anchor");
    }
  }
  for (const InsetKey& key : kInsetKeys) {
    if ((fields & key.bit) == 0U) {
      continue;
    }
    if (const std::optional<double>& value = props.*key.member) {
      set_ordered_attr(pr, key.attr, std::to_string(*inset_emu(*value)), kBodyPrOrder);
    } else {
      pr.remove_attribute(key.attr);
    }
  }

  const bool run_keys = (fields & (text_prop_field::kFontSize | text_prop_field::kFontColor)) != 0U;
  const bool run_sets = ((fields & text_prop_field::kFontSize) != 0U && props.font_size_pt) ||
                        ((fields & text_prop_field::kFontColor) != 0U && props.font_color);
  for (pugi::xml_node p : children_local(body, "p")) {
    if ((fields & text_prop_field::kAlign) != 0U) {
      pugi::xml_node ppr = child_local(p, "pPr");
      if (props.align) {
        ppr = ppr ? ppr : p.prepend_child((drawing::a_prefix(p) + "pPr").c_str());
        set_ordered_attr(ppr, "algn", kAlignTokens[static_cast<std::size_t>(*props.align)], kPPrOrder);
      } else if (ppr) {
        ppr.remove_attribute("algn");
        if (!ppr.first_attribute() && !ppr.first_child()) {
          p.remove_child(ppr);
        }
      }
    }
    if (!run_keys) {
      continue;
    }
    const std::vector<pugi::xml_node> runs = runs_of(p);
    for (pugi::xml_node run : runs) {
      pugi::xml_node rpr = child_local(run, "rPr");
      if (!rpr && run_sets) {
        rpr = run.prepend_child((drawing::a_prefix(run) + "rPr").c_str());
      }
      if (rpr) {
        apply_run_keys(rpr, props, fields);
      }
    }
    pugi::xml_node end = child_local(p, "endParaRPr");
    if (!end && run_sets && runs.empty()) {
      end = p.append_child((drawing::a_prefix(p) + "endParaRPr").c_str());
    }
    if (end) {
      apply_run_keys(end, props, fields);
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
