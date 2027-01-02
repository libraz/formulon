#include "io/theme_part.h"

#include <algorithm>
#include <array>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "font_metrics.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml_defs.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "text_run.h"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon::io {
namespace {

constexpr const char* kDefaultThemePath = "xl/theme/theme1.xml";

constexpr std::array<const char*, kThemeColorCount> kSchemeNames = {
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"};

pugi::xml_node clr_scheme_of(const pugi::xml_document& doc) {
  return child_local(child_local(doc.document_element(), "themeElements"), "clrScheme");
}

pugi::xml_node font_scheme_of(const pugi::xml_document& doc) {
  return child_local(child_local(doc.document_element(), "themeElements"), "fontScheme");
}

std::string hex6(std::uint32_t argb) {
  char buf[8];
  format_hex(buf, sizeof(buf), argb & 0xFFFFFFU, 6, true);
  return buf;
}

/// Reads one scheme slot (`a:sysClr lastClr` or `a:srgbClr val`).
std::optional<std::uint32_t> read_scheme_color(const pugi::xml_node& slot) {
  if (!slot) {
    return std::nullopt;
  }
  pugi::xml_node clr = slot.first_child();
  while (clr && clr.type() != pugi::node_element) {
    clr = clr.next_sibling();
  }
  if (!clr) {
    return std::nullopt;
  }
  const std::string_view kind = local_name(clr.name());
  const char* attr = kind == "srgbClr" ? "val" : kind == "sysClr" ? "lastClr" : nullptr;
  const pugi::xml_attribute hex = attr != nullptr ? clr.attribute(attr) : pugi::xml_attribute();
  return hex ? parse_hex_color_rgb(hex.value()) : std::nullopt;
}

std::string font_face(const pugi::xml_node& font_node, bool east_asian) {
  if (!east_asian) {
    return child_local(font_node, "latin").attribute("typeface").value();
  }
  const std::string ea = child_local(font_node, "ea").attribute("typeface").value();
  if (!ea.empty()) {
    return ea;
  }
  for (pugi::xml_node child : font_node.children()) {
    if (child.type() == pugi::node_element && local_name(child.name()) == "font" &&
        std::string_view(child.attribute("script").value()) == "Jpan") {
      return child.attribute("typeface").value();
    }
  }
  return std::string();
}

/// The `a:font script typeface` entries of one `a:majorFont` / `a:minorFont`, in file order.
std::vector<ThemeScriptFont> script_fonts(const pugi::xml_node& font_node) {
  std::vector<ThemeScriptFont> out;
  for (pugi::xml_node child : font_node.children()) {
    if (child.type() == pugi::node_element && local_name(child.name()) == "font") {
      out.push_back({child.attribute("script").value(), child.attribute("typeface").value()});
    }
  }
  return out;
}

std::optional<Theme> parse_theme(const pugi::xml_document& doc) {
  const pugi::xml_node clr = clr_scheme_of(doc);
  if (!clr) {
    return std::nullopt;
  }
  Theme out = default_theme();
  for (std::size_t i = 0; i < kThemeColorCount; ++i) {
    const std::optional<std::uint32_t> argb = read_scheme_color(child_local(clr, kSchemeNames[i]));
    if (!argb) {
      return std::nullopt;
    }
    out.colors[i] = *argb;
  }
  const pugi::xml_node fonts = font_scheme_of(doc);
  if (const pugi::xml_node major = child_local(fonts, "majorFont")) {
    out.fonts.major_latin = font_face(major, false);
    out.fonts.major_ea = font_face(major, true);
    out.major_scripts = script_fonts(major);
  }
  if (const pugi::xml_node minor = child_local(fonts, "minorFont")) {
    out.fonts.minor_latin = font_face(minor, false);
    out.fonts.minor_ea = font_face(minor, true);
    out.minor_scripts = script_fonts(minor);
  }
  return out;
}

}  // namespace

std::string theme_part_path(const Workbook& wb) {
  for (const UnknownRelationship& rel : wb.unknown_workbook_rels()) {
    if (!rel.target_external && rel.type == kRelTheme) {
      return rel.target;
    }
  }
  return kDefaultThemePath;
}

std::string build_default_theme_xml() {
  const Theme& def = default_theme();
  std::string xml = std::string(kXmlDecl) +
                    "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\">"
                    "<a:themeElements><a:clrScheme name=\"Office\">";
  for (std::size_t i = 0; i < kThemeColorCount; ++i) {
    xml.append("<a:").append(kSchemeNames[i]).append("><a:srgbClr val=\"").append(hex6(def.colors[i]));
    xml.append("\"/></a:").append(kSchemeNames[i]).append(">");
  }
  xml += "</a:clrScheme><a:fontScheme name=\"Office\">";
  for (const bool major : {true, false}) {
    const char* tag = major ? "majorFont" : "minorFont";
    xml.append("<a:").append(tag).append("><a:latin typeface=\"");
    xml.append(major ? def.fonts.major_latin : def.fonts.minor_latin);
    xml.append("\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>");
    for (std::size_t i = 0; i < kOfficeScriptCount; ++i) {
      xml.append("<a:font script=\"").append(office_script(i)).append("\" typeface=\"");
      xml.append(office_script_face(i, major)).append("\"/>");
    }
    xml.append("</a:").append(tag).append(">");
  }
  xml += "</a:fontScheme><a:fmtScheme name=\"Office\">";
  const std::string fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
  const auto grad = [](const std::string& stops) {
    return "<a:gradFill rotWithShape=\"1\"><a:gsLst>" + stops +
           "</a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>";
  };
  const auto stop = [](const char* pos, const char* mods) {
    return std::string("<a:gs pos=\"") + pos + "\"><a:schemeClr val=\"phClr\">" + mods + "</a:schemeClr></a:gs>";
  };
  const auto line = [&fill](const char* width) {
    return std::string("<a:ln w=\"") + width + "\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">" + fill +
           "<a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>";
  };
  const std::string no_effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
  xml += "<a:fillStyleLst>" + fill +
         grad(stop("0", "<a:lumMod val=\"110000\"/><a:satMod val=\"105000\"/><a:tint val=\"67000\"/>") +
              stop("50000", "<a:lumMod val=\"105000\"/><a:satMod val=\"103000\"/><a:tint val=\"73000\"/>") +
              stop("100000", "<a:lumMod val=\"105000\"/><a:satMod val=\"109000\"/><a:tint val=\"81000\"/>")) +
         grad(stop("0", "<a:satMod val=\"103000\"/><a:lumMod val=\"102000\"/><a:tint val=\"94000\"/>") +
              stop("50000", "<a:satMod val=\"110000\"/><a:lumMod val=\"100000\"/><a:shade val=\"100000\"/>") +
              stop("100000", "<a:lumMod val=\"99000\"/><a:satMod val=\"120000\"/><a:shade val=\"78000\"/>")) +
         "</a:fillStyleLst>";
  xml += "<a:lnStyleLst>" + line("12700") + line("19050") + line("25400") + "</a:lnStyleLst>";
  xml += "<a:effectStyleLst>" + no_effect + no_effect +
         "<a:effectStyle><a:effectLst><a:outerShdw blurRad=\"57150\" dist=\"19050\" dir=\"5400000\" algn=\"ctr\" "
         "rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"63000\"/></a:srgbClr></a:outerShdw></a:effectLst>"
         "</a:effectStyle></a:effectStyleLst>";
  xml +=
      "<a:bgFillStyleLst>" + fill +
      "<a:solidFill><a:schemeClr val=\"phClr\"><a:tint val=\"95000\"/>"
      "<a:satMod val=\"170000\"/></a:schemeClr></a:solidFill>" +
      grad(stop("0",
                "<a:tint val=\"93000\"/><a:satMod val=\"150000\"/><a:shade val=\"98000\"/><a:lumMod val=\"102000\"/>") +
           stop("50000",
                "<a:tint val=\"98000\"/><a:satMod val=\"130000\"/><a:shade val=\"90000\"/><a:lumMod val=\"103000\"/>") +
           stop("100000", "<a:shade val=\"63000\"/><a:satMod val=\"120000\"/>")) +
      "</a:bgFillStyleLst>";
  xml += "</a:fmtScheme></a:themeElements></a:theme>";
  return xml;
}

namespace {

/// Parses an existing theme part for editing.
Expected<void, Error> load_theme_for_edit(const Workbook& wb, const std::string& path, pugi::xml_document& doc) {
  RETURN_IF_ERROR(ooxml::load_part_dom(wb, path, "theme", doc));
  if (!parse_theme(doc)) {
    return make_error(FormulonErrorCode::kIoXmlParse, "theme: part is not a parseable theme", "part=" + path);
  }
  return Expected<void, Error>::Ok();
}

/// Opens the theme part for editing, generating and registering a default one when absent.
Expected<std::string, Error> open_theme_for_edit(Workbook& wb, pugi::xml_document& doc) {
  std::string path = theme_part_path(wb);
  if (ooxml::find_passthrough_part(wb, path) == nullptr) {
    const std::string xml = build_default_theme_xml();
    PassthroughPart part(path, kThemeContentType, std::vector<std::uint8_t>(xml.begin(), xml.end()));
    RETURN_IF_ERROR(wb.add_passthrough_part(std::move(part)));
    wb.add_workbook_relationship(std::string(kRelTheme), path);
  }
  RETURN_IF_ERROR(load_theme_for_edit(wb, path, doc));
  return path;
}

/// The `a:font` entry for `script`, or a null node.
pugi::xml_node script_font_node(pugi::xml_node font_node, std::string_view script) {
  for (pugi::xml_node child : font_node.children()) {
    if (child.type() == pugi::node_element && local_name(child.name()) == "font" &&
        std::string_view(child.attribute("script").value()) == script) {
      return child;
    }
  }
  return pugi::xml_node();
}

/// Sets the face of the `a:font` entry for `script`, appending the entry when absent.
void set_script_face(pugi::xml_node font_node, std::string_view script, std::string_view typeface) {
  if (pugi::xml_node existing = script_font_node(font_node, script)) {
    set_attr(existing, "typeface", typeface);
    return;
  }
  pugi::xml_node added = font_node.append_child((std::string(qname_prefix_colon(font_node.name())) + "font").c_str());
  set_attr(added, "script", script);
  set_attr(added, "typeface", typeface);
}

/// Writes the Latin and East Asian faces of one `a:majorFont` / `a:minorFont`.
void patch_font(pugi::xml_node font_node, const std::string& latin, const std::string& east_asian) {
  const std::string prefix(qname_prefix_colon(font_node.name()));
  pugi::xml_node latin_node = child_local(font_node, "latin");
  if (!latin_node) {
    latin_node = font_node.prepend_child((prefix + "latin").c_str());
  }
  set_attr(latin_node, "typeface", latin);
  pugi::xml_node ea_node = child_local(font_node, "ea");
  if (ea_node && *ea_node.attribute("typeface").value() != '\0') {
    set_attr(ea_node, "typeface", east_asian);
    return;
  }
  // An empty face with no Jpan entry is the part's current state; adding an empty entry would change it.
  if (east_asian.empty() && !script_font_node(font_node, "Jpan")) {
    return;
  }
  set_script_face(font_node, "Jpan", east_asian);
}

bool same_scripts(const std::vector<ThemeScriptFont>& a, const std::vector<ThemeScriptFont>& b) {
  return std::equal(a.begin(), a.end(), b.begin(), b.end(), [](const ThemeScriptFont& x, const ThemeScriptFont& y) {
    return x.script == y.script && x.typeface == y.typeface;
  });
}

bool same_fonts(const Theme& a, const Theme& b) {
  return a.fonts.major_latin == b.fonts.major_latin && a.fonts.major_ea == b.fonts.major_ea &&
         a.fonts.minor_latin == b.fonts.minor_latin && a.fonts.minor_ea == b.fonts.minor_ea &&
         same_scripts(a.major_scripts, b.major_scripts) && same_scripts(a.minor_scripts, b.minor_scripts);
}

// The theme's major or minor face for `script`; null when the theme names none.
const std::string* theme_face(const Theme& theme, bool major, const char* script) {
  if (*script == '\0') {
    return &(major ? theme.fonts.major_latin : theme.fonts.minor_latin);
  }
  for (const ThemeScriptFont& font : major ? theme.major_scripts : theme.minor_scripts) {
    if (font.script == script) {
      return &font.typeface;
    }
  }
  return nullptr;
}

bool is_scheme_font(const FontRecord& font) noexcept {
  return font.scheme == kFontSchemeMajor || font.scheme == kFontSchemeMinor;
}

}  // namespace

void resolve_scheme_font_name(FontRecord& font, const Theme& theme, ExcelLocale locale) {
  if (!is_scheme_font(font)) {
    return;
  }
  // A missing or empty entry for the script leaves the stored name, as Excel does.
  const std::string* face = theme_face(theme, font.scheme == kFontSchemeMajor, theme_font_script(locale));
  if (face != nullptr && !face->empty()) {
    font.name = *face;
  }
}

void resolve_scheme_font_name(FontRecord& font, const Workbook& wb) {
  if (!is_scheme_font(font)) {
    return;
  }
  const Theme theme = wb.load_theme().theme;
  if (check_xml_memory()) {
    resolve_scheme_font_name(font, theme, wb.excel_profile().locale);
  }
}

void resolve_scheme_font_names(Workbook& wb) {
  // The style table's fonts and the copies note and cell runs carry, so a run still matches its table entry.
  std::vector<FontRecord*> fonts;
  for (FontRecord& font : wb.mutable_styles().fonts) {
    if (is_scheme_font(font)) {
      fonts.push_back(&font);
    }
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (CellComment& note : wb.sheet(i).mutable_comments()) {
      for (TextRun& run : note.runs) {
        if (run.font.has_value() && is_scheme_font(*run.font)) {
          fonts.push_back(&*run.font);
        }
      }
    }
    wb.sheet(i).edit_cell_run_fonts([&fonts](FontRecord& font) {
      if (is_scheme_font(font)) {
        fonts.push_back(&font);
      }
    });
  }
  if (fonts.empty()) {
    return;
  }
  const Theme theme = wb.load_theme().theme;
  if (!check_xml_memory()) {  // `theme` may be the default one
    return;
  }
  const ExcelLocale locale = wb.excel_profile().locale;
  for (FontRecord* font : fonts) {
    resolve_scheme_font_name(*font, theme, locale);
  }
}

Expected<void, Error> check_theme_part(const std::vector<std::uint8_t>& bytes, const std::string& path) {
  pugi::xml_document doc;
  auto loaded = load_xml_buffer(doc, bytes, "theme", path);
  if (!loaded && loaded.error().code == FormulonErrorCode::kOutOfMemory) {
    return loaded;
  }
  if (!loaded || !parse_theme(doc)) {
    return make_error(FormulonErrorCode::kIoXmlParse, "theme: part is not a parseable theme", "part=" + path);
  }
  return Expected<void, Error>::Ok();
}

void mark_formulas_dirty_if_fonts_changed(Workbook& wb, const Theme& before) {
  const bool same = same_fonts(before, load_theme(wb).theme);
  if (!same || !check_xml_memory()) {
    wb.mark_all_formulas_dirty();
  }
}

LoadedTheme load_theme(const Workbook& wb) {
  LoadedTheme out;
  out.theme = default_theme();
  const PassthroughPart* part = ooxml::find_passthrough_part(wb, theme_part_path(wb));
  if (part == nullptr) {
    return out;
  }
  out.source = ThemeSource::kUnparseable;
  pugi::xml_document doc;
  if (!load_xml_buffer(doc, part->bytes, "theme", part->path)) {
    return out;
  }
  if (std::optional<Theme> parsed = parse_theme(doc)) {
    out.theme = std::move(*parsed);
    out.source = ThemeSource::kPart;
  }
  return out;
}

void drop_default_theme_version(Workbook& wb) {
  const std::string& raw = wb.workbook_pr_xml();
  pugi::xml_document doc;
  const std::string_view source = raw.empty() ? std::string_view("<workbookPr/>") : std::string_view(raw);
  if (!doc.load_buffer(source.data(), source.size(), pugi::parse_default, pugi::encoding_utf8)) {
    return;
  }
  pugi::xml_node root = doc.first_child();
  if (!root || std::string_view(root.name()) != "workbookPr") {
    return;
  }
  root.remove_attribute("defaultThemeVersion");
  wb.set_workbook_pr_xml(kept_xml(root, raw));
}

Expected<void, Error> set_theme_colors(Workbook& wb, const ThemeColors& colors) {
  pugi::xml_document doc;
  auto path_or = open_theme_for_edit(wb, doc);
  if (!path_or) {
    return Expected<void, Error>(std::move(path_or.error()));
  }
  const pugi::xml_node clr = clr_scheme_of(doc);
  const std::string prefix(qname_prefix_colon(clr.name()));
  for (std::size_t i = 0; i < kThemeColorCount; ++i) {
    pugi::xml_node slot = child_local(clr, kSchemeNames[i]);
    while (slot.first_child()) {
      slot.remove_child(slot.first_child());
    }
    set_attr(slot.append_child((prefix + "srgbClr").c_str()), "val", hex6(colors[i]));
  }
  RETURN_IF_ERROR(ooxml::store_part_dom(wb, path_or.value(), doc));
  drop_default_theme_version(wb);
  return Expected<void, Error>();
}

Expected<void, Error> check_theme_fonts(const Workbook& wb, bool need_major, bool need_minor) {
  // A generated default theme has both font nodes.
  const std::string path = theme_part_path(wb);
  if (ooxml::find_passthrough_part(wb, path) == nullptr) {
    return Expected<void, Error>::Ok();
  }
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_theme_for_edit(wb, path, doc));
  const pugi::xml_node scheme = font_scheme_of(doc);
  if ((need_major && !child_local(scheme, "majorFont")) || (need_minor && !child_local(scheme, "minorFont"))) {
    return make_error(FormulonErrorCode::kIoXmlParse, "theme: font scheme has no major/minor font", "part=" + path);
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> check_theme_script_font(const Workbook& wb, bool major, std::string_view script,
                                              std::string_view typeface) {
  bool valid = script.size() == 4U;
  for (const char c : script) {
    valid = valid && strings::is_ascii_alpha(c);
  }
  if (!valid || typeface.empty()) {
    return make_error(FormulonErrorCode::kInvalidArgument,
                      valid ? "theme: typeface must not be empty" : "theme: script must be four ASCII letters",
                      "script=" + std::string(script));
  }
  return check_theme_fonts(wb, major, !major);
}

Expected<void, Error> set_theme_fonts(Workbook& wb, const ThemeFonts& fonts) {
  RETURN_IF_ERROR(check_theme_fonts(wb, true, true));
  pugi::xml_document doc;
  auto path_or = open_theme_for_edit(wb, doc);
  if (!path_or) {
    return Expected<void, Error>(std::move(path_or.error()));
  }
  const pugi::xml_node scheme = font_scheme_of(doc);
  const pugi::xml_node major = child_local(scheme, "majorFont");
  const pugi::xml_node minor = child_local(scheme, "minorFont");
  const Theme before = load_theme(wb).theme;
  patch_font(major, fonts.major_latin, fonts.major_ea);
  patch_font(minor, fonts.minor_latin, fonts.minor_ea);
  RETURN_IF_ERROR(ooxml::store_part_dom(wb, path_or.value(), doc));
  drop_default_theme_version(wb);
  resolve_scheme_font_names(wb);
  mark_formulas_dirty_if_fonts_changed(wb, before);
  return Expected<void, Error>();
}

Expected<void, Error> set_theme_script_font(Workbook& wb, bool major, std::string_view script,
                                            std::string_view typeface) {
  RETURN_IF_ERROR(check_theme_script_font(wb, major, script, typeface));
  pugi::xml_document doc;
  auto path_or = open_theme_for_edit(wb, doc);
  if (!path_or) {
    return Expected<void, Error>(std::move(path_or.error()));
  }
  const pugi::xml_node font_node = child_local(font_scheme_of(doc), major ? "majorFont" : "minorFont");
  const Theme before = load_theme(wb).theme;
  set_script_face(font_node, script, typeface);
  RETURN_IF_ERROR(ooxml::store_part_dom(wb, path_or.value(), doc));
  drop_default_theme_version(wb);
  resolve_scheme_font_names(wb);
  mark_formulas_dirty_if_fonts_changed(wb, before);
  return Expected<void, Error>();
}

Expected<void, Error> reset_theme(Workbook& wb) {
  // The rel is dropped after the path is read: without it the path falls back to the default.
  const std::string path = theme_part_path(wb);
  if (ooxml::find_passthrough_part(wb, path) == nullptr) {
    return Expected<void, Error>();
  }
  const Theme before = load_theme(wb).theme;
  std::vector<UnknownRelationship> rels = wb.unknown_workbook_rels();
  rels.erase(std::remove_if(rels.begin(), rels.end(),
                            [&path](const UnknownRelationship& rel) {
                              return !rel.target_external && rel.type == kRelTheme &&
                                     (rel.target == path || "xl/" + rel.target == path);
                            }),
             rels.end());
  wb.set_unknown_workbook_rels(std::move(rels));
  ooxml::remove_orphans(wb, {path});
  resolve_scheme_font_names(wb);
  mark_formulas_dirty_if_fonts_changed(wb, before);
  return Expected<void, Error>();
}

}  // namespace formulon::io
