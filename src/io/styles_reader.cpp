//
// Implementation of the styles reader. See styles_reader.h for the
// public contract.
//
// Built-in number-format ids (0..163) are owned by `styles.cpp` and exposed
// via `builtin_num_fmt(id)`; this reader resolves builtins through that
// helper rather than carrying a duplicate table.

#include "io/styles_reader.h"

#include <charconv>
#include <cstdint>
#include <cstring>
#include <initializer_list>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <type_traits>
#include <utility>
#include <vector>

#include "io/color_spec_xml.h"
#include "io/ooxml_defs.h"
#include "io/styles_vocab.h"
#include "io/xml_utils.h"
#include "io/xsd_bool.h"
#include "io/xsd_double.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace {

/// Extracts an explicit OOXML `rgb` value from a style colour element.
///
/// Recognises `rgb="AARRGGBB"` (8-hex) and `rgb="RRGGBB"` (6-hex; alpha
/// defaults to opaque `0xFF`). Falls back to `fallback` when the element is
/// absent or has no valid `rgb` attribute. Theme, indexed, and auto selectors
/// are deliberately not resolved here; `ColorSpec` carries their
/// authoritative selector and this value is only a literal/compatibility
/// fallback for callers that cannot resolve selectors.
///
/// The hex-decoding loop is shared with `cf_reader.cpp` via
/// `parse_rgb_hex()` in `xml_utils.h`.
std::uint32_t ParseColorArgb(const pugi::xml_node& color, std::uint32_t fallback) {
  if (!color) {
    return fallback;
  }
  return parse_rgb_hex(color.attribute("rgb").value(), fallback);
}

/// `FindStyleToken` fallback for strict callers; no table has this many entries.
constexpr std::uint8_t kNoStyleToken = 0xFF;

/// Returns the ordinal of `s` in a `styles_vocab.h` table, or `fallback`
/// when the token is absent from it.
std::uint8_t FindStyleToken(const char* const* names, std::size_t count, std::string_view s, std::uint8_t fallback) {
  for (std::size_t i = 0; i < count; ++i) {
    if (s == names[i]) {
      return static_cast<std::uint8_t>(i);
    }
  }
  return fallback;
}

/// Parses a `<vertAlign val="..."/>` run into the `FontRecord::vert_align`
/// ordinal. Missing / baseline / unknown collapse to 0 (baseline).
std::uint8_t ParseVertAlign(std::string_view s) {
  return FindStyleToken(kVertAlignNames, kVertAlignCount, s, 0);
}

/// Parses a `<scheme val="..."/>` link into the `FontRecord::scheme`
/// ordinal. An unknown value collapses to 0, which writes no element:
/// preserving an uninterpretable link would let the writer emit a theme
/// reference Excel cannot resolve.
std::uint8_t ParseFontScheme(std::string_view s) {
  return FindStyleToken(kFontSchemeNames, kFontSchemeCount, s, 0);
}

/// Maps OOXML border-style strings to the integer ordinal stored in
/// `BorderSide::style`. Unknown strings collapse to `0` (none).
std::uint8_t ParseBorderStyle(std::string_view s) {
  return FindStyleToken(kBorderStyleNames, kBorderStyleCount, s, 0);
}

std::uint8_t ParseUnderline(std::string_view s) {
  return FindStyleToken(kUnderlineNames, kUnderlineCount, s, 0);
}

std::uint8_t ParseFillPattern(std::string_view s) {
  return FindStyleToken(kFillPatternNames, kFillPatternCount, s, 0);
}

Expected<std::int32_t, Error> ParseI32Attribute(const pugi::xml_attribute& attr, std::int32_t default_value,
                                                std::string_view section, std::size_t index);

/// The low byte of an `xsd:int` font `<family>` / `<charset>` value, as Excel
/// keeps it (300 -> 44, -1 -> 255); a value whose low byte is 0 reads as absent,
/// since Excel drops it on save. A value outside `xsd:int` fails the load.
Expected<std::optional<std::uint8_t>, Error> ReadFontByte(const pugi::xml_node& font, const char* child) {
  const pugi::xml_node node = font.child(child);
  if (!node) {
    return std::optional<std::uint8_t>();
  }
  std::size_t index = 0;
  for (pugi::xml_node prev = font.previous_sibling(font.name()); prev; prev = prev.previous_sibling(font.name())) {
    ++index;
  }
  ASSIGN_OR_RETURN(const std::int32_t value, ParseI32Attribute(node.attribute("val"), 0, child, index));
  const auto low = static_cast<std::uint8_t>(static_cast<std::uint32_t>(value) & 0xFFU);
  return low == 0U ? std::optional<std::uint8_t>() : std::optional<std::uint8_t>(low);
}

}  // namespace

Expected<FontRecord, Error> read_font(const pugi::xml_node& f) {
  FontRecord rec;
  // A rich-text run's `<rPr>` names its font `<rFont>`.
  pugi::xml_node name = f.child("name");
  if (!name) {
    name = f.child("rFont");
  }
  if (name) {
    rec.name = name.attribute("val").value();
  }
  pugi::xml_node sz = f.child("sz");
  rec.has_size = static_cast<bool>(sz);
  if (sz) {
    // A font cannot be smaller than nothing, and a non-finite size feeds
    // the row-height estimate, so an unusable value keeps Excel's default.
    double size = 0.0;
    if (parse_xsd_nonneg_double(attr_str(sz, "val"), &size)) {
      rec.size = size;
    }
  }
  if (const pugi::xml_node bold = f.child("b")) {
    rec.has_bold = true;
    rec.bold = read_xsd_bool(bold, "val", true);
  }
  if (const pugi::xml_node italic = f.child("i")) {
    rec.has_italic = true;
    rec.italic = read_xsd_bool(italic, "val", true);
  }
  if (const pugi::xml_node strike = f.child("strike")) {
    rec.has_strike = true;
    rec.strike = read_xsd_bool(strike, "val", true);
  }
  if (const pugi::xml_node outline = f.child("outline")) {
    rec.has_outline = true;
    rec.outline = read_xsd_bool(outline, "val", true);
  }
  if (const pugi::xml_node shadow = f.child("shadow")) {
    rec.has_shadow = true;
    rec.shadow = read_xsd_bool(shadow, "val", true);
  }
  if (const pugi::xml_node condense = f.child("condense")) {
    rec.has_condense = true;
    rec.condense = read_xsd_bool(condense, "val", true);
  }
  if (const pugi::xml_node extend = f.child("extend")) {
    rec.has_extend = true;
    rec.extend = read_xsd_bool(extend, "val", true);
  }
  pugi::xml_node u = f.child("u");
  if (u) {
    // `<u/>` defaults to "single" per OOXML.
    const std::string_view val = u.attribute("val").value();
    rec.underline = val.empty() ? 1U : ParseUnderline(val);
  }
  if (pugi::xml_node va = f.child("vertAlign")) {
    rec.vert_align = ParseVertAlign(va.attribute("val").value());
  }
  ASSIGN_OR_RETURN(const std::optional<std::uint8_t> family, ReadFontByte(f, "family"));
  rec.has_family = family.has_value();
  rec.family = family.value_or(0U);
  ASSIGN_OR_RETURN(const std::optional<std::uint8_t> charset, ReadFontByte(f, "charset"));
  rec.has_charset = charset.has_value();
  rec.charset = charset.value_or(0U);
  if (pugi::xml_node scheme = f.child("scheme")) {
    rec.scheme = ParseFontScheme(scheme.attribute("val").value());
  }
  rec.color_argb = ParseColorArgb(f.child("color"), 0xFF000000U);
  rec.color = read_color_spec(f.child("color"));
  return rec;
}

namespace {

/// Fills `out` from a `<gradientFill>`; one holding more than
/// `kMaxGradientStops` stops fails the load rather than losing the excess.
Expected<void, Error> ParseGradientFill(const pugi::xml_node& node, GradientFill* out) {
  std::size_t stop_count = 0;
  for (pugi::xml_node stop = node.child("stop"); stop; stop = stop.next_sibling("stop")) {
    ++stop_count;
  }
  if (stop_count > kMaxGradientStops) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit, "styles.xml: gradient fill holds too many stops",
                      limit_context("gradient_stops", stop_count, kMaxGradientStops));
  }
  out->path = attr_str(node, "type") == "path";
  out->degree = attr_f64(node, "degree", 0.0);
  out->left = attr_f64(node, "left", 0.0);
  out->right = attr_f64(node, "right", 0.0);
  out->top = attr_f64(node, "top", 0.0);
  out->bottom = attr_f64(node, "bottom", 0.0);
  for (pugi::xml_node stop = node.child("stop"); stop; stop = stop.next_sibling("stop")) {
    GradientStop entry;
    entry.position = attr_f64(stop, "position", 0.0);
    entry.argb = ParseColorArgb(stop.child("color"), 0U);
    entry.color = read_color_spec(stop.child("color"));
    out->stops.push_back(entry);
  }
  return {};
}

Expected<FillRecord, Error> ParseFillNode(const pugi::xml_node& fill) {
  FillRecord rec;
  if (pugi::xml_node gradient = fill.child("gradientFill")) {
    rec.has_gradient = true;
    RETURN_IF_ERROR(ParseGradientFill(gradient, &rec.gradient));
    return rec;
  }
  pugi::xml_node pattern = fill.child("patternFill");
  if (pattern) {
    rec.pattern = ParseFillPattern(pattern.attribute("patternType").value());
    rec.pattern_stated = static_cast<bool>(pattern.attribute("patternType"));
    rec.fg_argb = ParseColorArgb(pattern.child("fgColor"), 0U);
    rec.bg_argb = ParseColorArgb(pattern.child("bgColor"), 0U);
    rec.fg = read_color_spec(pattern.child("fgColor"));
    rec.bg = read_color_spec(pattern.child("bgColor"));
  }
  return rec;
}

void ReadBorderSide(const pugi::xml_node& side, BorderSide* out) {
  if (!side) {
    return;
  }
  out->style = ParseBorderStyle(side.attribute("style").value());
  out->color_argb = ParseColorArgb(side.child("color"), 0U);
  out->color = read_color_spec(side.child("color"));
}

std::string CaptureExtraAttrs(const pugi::xml_node& node, std::initializer_list<std::string_view> known) {
  std::vector<std::pair<std::string, std::string>> extra;
  capture_unknown_attrs(node, known, extra);
  std::string out;
  append_raw_attrs(out, extra);
  return out;
}

BorderRecord ParseBorderNode(const pugi::xml_node& b) {
  BorderRecord rec;
  rec.diagonal_up = b.attribute("diagonalUp").as_bool(false);
  rec.diagonal_down = b.attribute("diagonalDown").as_bool(false);
  rec.extra_attrs = CaptureExtraAttrs(b, {"diagonalUp", "diagonalDown"});
  ReadBorderSide(b.child("left"), &rec.left);
  ReadBorderSide(b.child("right"), &rec.right);
  ReadBorderSide(b.child("top"), &rec.top);
  ReadBorderSide(b.child("bottom"), &rec.bottom);
  ReadBorderSide(b.child("diagonal"), &rec.diagonal);
  for (const char* leading : {"start", "end"}) {
    if (const pugi::xml_node node = b.child(leading); node) {
      append_raw_xml(rec.leading_children_xml, node);
    }
  }
  capture_unknown_children(b, {"start", "end", "left", "right", "top", "bottom", "diagonal"},
                           rec.trailing_children_xml);
  return rec;
}

/// Fills `out` from the `<item_name>` children of `<list_name>`; a missing or
/// empty list leaves the single default record every index may refer to.
template <typename Record, typename ParseNode>
void ReadRecordList(const pugi::xml_node& root, const char* list_name, const char* item_name, std::vector<Record>& out,
                    ParseNode parse_node) {
  pugi::xml_node list = root.child(list_name);
  if (!list) {
    out.emplace_back();
    return;
  }
  for (pugi::xml_node n = list.child(item_name); n; n = n.next_sibling(item_name)) {
    out.push_back(parse_node(n));
  }
  if (out.empty()) {
    out.emplace_back();
  }
}

Expected<void, Error> ReadFonts(const pugi::xml_node& root, std::vector<FontRecord>& out) {
  for (pugi::xml_node n = root.child("fonts").child("font"); n; n = n.next_sibling("font")) {
    ASSIGN_OR_RETURN(FontRecord rec, read_font(n));
    out.push_back(std::move(rec));
  }
  if (out.empty()) {
    out.emplace_back();
  }
  return {};
}

Expected<void, Error> ReadFills(const pugi::xml_node& root, std::vector<FillRecord>& out) {
  pugi::xml_node list = root.child("fills");
  for (pugi::xml_node n = list.child("fill"); n; n = n.next_sibling("fill")) {
    ASSIGN_OR_RETURN(FillRecord rec, ParseFillNode(n));
    out.push_back(std::move(rec));
  }
  if (out.empty()) {
    out.emplace_back();
  }
  return {};
}

void ReadNumFmts(const pugi::xml_node& root, StylesTable& table) {
  pugi::xml_node num_fmts = root.child("numFmts");
  if (!num_fmts) {
    return;
  }
  for (pugi::xml_node n = num_fmts.child("numFmt"); n; n = n.next_sibling("numFmt")) {
    NumFmtRecord rec;
    rec.id = static_cast<std::uint16_t>(parse_xml_u32_attr(n.attribute("numFmtId"), 0U));
    rec.format_string_index = static_cast<std::uint32_t>(table.num_fmt_strings.size());
    table.num_fmt_strings.emplace_back(n.attribute("formatCode").value());
    table.num_fmts.push_back(rec);
  }
}

std::string XfContext(std::string_view section, std::size_t index, std::string_view attr, std::string_view value) {
  std::string context = "context=styles_reader part=xl/styles.xml section=";
  context.append(section);
  context.append(" index=");
  context.append(std::to_string(index));
  context.append(" attribute=");
  context.append(attr);
  context.append(" value=");
  context.append(value);
  return context;
}

Error InvalidXfAttribute(std::string_view section, std::size_t index, std::string_view attr, std::string_view value) {
  return make_error(FormulonErrorCode::kIoSheetCorrupt, "styles.xml: invalid style attribute",
                    XfContext(section, index, attr, value));
}

std::string CollapseXmlWhitespace(std::string_view text) {
  std::string out;
  out.reserve(text.size());
  bool pending_space = false;
  for (const char ch : text) {
    if (is_xml_space(ch)) {
      if (!out.empty()) {
        pending_space = true;
      }
      continue;
    }
    if (pending_space) {
      out.push_back(' ');
      pending_space = false;
    }
    out.push_back(ch);
  }
  return out;
}

template <typename T>
Expected<T, Error> ParseIntegerAttribute(const pugi::xml_attribute& attr, T default_value, std::string_view section,
                                         std::size_t index) {
  if (!attr) {
    return default_value;
  }
  const std::string collapsed = CollapseXmlWhitespace(attr.value());
  std::string_view text(collapsed);
  if (text.empty()) {
    return InvalidXfAttribute(section, index, attr.name(), text);
  }
  if constexpr (std::is_unsigned_v<T>) {
    if (text.front() == '-') {
      return InvalidXfAttribute(section, index, attr.name(), text);
    }
    if (text.front() == '+') {
      text.remove_prefix(1U);
      if (text.empty()) {
        return InvalidXfAttribute(section, index, attr.name(), text);
      }
    }
  } else if (text.front() == '+') {
    text.remove_prefix(1U);
    if (text.empty()) {
      return InvalidXfAttribute(section, index, attr.name(), text);
    }
  }
  T value{};
  const auto parsed = std::from_chars(text.data(), text.data() + text.size(), value);
  if (parsed.ec != std::errc() || parsed.ptr != text.data() + text.size()) {
    return InvalidXfAttribute(section, index, attr.name(), text);
  }
  return value;
}

Expected<std::uint32_t, Error> ParseU32Attribute(const pugi::xml_attribute& attr, std::uint32_t default_value,
                                                 std::string_view section, std::size_t index) {
  return ParseIntegerAttribute<std::uint32_t>(attr, default_value, section, index);
}

Expected<std::int32_t, Error> ParseI32Attribute(const pugi::xml_attribute& attr, std::int32_t default_value,
                                                std::string_view section, std::size_t index) {
  return ParseIntegerAttribute<std::int32_t>(attr, default_value, section, index);
}

Expected<std::uint16_t, Error> ParseU16Attribute(const pugi::xml_attribute& attr, std::uint16_t default_value,
                                                 std::string_view section, std::size_t index) {
  ASSIGN_OR_RETURN(auto parsed, ParseU32Attribute(attr, default_value, section, index));
  if (parsed > std::numeric_limits<std::uint16_t>::max()) {
    return InvalidXfAttribute(section, index, attr.name(), attr.value());
  }
  return static_cast<std::uint16_t>(parsed);
}

Expected<bool, Error> ParseBoolAttribute(const pugi::xml_attribute& attr, bool default_value, std::string_view section,
                                         std::size_t index) {
  if (!attr) {
    return default_value;
  }
  const std::string text = CollapseXmlWhitespace(attr.value());
  if (const std::optional<bool> v = parse_xsd_bool_strict(text)) {
    return *v;
  }
  return InvalidXfAttribute(section, index, attr.name(), text);
}

/// Strict parse of an `xsd:string`-derived alignment attribute: whitespace is
/// significant (` center ` is not `center`), so a padded or unknown token is
/// rejected. An absent attribute yields `absent_ordinal`.
Expected<std::uint8_t, Error> ParseAlignStrict(const pugi::xml_attribute& attr, const char* const* names,
                                               std::size_t count, std::uint8_t absent_ordinal, std::string_view section,
                                               std::size_t index) {
  if (!attr) {
    return absent_ordinal;
  }
  const std::string_view value(attr.value());
  const std::uint8_t ordinal = FindStyleToken(names, count, value, kNoStyleToken);
  if (ordinal != kNoStyleToken) {
    return ordinal;
  }
  return InvalidXfAttribute(section, index, attr.name(), value);
}

Expected<std::uint8_t, Error> ParseHorizontalAlignStrict(const pugi::xml_attribute& attr, std::string_view section,
                                                         std::size_t index) {
  return ParseAlignStrict(attr, kHorizontalAlignNames, kHorizontalAlignCount, 0, section, index);
}

Expected<std::uint8_t, Error> ParseVerticalAlignStrict(const pugi::xml_attribute& attr, std::string_view section,
                                                       std::size_t index) {
  return ParseAlignStrict(attr, kVerticalAlignNames, kVerticalAlignCount, 2, section, index);
}

/// The `CT_CellAlignment` attributes the model holds, in the order a malformed one is reported.
constexpr const char* kAlignmentAttributeNames[] = {"horizontal",      "vertical",     "wrapText",
                                                    "justifyLastLine", "textRotation", "indent",
                                                    "relativeIndent",  "shrinkToFit",  "readingOrder"};

/// The `CT_CellProtection` attributes, in the order a malformed one is reported.
constexpr const char* kProtectionAttributeNames[] = {"locked", "hidden"};

/// Stores one `<protection>` attribute in `rec`, marking it stated; `rec` is untouched when the value is malformed.
/// An attribute the model does not hold is ignored.
Expected<void, Error> ReadProtectionAttribute(const pugi::xml_attribute& attr, CellXf* rec, std::string_view section,
                                              std::size_t index) {
  const std::string_view name(attr.name());
  if (name == "locked") {
    ASSIGN_OR_RETURN(const bool value, ParseBoolAttribute(attr, true, section, index));
    rec->locked = value;
    rec->has_locked = true;
  } else if (name == "hidden") {
    ASSIGN_OR_RETURN(const bool value, ParseBoolAttribute(attr, false, section, index));
    rec->hidden = value;
    rec->has_hidden = true;
  }
  return Expected<void, Error>::Ok();
}

/// Stores one `<alignment>` attribute in `rec`, marking it stated; `rec` is untouched when the value is malformed
/// or outside its OOXML range. An attribute the model does not hold is ignored.
Expected<void, Error> ReadAlignmentAttribute(const pugi::xml_attribute& attr, CellXf* rec, std::string_view section,
                                             std::size_t index) {
  const std::string_view name(attr.name());
  if (name == "horizontal") {
    ASSIGN_OR_RETURN(const std::uint8_t value, ParseHorizontalAlignStrict(attr, section, index));
    rec->horizontal_align = value;
    rec->has_horizontal_align = true;
  } else if (name == "vertical") {
    ASSIGN_OR_RETURN(const std::uint8_t value, ParseVerticalAlignStrict(attr, section, index));
    rec->vertical_align = value;
    rec->has_vertical_align = true;
  } else if (name == "wrapText") {
    ASSIGN_OR_RETURN(const bool value, ParseBoolAttribute(attr, false, section, index));
    rec->wrap_text = value;
    rec->has_wrap_text = true;
  } else if (name == "justifyLastLine") {
    ASSIGN_OR_RETURN(const bool value, ParseBoolAttribute(attr, false, section, index));
    rec->justify_last_line = value;
    rec->has_justify_last_line = true;
  } else if (name == "textRotation") {
    ASSIGN_OR_RETURN(const std::uint32_t value, ParseU32Attribute(attr, 0U, section, index));
    if (value > 180U && value != 255U) {
      return InvalidXfAttribute(section, index, name, attr.value());
    }
    rec->text_rotation = value;
    rec->has_text_rotation = true;
  } else if (name == "indent") {
    ASSIGN_OR_RETURN(const std::uint32_t value, ParseU32Attribute(attr, 0U, section, index));
    if (value > 255U) {
      return InvalidXfAttribute(section, index, name, attr.value());
    }
    rec->indent = value;
    rec->has_indent = true;
  } else if (name == "relativeIndent") {
    ASSIGN_OR_RETURN(const std::int32_t value, ParseI32Attribute(attr, 0, section, index));
    rec->relative_indent = value;
    rec->has_relative_indent = true;
  } else if (name == "shrinkToFit") {
    ASSIGN_OR_RETURN(const bool value, ParseBoolAttribute(attr, false, section, index));
    rec->shrink_to_fit = value;
    rec->has_shrink_to_fit = true;
  } else if (name == "readingOrder") {
    ASSIGN_OR_RETURN(const std::uint32_t value, ParseU32Attribute(attr, 0U, section, index));
    if (value > 2U) {
      return InvalidXfAttribute(section, index, name, attr.value());
    }
    rec->reading_order = value;
    rec->has_reading_order = true;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> ParseCellXfNode(const pugi::xml_node& xf, CellXf* rec, std::string_view section,
                                      std::size_t index) {
  ASSIGN_OR_RETURN(rec->font_index, ParseU32Attribute(xf.attribute("fontId"), 0U, section, index));
  ASSIGN_OR_RETURN(rec->fill_index, ParseU32Attribute(xf.attribute("fillId"), 0U, section, index));
  ASSIGN_OR_RETURN(rec->border_index, ParseU32Attribute(xf.attribute("borderId"), 0U, section, index));
  ASSIGN_OR_RETURN(rec->num_fmt_id, ParseU16Attribute(xf.attribute("numFmtId"), 0U, section, index));
  ASSIGN_OR_RETURN(rec->xf_id, ParseU32Attribute(xf.attribute("xfId"), 0U, section, index));
  ASSIGN_OR_RETURN(rec->apply_number_format,
                   ParseBoolAttribute(xf.attribute("applyNumberFormat"), false, section, index));
  ASSIGN_OR_RETURN(rec->apply_font, ParseBoolAttribute(xf.attribute("applyFont"), false, section, index));
  ASSIGN_OR_RETURN(rec->apply_fill, ParseBoolAttribute(xf.attribute("applyFill"), false, section, index));
  ASSIGN_OR_RETURN(rec->apply_border, ParseBoolAttribute(xf.attribute("applyBorder"), false, section, index));
  ASSIGN_OR_RETURN(rec->apply_alignment, ParseBoolAttribute(xf.attribute("applyAlignment"), false, section, index));
  ASSIGN_OR_RETURN(rec->apply_protection, ParseBoolAttribute(xf.attribute("applyProtection"), false, section, index));
  ASSIGN_OR_RETURN(rec->quote_prefix, ParseBoolAttribute(xf.attribute("quotePrefix"), false, section, index));
  rec->extra_attrs =
      CaptureExtraAttrs(xf, {"fontId", "fillId", "borderId", "numFmtId", "xfId", "applyNumberFormat", "applyFont",
                             "applyFill", "applyBorder", "applyAlignment", "applyProtection", "quotePrefix"});

  if (const pugi::xml_node align = xf.child("alignment")) {
    rec->has_alignment = true;
    for (const char* const name : kAlignmentAttributeNames) {
      if (const pugi::xml_attribute attr = align.attribute(name)) {
        RETURN_IF_ERROR(ReadAlignmentAttribute(attr, rec, section, index));
      }
    }
  }
  if (const pugi::xml_node protection = xf.child("protection")) {
    rec->has_protection = true;
    // Schema defaults: locked=true, hidden=false. A cell is only
    // unlocked when it explicitly carries locked="0".
    for (const char* const name : kProtectionAttributeNames) {
      if (const pugi::xml_attribute attr = protection.attribute(name)) {
        RETURN_IF_ERROR(ReadProtectionAttribute(attr, rec, section, index));
      }
    }
  }
  capture_unknown_children(xf, {"alignment", "protection"}, rec->trailing_children_xml);
  return Expected<void, Error>::Ok();
}

/// Parses every `<xf>` child of `xfs` into `out`, labelling errors with `section`.
Expected<void, Error> ReadXfNodes(const pugi::xml_node& xfs, std::string_view section, std::vector<CellXf>& out) {
  std::size_t index = 0;
  for (pugi::xml_node xf = xfs.child("xf"); xf; xf = xf.next_sibling("xf")) {
    CellXf rec;
    RETURN_IF_ERROR(ParseCellXfNode(xf, &rec, section, index));
    out.push_back(rec);
    ++index;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> ReadCellStyleXfs(const pugi::xml_node& root, StylesTable& table) {
  pugi::xml_node xfs = root.child("cellStyleXfs");
  if (!xfs) {
    return Expected<void, Error>::Ok();
  }
  return ReadXfNodes(xfs, "cellStyleXfs", table.cell_style_xfs);
}

Expected<void, Error> ReadCellXfs(const pugi::xml_node& root, StylesTable& table) {
  pugi::xml_node xfs = root.child("cellXfs");
  if (!xfs) {
    table.cell_xfs.emplace_back();
    return Expected<void, Error>::Ok();
  }
  RETURN_IF_ERROR(ReadXfNodes(xfs, "cellXfs", table.cell_xfs));
  if (table.cell_xfs.empty()) {
    CellXf def;
    def.vertical_align = 2;
    table.cell_xfs.push_back(def);
  }
  return Expected<void, Error>::Ok();
}

void ReadCellStyles(const pugi::xml_node& root, StylesTable& table) {
  pugi::xml_node styles = root.child("cellStyles");
  if (!styles) {
    return;
  }
  for (pugi::xml_node cs = styles.child("cellStyle"); cs; cs = cs.next_sibling("cellStyle")) {
    CellStyleRecord rec;
    rec.name = cs.attribute("name").value();
    rec.xf_id = attr_u32(cs, "xfId", 0U);
    if (pugi::xml_attribute builtin_attr = cs.attribute("builtinId"); builtin_attr) {
      rec.builtin_id = parse_xml_u32_attr(builtin_attr, CellStyleRecord::kBuiltinIdNone);
    }
    rec.i_level = attr_u32(cs, "iLevel", 0U);
    rec.hidden = cs.attribute("hidden").as_bool(false);
    rec.custom_builtin = cs.attribute("customBuiltin").as_bool(false);
    table.cell_styles.push_back(std::move(rec));
  }
}

/// Reads `<colors>`: the `<indexedColors>` palette becomes `indexed_colors`
/// and every other child is retained verbatim in `colors_xml`.
void ReadColors(const pugi::xml_node& colors, StylesTable& table) {
  std::string others;
  for (pugi::xml_node child : colors.children()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    if (std::string_view(child.name()) != "indexedColors") {
      append_raw_xml(others, child);
      continue;
    }
    for (pugi::xml_node rgb = child.child("rgbColor"); rgb; rgb = rgb.next_sibling("rgbColor")) {
      table.indexed_colors.push_back(parse_rgb_hex(rgb.attribute("rgb").value(), 0xFF000000U));
    }
  }
  if (!others.empty()) {
    table.colors_xml = "<colors>" + others + "</colors>";
  }
}

/// Reads `<tableStyles>`: the custom table / PivotTable styles and the
/// default style names.
void ReadTableStyles(const pugi::xml_node& node, StylesTable& table) {
  TableStylesSection& section = table.table_styles;
  section.present = true;
  section.default_table_style = attr_str(node, "defaultTableStyle");
  section.default_pivot_style = attr_str(node, "defaultPivotStyle");
  section.extra_attrs = CaptureExtraAttrs(node, {"count", "defaultTableStyle", "defaultPivotStyle"});
  for (pugi::xml_node style_node = node.child("tableStyle"); style_node;
       style_node = style_node.next_sibling("tableStyle")) {
    CustomTableStyle style;
    style.name = attr_str(style_node, "name");
    style.pivot = attr_bool(style_node, "pivot", true);
    style.table = attr_bool(style_node, "table", true);
    style.extra_attrs = CaptureExtraAttrs(style_node, {"name", "pivot", "table", "count"});
    for (pugi::xml_node element_node = style_node.child("tableStyleElement"); element_node;
         element_node = element_node.next_sibling("tableStyleElement")) {
      TableStyleElement element;
      element.type = attr_str(element_node, "type");
      element.size = attr_u32(element_node, "size", 1U);
      if (pugi::xml_attribute dxf = element_node.attribute("dxfId"); dxf) {
        element.dxf_id = parse_xml_u32_attr(dxf, 0U);
      }
      element.extra_attrs = CaptureExtraAttrs(element_node, {"type", "size", "dxfId"});
      style.elements.push_back(std::move(element));
    }
    // Excel discards a custom style named like a built-in one; tables and pivots keep the name.
    if (builtin_style_family(style.name) != BuiltinStyleFamily::kNone) {
      continue;
    }
    section.styles.push_back(std::move(style));
  }
}

std::string CaptureRootExtraAttrs(const pugi::xml_node& root) {
  std::string out;
  for (pugi::xml_attribute attr : root.attributes()) {
    const std::string_view name(attr.name());
    if (name == "xmlns" || (name.rfind("xmlns:", 0U) != 0U && name != "mc:Ignorable")) {
      continue;
    }
    // Verbatim-retained attributes go through the same escape rule as
    // modelled ones, so a captured value cannot be written in a weaker form
    // than the tag it is spliced into.
    append_xml_attr(out, name, attr.value());
  }
  return out;
}

Expected<void, Error> ReadDxfs(const pugi::xml_node& root, StylesTable& table) {
  pugi::xml_node dxfs = root.child("dxfs");
  for (pugi::xml_node dxf = dxfs.child("dxf"); dxf; dxf = dxf.next_sibling("dxf")) {
    ASSIGN_OR_RETURN(DifferentialFormat rec, read_dxf(dxf));
    table.dxfs.push_back(std::move(rec));
  }
  return {};
}

}  // namespace

Expected<DifferentialFormat, Error> read_dxf(const pugi::xml_node& dxf) {
  DifferentialFormat rec;
  if (pugi::xml_node font = dxf.child("font")) {
    rec.has_font = true;
    ASSIGN_OR_RETURN(rec.font, read_font(font));
  }
  if (pugi::xml_node fill = dxf.child("fill")) {
    rec.has_fill = true;
    ASSIGN_OR_RETURN(rec.fill, ParseFillNode(fill));
  }
  if (pugi::xml_node border = dxf.child("border")) {
    rec.has_border = true;
    rec.border = ParseBorderNode(border);
  }
  if (pugi::xml_node num_fmt = dxf.child("numFmt")) {
    rec.has_num_fmt = true;
    rec.num_fmt_id = static_cast<std::uint16_t>(parse_xml_u32_attr(num_fmt.attribute("numFmtId"), 0U));
    rec.num_fmt_code = num_fmt.attribute("formatCode").value();
  }
  // `<alignment>` / `<protection>` are not modelled structurally on a dxf;
  // retain their serialized XML so they round-trip semantically. Parsing
  // may normalize lexical formatting.
  if (pugi::xml_node alignment = dxf.child("alignment")) {
    rec.alignment_xml = raw_xml(alignment);
  }
  if (pugi::xml_node protection = dxf.child("protection")) {
    rec.protection_xml = raw_xml(protection);
  }
  return rec;
}

/// Rewrites every out-of-range index in `table` to the default record 0.
///
/// A third-party writer can emit `<xf fontId="7"/>` against a three-font
/// table; Excel opens such a file and falls back to the default record
/// rather than refusing it, and so do we. The alternative — rejecting
/// the load — would trade a cosmetic loss for an unreadable workbook,
/// which is the same trade `cell_parser.cpp` already declines for a
/// malformed `<c s="...">`. Normalising here (rather than clamping in
/// each getter) is what keeps the header's promise that a stored index
/// resolves, so `fm_styles_get_*` cannot fail on a workbook that loaded,
/// and the writer cannot re-emit a dangling reference.
void NormalizeStyleIndices(StylesTable& table) {
  const auto clamp = [](std::uint32_t& index, std::size_t size) {
    if (index >= size) {
      index = 0U;
    }
  };
  const auto clamp_xf_table = [&](std::vector<CellXf>& xfs, std::size_t style_xf_count) {
    for (CellXf& xf : xfs) {
      clamp(xf.font_index, table.fonts.size());
      clamp(xf.fill_index, table.fills.size());
      clamp(xf.border_index, table.borders.size());
      clamp(xf.xf_id, style_xf_count);
    }
  };
  // `<cellStyleXfs>` entries carry an `xfId` too, but it is meaningless
  // there (the table is its own root), so it is normalised against
  // itself rather than dropped.
  clamp_xf_table(table.cell_style_xfs, table.cell_style_xfs.size());
  clamp_xf_table(table.cell_xfs, table.cell_style_xfs.size());
  for (CellStyleRecord& style : table.cell_styles) {
    clamp(style.xf_id, table.cell_style_xfs.size());
  }
}

bool read_alignment_xml(std::string_view xml, CellXf* out) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    return false;
  }
  const pugi::xml_node align = doc.child("alignment");
  if (!align) {
    return false;
  }
  out->has_alignment = true;
  bool lossless = true;
  for (const pugi::xml_attribute attr : align.attributes()) {
    const std::string_view name(attr.name());
    bool held = false;
    for (const char* const known : kAlignmentAttributeNames) {
      held = held || name == known;
    }
    if (!held || !ReadAlignmentAttribute(attr, out, "dxfs", 0U)) {
      lossless = false;
    }
  }
  return lossless && !align.first_child();
}

bool read_protection_xml(std::string_view xml, CellXf* out) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    return false;
  }
  const pugi::xml_node protection = doc.child("protection");
  if (!protection) {
    return false;
  }
  out->has_protection = true;
  bool lossless = true;
  for (const pugi::xml_attribute attr : protection.attributes()) {
    const std::string_view name(attr.name());
    bool held = false;
    for (const char* const known : kProtectionAttributeNames) {
      held = held || name == known;
    }
    if (!held || !ReadProtectionAttribute(attr, out, "dxfs", 0U)) {
      lossless = false;
    }
  }
  return lossless && !protection.first_child();
}

Expected<StylesTable, Error> read_styles(const std::vector<std::uint8_t>& styles_bytes) {
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_xml_part(doc, styles_bytes, "styles_reader", "styles.xml", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("styleSheet");
  if (!root) {
    return make_error(FormulonErrorCode::kIoContentTypeInvalid, "styles.xml: missing <styleSheet> root",
                      "context=styles_reader part=xl/styles.xml");
  }

  StylesTable table;
  ReadNumFmts(root, table);
  RETURN_IF_ERROR(ReadFonts(root, table.fonts));
  RETURN_IF_ERROR(ReadFills(root, table.fills));
  ReadRecordList(root, "borders", "border", table.borders, ParseBorderNode);
  RETURN_IF_ERROR(ReadCellStyleXfs(root, table));
  RETURN_IF_ERROR(ReadCellXfs(root, table));
  ReadCellStyles(root, table);
  RETURN_IF_ERROR(ReadDxfs(root, table));
  NormalizeStyleIndices(table);
  table.root_extra_attrs = CaptureRootExtraAttrs(root);
  if (pugi::xml_node colors = root.child("colors")) {
    ReadColors(colors, table);
  }
  if (pugi::xml_node table_styles = root.child("tableStyles")) {
    ReadTableStyles(table_styles, table);
  }
  if (pugi::xml_node ext_lst = root.child("extLst")) {
    table.ext_lst_xml = raw_xml(ext_lst);
  }
  capture_unknown_children(root,
                           {"numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs",
                            "colors", "tableStyles", "extLst"},
                           table.unknown_top_level_xml);
  return table;
}

}  // namespace io
}  // namespace formulon
