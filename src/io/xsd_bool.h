// The one boolean lexicon of the XML parts, both directions.
//
// SpreadsheetML `xsd:boolean` attributes (sheet, workbook, styles, tables,
// CF, DV and pivot parts): Excel reads exactly `1`, `true`, `0` and `false`,
// case-sensitive and without whitespace collapse. Any other spelling counts
// as the attribute being absent, so the attribute's schema default applies,
// and Excel never refuses a file for it. Every read therefore names its
// schema default.
//
// DrawingML `CT_Boolean` elements (`<c:delete val="..."/>`): the same four
// literals, a bare element is true. Excel refuses a file with any other
// `val`; the reader keeps it and reads the `val` default, true.
//
// Writers spell booleans `1` / `0` only.

#ifndef FORMULON_IO_XSD_BOOL_H_
#define FORMULON_IO_XSD_BOOL_H_

#include <optional>
#include <string>
#include <string_view>

#include "pugixml.hpp"

namespace formulon {
namespace io {

/// Exactly `1` / `true` / `0` / `false`; nullopt for any other spelling.
inline std::optional<bool> parse_xsd_bool(std::string_view text) {
  if (text == "1" || text == "true") {
    return true;
  }
  if (text == "0" || text == "false") {
    return false;
  }
  return std::nullopt;
}

/// `text` as an `xsd:boolean`, or `schema_default` when it is not one of the four literals.
inline bool parse_xsd_bool(std::string_view text, bool schema_default) {
  return parse_xsd_bool(text).value_or(schema_default);
}

/// Attribute `attr` as an `xsd:boolean`; `schema_default` when absent or malformed.
inline bool read_xsd_bool(const pugi::xml_attribute& attr, bool schema_default) {
  return attr ? parse_xsd_bool(attr.value(), schema_default) : schema_default;
}

/// Attribute `name` of `node` as an `xsd:boolean`; `schema_default` when absent or malformed.
inline bool read_xsd_bool(const pugi::xml_node& node, const char* name, bool schema_default) {
  return read_xsd_bool(node.attribute(name), schema_default);
}

/// A `CT_Boolean` element: nullopt when `element` is absent (its meaning is the caller's), true when bare or
/// malformed, else its `val`.
inline std::optional<bool> read_ct_boolean(const pugi::xml_node& element) {
  if (!element) {
    return std::nullopt;
  }
  return read_xsd_bool(element.attribute("val"), true);
}

/// The written spelling of `value`.
inline constexpr const char* xsd_bool_text(bool value) {
  return value ? "1" : "0";
}

/// Appends ` name="1"` or ` name="0"`; always explicit, so a caller omitting a default guards the call itself.
inline void emit_xsd_bool_attr(std::string& out, std::string_view name, bool value) {
  out.push_back(' ');
  out.append(name.data(), name.size());
  out.append(value ? "=\"1\"" : "=\"0\"");
}

/// Sets attribute `name` of `node` to `1` / `0`, adding it when absent.
inline void set_xsd_bool_attr(pugi::xml_node node, const char* name, bool value) {
  pugi::xml_attribute attr = node.attribute(name);
  if (!attr) {
    attr = node.append_attribute(name);
  }
  attr.set_value(xsd_bool_text(value));
}

/// Sets attribute `name` to `1` when `value`, and removes it otherwise (a default-false attribute Excel omits).
inline void set_xsd_bool_or_remove(pugi::xml_node node, const char* name, bool value) {
  if (value) {
    set_xsd_bool_attr(node, name, true);
  } else {
    node.remove_attribute(name);
  }
}

/// Exactly the four literals; nullopt for anything else. Superseded by the one-argument `parse_xsd_bool`.
inline std::optional<bool> parse_xsd_bool_strict(std::string_view text) {
  return parse_xsd_bool(text);
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XSD_BOOL_H_
