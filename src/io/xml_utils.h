//
// Tiny shared helper for OOXML rich-text traversal. The `<si>`, `<is>`,
// and `<text>` elements that appear in `xl/sharedStrings.xml`,
// `<c><is>...</is></c>` inline strings, and `xl/comments*.xml` all share
// the same plain-text-extraction rules: walk every direct `<t>` child and
// every nested `<r><t>` rich-text run in document order, optionally
// skipping `<rPh>` phonetic-guide subtrees so the surface text never
// inherits kana annotations.
//
// Consolidates the previously triplicate walkers in `cell_parser.cpp`,
// `sst_reader.cpp`, and `comments_reader.cpp`.

#ifndef FORMULON_IO_XML_UTILS_H_
#define FORMULON_IO_XML_UTILS_H_

#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xml_escape.h"
#include "io/xsd_double.h"
#include "phonetic.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/number_text.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {

/// XML 1.0 declaration prepended to every OOXML part Formulon emits.
/// Centralised so `ooxml_writer.cpp`, `comments_writer.cpp`, and any
/// future part writer share a single byte-for-byte source of truth.
inline constexpr std::string_view kXmlDecl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

/// `kXmlDecl` ending in CRLF, as Excel writes the rich-value and metadata parts.
inline constexpr std::string_view kXmlDeclCrLf = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

/// Appends ` name="value"` to `out`, escaping `value` for XML attribute
/// context. `name` is assumed to be a writer-controlled token in the
/// `[A-Za-z][A-Za-z0-9_:-]*` range and is emitted verbatim. The leading
/// space is included so callers can chain attributes onto a tag prefix
/// without worrying about delimiters.
void append_xml_attr(std::string& out, std::string_view name, std::string_view value);

/// `append_xml_attr` through `AppendXmlAttrTextEscaped`, for the attributes
/// `attr_text` reads.
void append_xml_attr_text(std::string& out, std::string_view name, std::string_view value);

/// Appends the namespace declaration ` xmlns="uri"` (empty `prefix`) or
/// ` xmlns:prefix="uri"` to `out`. `uri` is a constant namespace URI and is
/// emitted verbatim.
void append_xml_ns_decl(std::string& out, std::string_view prefix, std::string_view uri);

/// True for the four XML whitespace characters (space, tab, CR, LF).
inline constexpr bool is_xml_space(char c) noexcept {
  return c == ' ' || c == '\t' || c == '\r' || c == '\n';
}

/// `text` without the XML whitespace at either end.
inline std::string_view trim_xml_space(std::string_view text) noexcept {
  while (!text.empty() && is_xml_space(text.front())) {
    text.remove_prefix(1);
  }
  while (!text.empty() && is_xml_space(text.back())) {
    text.remove_suffix(1);
  }
  return text;
}

/// The attribute Excel states on an element whose text starts or ends with XML whitespace, and only there: it drops
/// that whitespace on load without it. Empty for any other text.
inline std::string_view xml_space_attr(std::string_view text) noexcept {
  // A carriage return is spelled `_x000D_`, which needs no mark.
  const auto edge = [](char c) { return c != '\r' && is_xml_space(c); };
  const bool edged = !text.empty() && (edge(text.front()) || edge(text.back()));
  return edged ? std::string_view(" xml:space=\"preserve\"") : std::string_view();
}

/// Appends `<tag>` with `xml_space_attr`, `text` escaped as element content, and `</tag>`.
void append_xml_text_element(std::string& out, std::string_view tag, std::string_view text);

/// `append_xml_text_element` for the text of a formula.
void append_xml_formula_element(std::string& out, std::string_view tag, std::string_view text);

/// Namespace prefix of the qualified name `name` (before the first `:`,
/// colon excluded); empty when `name` is unprefixed.
inline std::string_view qname_prefix(std::string_view name) {
  const std::size_t colon = name.find(':');
  return colon == std::string_view::npos ? std::string_view{} : name.substr(0, colon);
}

/// As `qname_prefix`, with the trailing `:` included (ready to prepend to a
/// local name); empty when `name` is unprefixed.
inline std::string_view qname_prefix_colon(std::string_view name) {
  const std::size_t colon = name.find(':');
  return colon == std::string_view::npos ? std::string_view{} : name.substr(0, colon + 1U);
}

/// Local name of the qualified name `qname` (the part after any `prefix:`).
std::string_view local_name(const char* qname);

/// Local name of `node` (the part after any `prefix:`).
std::string_view local_name(const pugi::xml_node& node);

/// First element child of `parent` whose local name is `name`; when `name` is
/// empty, the first element child. A null node when there is none.
pugi::xml_node child_local(const pugi::xml_node& parent, std::string_view name);

/// Every element child of `parent` whose local name is `name`, in document order.
std::vector<pugi::xml_node> children_local(const pugi::xml_node& parent, std::string_view name);

/// The first element below `node`, in document order, whose local name is `name`; null when none.
pugi::xml_node find_descendant(const pugi::xml_node& node, std::string_view name);

/// Every text and CDATA child of `node` joined in document order.
std::string text_children(const pugi::xml_node& node);

/// Numeric variant of `append_xml_attr`: appends ` name="value"` with
/// `value` rendered via `std::to_string`. No escaping pass is required
/// because the rendered digits are always XML-safe.
void append_xml_attr_uint(std::string& out, std::string_view name, std::uint64_t value);

/// As `append_xml_attr_uint`, but emits nothing when `value == absent`.
inline void append_xml_attr_uint_if(std::string& out, std::string_view name, std::uint32_t value,
                                    std::uint32_t absent) {
  if (value != absent) {
    append_xml_attr_uint(out, name, value);
  }
}

/// As `append_xml_attr_uint`, but emits nothing for an empty optional.
inline void append_xml_attr_uint_if(std::string& out, std::string_view name, std::optional<std::uint32_t> value) {
  if (value.has_value()) {
    append_xml_attr_uint(out, name, *value);
  }
}

/// Appends `open`, ` count="count"` and `>`: the end of a counted list's start tag.
inline void append_xml_open_counted(std::string& out, std::string_view open, std::size_t count) {
  out.append(open);
  append_xml_attr_uint(out, "count", count);
  out.push_back('>');
}

/// Packs the four channels into the `0xAARRGGBB` word colour models carry.
inline constexpr std::uint32_t pack_argb(std::uint8_t a, std::uint8_t r, std::uint8_t g, std::uint8_t b) noexcept {
  return (static_cast<std::uint32_t>(a) << 24U) | (static_cast<std::uint32_t>(r) << 16U) |
         (static_cast<std::uint32_t>(g) << 8U) | static_cast<std::uint32_t>(b);
}

/// Signed counterpart of `append_xml_attr_uint`.
void append_xml_attr_int(std::string& out, std::string_view name, std::int64_t value);

/// Appends ` name="value"` with `value` spelled by `append_xml_number`; a non-finite `value` appends nothing and
/// returns false.
bool append_xml_attr_number(std::string& out, std::string_view name, double value);

/// Finds the namespace URI bound to `prefix` at `node` or its nearest
/// ancestor. An empty prefix looks up the default `xmlns` binding. Returns
/// an empty view when no non-empty binding is in scope. The view points into
/// the owning XML document.
std::string_view find_namespace_binding(const pugi::xml_node& node, std::string_view prefix);

/// The prefix (with its colon, empty for the default namespace) binding `uri` at `node`; unset when no
/// ancestor binds it.
std::optional<std::string> bound_prefix(pugi::xml_node node, std::string_view uri);

/// The prefix (with its colon) to spell an element of namespace `uri` at `node`: the bound one, else `house`
/// (given without its colon) declared on the document element, or the first `house` + N (N = 1, 2, ...) no
/// scope from `node` up to the document element binds yet.
std::string prefix_for(pugi::xml_node node, std::string_view uri, std::string_view house);

/// Respells every element and attribute name of `doc` under the prefix its
/// namespace has in `kCanonicalPrefixes` (`ooxml_defs.h`), with `default_uri`
/// unprefixed (empty: the part has no default namespace), so a reader matches
/// exact names whatever prefixes the producer chose. Declarations are
/// respelled with the names, wherever they sit. A prefix bound to an unlisted
/// URI keeps its spelling unless it collides with a canonical one, which is
/// escaped with a leading `_` (`_` alone for an unlisted default namespace).
/// Undeclared prefixes, and unprefixed names with no default declaration in
/// scope, are left as written. Only names under a declaration that differs
/// from its canonical spelling are touched, so a canonical part costs one
/// attribute scan per element.
///
/// Only this DOM changes; a part carried verbatim keeps its source bytes.
/// A subtree a reader serialises out of it (an `extLst` captured raw) comes
/// out in the canonical spelling, which is also how Excel re-saves it.
void canonicalize_namespace_prefixes(pugi::xml_document& doc, std::string_view default_uri);

/// True when the part text `xml` holds a namespace declaration, at any depth,
/// that `canonicalize_namespace_prefixes` would respell; a byte scan for
/// `xmlns`, so a part in Excel's own spelling is never walked. It errs only
/// towards true (text that merely looks like a declaration).
bool declares_respelled_namespace(std::string_view xml, std::string_view default_uri);

/// True when the attribute name `name` declares a namespace (`xmlns` or
/// `xmlns:p`) rather than naming an attribute; a respelled fragment keeps the
/// declaration on its root.
inline bool is_namespace_declaration(std::string_view name) {
  return name.substr(0, 5) == "xmlns" && (name.size() == 5U || name[5] == ':');
}

using formulon::append_xml_number;

/// Measured on Excel's SpreadsheetML unsigned reader (numFmtId, pageSetup scale, brk id).
/// Parses a non-negative decimal integer attribute body. Missing, empty,
/// malformed, signed, or out-of-range input returns `default_value` so a
/// stray optional OOXML attribute does not reject the whole part.
std::uint32_t parse_xml_u32_attr(const pugi::xml_attribute& attr, std::uint32_t default_value);

/// Parses a required non-negative decimal integer attribute body. Missing,
/// empty, malformed, signed, or out-of-range input returns `std::nullopt`.
/// Use this at structural boundaries where silently selecting a default index
/// would point at unrelated workbook data.
std::optional<std::uint32_t> parse_xml_u32_attr_strict(const pugi::xml_attribute& attr);

/// Parses a signed 32-bit decimal attribute body. Missing, empty,
/// malformed, or out-of-range input returns `default_value`.
std::int32_t parse_xml_i32_attr(const pugi::xml_attribute& attr, std::int32_t default_value);

/// Measured on Excel's SpreadsheetML xsd:int reader (cfRule stdDev) and DrawingML int/long (rot, off x, colOff).
/// Parses a NUL-terminated xsd:int / xsd:long as Excel reads one: an optional
/// sign and decimal digits, nothing else (no whitespace, hex or suffix).
/// `std::nullopt` on null, empty, malformed or out-of-range input.
std::optional<std::int64_t> parse_xml_i64(const char* raw);

/// `parse_xml_i64` narrowed to `int32_t`: `std::nullopt` outside it.
std::optional<std::int32_t> parse_xml_i32(const char* raw);

/// Measured on Excel's DrawingML unsignedInt reader (cNvPr id, xdr:col text).
/// A DrawingML unsigned integer (attribute or element text in a drawing part):
/// the signed form of `parse_xml_i64`, `+N` included, within `uint32_t`.
/// SpreadsheetML unsigned attributes take plain digits instead
/// (`parse_xml_u32_attr`).
std::optional<std::uint32_t> parse_dml_u32(const char* raw);

/// Measured on Excel's chart-part `val` reader (c:axId, c:order).
/// An integer in a chart part, as Excel reads one: leading spaces, then the
/// form of `parse_xml_i64`. A trailing space is malformed.
std::optional<std::int64_t> parse_chart_i64(const char* raw);

/// `parse_chart_i64` within `uint32_t`.
std::optional<std::uint32_t> parse_chart_u32(const char* raw);

/// `parse_chart_i64` within `int32_t`.
std::optional<std::int32_t> parse_chart_i32(const char* raw);

/// A required chart-part attribute through `parse_chart_u32`; 0 when absent or malformed.
inline std::uint32_t chart_attr_u32(const pugi::xml_attribute& attr) {
  return parse_chart_u32(attr.value()).value_or(0);
}

/// Serialises the "extra" namespace declarations on an OOXML root element
/// (`<workbook>` / `<worksheet>`): every attribute except the default
/// `xmlns` and `xmlns:r`, which every writer re-emits itself. The result
/// is a run of ` name="value"` pairs (each with a leading space), ready to
/// splice straight into the writer's root open-tag.
///
/// Re-emitting these keeps namespaced attributes carried inside
/// raw-captured child fragments — e.g. `xr2:uid` on `<bookViews>` /
/// `<workbookView>`, or `x14ac:*` inside a captured `<sheetPr>` — bound to
/// a declared prefix. Without them the re-emitted fragment is malformed
/// XML (undeclared prefix) and real Excel refuses to open the file.
/// Attribute values are escaped before output. This also covers custom
/// compatibility attributes whose values may contain XML-critical characters.
///
/// `capture_unknown_attrs` is the element-level half of the same rule; the
/// two drifted apart once, with this one preserving bindings while that one
/// stripped them, so keep them in step.
std::string capture_root_extra_ns_attrs(const pugi::xml_node& root);

// ---------------------------------------------------------------------------
// Node + attribute-name typed accessors.
//
// These complement the `pugi::xml_attribute` overloads above and remove the
// `node.attribute("foo").value()` / `as_uint(0)` boilerplate that is repeated
// in 100+ sites across the OOXML readers. All five overloads share the same
// shape:
//
//   T attr_<type>(const pugi::xml_node& n, const char* name, T def = ...);
//
// On a missing or empty attribute they return `def`. On a malformed attribute
// they return `def` as well — none of these is a structural validator. The
// caller still has the option to call `node.attribute(name)` directly when
// it must distinguish "absent" from "present but empty" (e.g. for OOXML
// flags whose presence alone is meaningful).
// ---------------------------------------------------------------------------

/// Returns the attribute value as a string_view, or `def` if absent or
/// empty. The returned view points into pugixml-owned memory and is
/// valid for the lifetime of the parent `xml_document`.
inline std::string_view attr_str(const pugi::xml_node& n, const char* name, std::string_view def = {}) {
  const pugi::xml_attribute a = n.attribute(name);
  if (!a) {
    return def;
  }
  const char* v = a.value();
  if (v == nullptr || *v == '\0') {
    return def;
  }
  return v;
}

/// Value of a string attribute Excel decodes OOXML `_xHHHH_` notation in,
/// decoded; "" when absent. The attributes it applies to, and the written
/// side, are listed at `AppendXmlAttrTextEscaped`.
std::string attr_text(const pugi::xml_node& n, const char* name);

/// First element child of `node` (text / comment / PI children are skipped);
/// a null node when there is none.
pugi::xml_node first_element_child(const pugi::xml_node& node);

/// True when `node` has at least one element child.
bool has_element_child(const pugi::xml_node& node);

/// Attribute `name` of `node`, appended when absent.
pugi::xml_attribute ensure_attribute(pugi::xml_node node, const char* name);

/// Sets attribute `name` of `node` to `value`, appending it when absent.
void set_attr(pugi::xml_node node, const char* name, std::string_view value);
void set_attr(pugi::xml_node node, const char* name, std::int64_t value);

/// Appends attribute `name` = `value` only when `node` does not carry it yet.
void ensure_attr(pugi::xml_node node, const char* name, const char* value);

/// Returns the attribute value as `uint32_t`, or `def` on missing /
/// empty / malformed / negative / out-of-range input. Behaviour
/// matches the legacy `parse_xml_u32_attr(node.attribute(name), def)`
/// shape so migration is mechanical.
std::uint32_t attr_u32(const pugi::xml_node& n, const char* name, std::uint32_t def = 0);

/// Returns the attribute value as `int32_t`, or `def` on missing /
/// empty / malformed / out-of-range input. Behaviour matches the
/// legacy `parse_xml_i32_attr(node.attribute(name), def)` shape.
std::int32_t attr_i32(const pugi::xml_node& n, const char* name, std::int32_t def = 0);

/// Returns the attribute value as `int64_t`, or `def` on missing / empty /
/// malformed / out-of-range input.
std::int64_t attr_i64(const pugi::xml_node& n, const char* name, std::int64_t def = 0);

/// Returns the attribute value as `double`, or `def` on missing / empty /
/// malformed input.
///
/// Delegates to `parse_xsd_double`, not to pugi's `as_double(def)`: pugi
/// falls back to `def` only when the attribute is absent and otherwise
/// hands the value to `strtod`, which reads `0x10` as 16, turns `INF` and
/// `NaN` into the values of those names, saturates `1e999` to infinity,
/// and quietly yields `0` for text that is not a number at all. Sharing
/// the sheet path's lexer keeps one spelling of a number from meaning two
/// things depending on which attribute it lands in.
inline double attr_f64(const pugi::xml_node& n, const char* name, double def = 0.0) {
  const pugi::xml_attribute a = n.attribute(name);
  if (!a) {
    return def;
  }
  double value = 0.0;
  return parse_xsd_double(a.value(), &value) ? value : def;
}

/// Captures every attribute of `node` whose name is NOT in `known` into
/// `out` as `(name, value)` pairs, in document order. Used to round-trip
/// OOXML attributes the model does not represent structurally so the
/// writer can re-emit them verbatim. Modelled attributes are listed in
/// `known` so they are not double-emitted.
///
/// A captured attribute may be namespace-qualified — Excel writes
/// `mc:Ignorable` and `xr:uid` on the parts this is used for. The binding
/// for each such prefix is captured alongside it, searching `node` and
/// then its ancestors, because the declaration usually sits on the part
/// root while the attribute may not. Without it the writer re-emits the
/// attribute with nothing binding its prefix, which is not merely lossy
/// but malformed XML.
///
/// The default `xmlns` and any `xmlns:*` written on the node are still
/// skipped: the writer emits the bindings it needs for the elements it
/// generates, and re-emitting those would duplicate them.
///
/// This is the element-level half of a rule `capture_root_extra_ns_attrs`
/// applies at the part root. Both exist for the same reason — a prefix
/// whose binding is left behind produces malformed XML, not merely a lossy
/// one — so a change to either belongs in both.
void capture_unknown_attrs(const pugi::xml_node& node, std::initializer_list<std::string_view> known,
                           std::vector<std::pair<std::string, std::string>>& out);

/// True when every attribute of `node` is one of the `count` names at `known`.
bool has_only_attrs(const pugi::xml_node& node, const std::string_view* known, std::size_t count);

/// The same check against a whitelist held in a static array.
template <std::size_t N>
bool has_only_attrs(const pugi::xml_node& node, const std::string_view (&known)[N]) {
  return has_only_attrs(node, known, N);
}

/// Appends ` name="value"` for each captured attribute, escaping the value
/// for XML attribute context. Inverse of `capture_unknown_attrs`.
void append_raw_attrs(std::string& out, const std::vector<std::pair<std::string, std::string>>& attrs);

/// Appends `node` — the element itself plus its whole subtree — to `out` as
/// unindented XML.
///
/// This is the element-level counterpart of `capture_unknown_attrs`: a part
/// the reader consumes drops out of the unknown-part passthrough sweep, so
/// anything in it the model does not represent is lost on the next save
/// unless it is retained verbatim. Retaining the exact bytes (rather than
/// re-serialising from a partial model) is what makes the round-trip
/// non-destructive for OOXML the reader does not understand.
void append_raw_xml(std::string& out, const pugi::xml_node& node);

/// `append_raw_xml` into a fresh string.
std::string raw_xml(const pugi::xml_node& node);

/// The text an edit keeps for `node`: its raw XML, empty for a null node, or `held`, the text before the edit, when an
/// XML allocation failed in this call and `node` may miss content. `check_xml_memory` reports that failure.
std::string kept_xml(const pugi::xml_node& node, std::string_view held);

/// Sets `xml` to the raw XML of `doc`'s root element, or clears it when that
/// root has no element child; `kept_xml` decides when `xml` stays as it is.
void store_root_xml(std::string& xml, const pugi::xml_document& doc);

/// Appends every *element* child of `parent` whose name is NOT in `known`,
/// in document order, to `out` as raw XML. Text, comment and PI children are
/// skipped — only element content carries schema payload.
///
/// The caller re-emits `out` at the schema position those children occupied.
/// OOXML content models are ordered sequences, so a retained blob is only
/// valid where it was found; a writer that has more than one such position
/// (children before and after a modelled element, say) needs one bucket per
/// position rather than one for the whole parent.
void capture_unknown_children(const pugi::xml_node& parent, std::initializer_list<std::string_view> known,
                              std::string& out);

/// As above, but appends one string per retained child instead of one blob.
/// Use this when the writer re-emits the children individually (interleaved
/// with generated content, or filtered further); use the `std::string`
/// overload when they are re-emitted as a contiguous run.
void capture_unknown_children(const pugi::xml_node& parent, std::initializer_list<std::string_view> known,
                              std::vector<std::string>& out);

/// The status of a failed `parse`: `kOutOfMemory` when pugixml got no memory, else `kIoXmlParse`.
FormulonErrorCode xml_parse_error_code(const pugi::xml_parse_result& parse) noexcept;

/// Records a failed XML allocation of this thread; pugixml's allocator calls it, which a test may replace.
void note_failed_xml_allocation() noexcept;
/// Starts a call of this thread whose XML allocations `check_xml_memory` judges; an earlier failure is not charged.
void begin_xml_call() noexcept;
/// `kOutOfMemory` when an XML allocation failed since the call began: pugixml leaves out a node it has no memory for
/// without an error, so a document read or built since may miss content.
Expected<void, Error> check_xml_memory();

/// The result of `call`, or the refusal of `check_xml_memory`.
template <typename Call>
auto with_xml_memory(const Call& call) -> decltype(call()) {
  begin_xml_call();
  auto result = call();
  RETURN_IF_ERROR(check_xml_memory());
  return result;
}

/// Parses a UTF-8 OOXML part body into `doc`. On failure returns an
/// error (`xml_parse_error_code`) whose context records `<reader_module>` and
/// `<part_name>` and includes pugixml's description. The standard
/// message body is `"<part_name>: pugixml parse failed"`.
///
/// Centralises the parse-error envelope reproduced verbatim by every
/// reader. Callers wishing to use a non-default parse mode or build a
/// bespoke error message must continue to call `load_buffer` directly.
///
/// This overload leaves `bytes` untouched, which costs a full private
/// copy of the part inside pugixml. Prefer `load_xml_buffer_inplace`
/// for large single-use parts.
Expected<void, Error> load_xml_buffer(pugi::xml_document& doc, const std::vector<std::uint8_t>& bytes,
                                      std::string_view reader_module, std::string_view part_name);

/// Destructive variant of `load_xml_buffer` that parses out of the
/// caller's buffer instead of the private copy pugixml would otherwise
/// allocate. Peak memory for the parse drops from two copies of the
/// part to one — the difference that decides whether a workbook with a
/// 40 MB `pivotCacheRecords` part loads at all on a memory-capped
/// surface.
///
/// The contract is stricter than the copying overload:
///
///   * `bytes` is rewritten in situ (entity expansion, in-place NUL
///     termination of names and values), so its contents are no longer
///     the part's source text once this returns — including on the
///     failure path, where the buffer is left partially rewritten.
///   * `doc` points into `bytes`. The buffer must outlive `doc` and
///     must not be resized, moved from, or parsed a second time.
///
/// Use the copying overload when either does not hold: when the same
/// buffer feeds more than one parse (`[Content_Types].xml`, which the
/// package validator walks three times), or when the original bytes are
/// still needed afterwards (a part that is also carried through
/// passthrough verbatim).
Expected<void, Error> load_xml_buffer_inplace(pugi::xml_document& doc, std::vector<std::uint8_t>& bytes,
                                              std::string_view reader_module, std::string_view part_name);

/// `load_xml_buffer` for a package part a reader walks: the DOM is then
/// respelled by `canonicalize_namespace_prefixes` with `default_uri` as the
/// part's default namespace, when `declares_respelled_namespace` finds a
/// declaration to respell.
Expected<void, Error> load_xml_part(pugi::xml_document& doc, const std::vector<std::uint8_t>& bytes,
                                    std::string_view reader_module, std::string_view part_name,
                                    std::string_view default_uri);

/// `load_xml_part` parsing in place, under `load_xml_buffer_inplace`'s contract.
Expected<void, Error> load_xml_part_inplace(pugi::xml_document& doc, std::vector<std::uint8_t>& bytes,
                                            std::string_view reader_module, std::string_view part_name,
                                            std::string_view default_uri);

/// Parses a SpreadsheetML `ST_UnsignedIntHex` ARGB colour into a packed
/// `0xAARRGGBB` value. Not the DrawingML grammar: see `parse_hex_color_rgb`.
///
/// Accepts two forms, matching the OOXML lexicon Excel emits across
/// `<color rgb="..."/>` attributes (used by both style records in
/// `xl/styles.xml` and conditional-formatting rules in
/// `xl/worksheets/sheet*.xml`):
///
///   - 8-hex `AARRGGBB` — fully specified ARGB.
///   - 6-hex `RRGGBB`   — alpha defaults to opaque `0xFF` (some Excel
///                        exports drop the alpha nibbles for fully
///                        opaque colours).
///
/// Returns `fallback` on any malformed input: empty string, wrong
/// length, or a non-hex character. The caller picks the fallback that
/// makes sense for its context (e.g. `0xFF000000` for opaque black, or
/// `0` for "no colour set").
std::uint32_t parse_argb_hex(std::string_view hex, std::uint32_t fallback) noexcept;

/// Parses a DrawingML `ST_HexColorRGB` (`a:srgbClr val`, `a:sysClr lastClr`)
/// as Excel 16.118 reads it, into an opaque `0xFFRRGGBB`: XML whitespace at
/// either end is dropped, an odd-length value gains one leading `0`, the bytes
/// then fill red, green, blue from the left with the missing ones `00`, and
/// either case is read; empty is black. More than six digits or a non-hex
/// digit is nullopt (Excel refuses the file).
std::optional<std::uint32_t> parse_hex_color_rgb(std::string_view text) noexcept;

/// Appends every `<t>` text descendant of `node` (whether a direct child or
/// inside a nested `<r>` rich-text run) to `out`, in document order.
/// `<rPh>` phonetic-guide subtrees are always skipped: kana annotations
/// belong to a separate surface (`PHONETIC()`) and would silently leak
/// into plain comment / SST text otherwise.
///
/// Returns the number of `<t>` elements consumed; callers that treat
/// "no text payload at all" as a structural error (sst_reader) inspect
/// this count rather than `out.empty()`, since a `<t></t>` legitimately
/// contributes zero bytes but is still a valid payload.
std::size_t append_rich_text(const pugi::xml_node& node, std::string& out);

/// Appends one run per `<rPh>` direct child of `node` (an `<si>` or `<is>`
/// string item), in document order. `sb`/`eb` delimit the surface-text span
/// each block's kana covers, in UTF-16 code units, and are kept: PHONETIC
/// replaces only the annotated spans, so the boundaries are observable.
void append_phonetic_runs(const pugi::xml_node& node, std::vector<PhoneticRun>& out);

/// Reads the `<phoneticPr>` child of a string item. An absent element
/// leaves the defaults, which is the state Excel would have inferred.
PhoneticProperties read_phonetic_properties(const pugi::xml_node& node);

/// Replaces `out` with the unescaped text of a formula element, minus a
/// single leading `=`. Whitespace at either end counts only under
/// xml:space="preserve"; Excel drops an unmarked leading space.
void ReadFormulaElementText(std::string& out, const pugi::xml_node& node);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XML_UTILS_H_
