//
// Implementation of the shared OOXML XML helpers. See header for the
// contracts.

#include "io/xml_utils.h"

#include <cerrno>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/phonetic_pr.h"
#include "io/xml_escape.h"
#include "io/xsd_int.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "utils/strings.h"

namespace formulon {
namespace io {

namespace {

// Whether an XML allocation failed since the thread's current call began.
thread_local bool g_xml_allocation_failed = false;

void* AllocateXml(std::size_t size) {
  void* block = std::malloc(size);
  if (block == nullptr) {
    note_failed_xml_allocation();
  }
  return block;
}

// pugixml's allocator is process-wide, so it is set before any thread can parse.
[[maybe_unused]] const bool g_xml_allocator_set = [] {
  pugi::set_memory_management_functions(AllocateXml, [](void* block) { std::free(block); });
  return true;
}();

void AppendAttrOpen(std::string& out, std::string_view name) {
  out.push_back(' ');
  out.append(name.data(), name.size());
  out.append("=\"");
}

}  // namespace

void note_failed_xml_allocation() noexcept {
  g_xml_allocation_failed = true;
}

void begin_xml_call() noexcept {
  g_xml_allocation_failed = false;
}

Expected<void, Error> check_xml_memory() {
  if (!g_xml_allocation_failed) {
    return Expected<void, Error>::Ok();
  }
  return make_error(FormulonErrorCode::kOutOfMemory, "out of memory while reading or building XML", "part=xml");
}

void append_xml_attr(std::string& out, std::string_view name, std::string_view value) {
  AppendAttrOpen(out, name);
  AppendXmlAttrEscaped(out, value);
  out.push_back('"');
}

void append_xml_attr_text(std::string& out, std::string_view name, std::string_view value) {
  AppendAttrOpen(out, name);
  AppendXmlAttrTextEscaped(out, value);
  out.push_back('"');
}

std::string attr_text(const pugi::xml_node& n, const char* name) {
  std::string out;
  AppendOoxmlTextUnescaped(out, n.attribute(name).value());
  return out;
}

void append_xml_ns_decl(std::string& out, std::string_view prefix, std::string_view uri) {
  out.append(" xmlns");
  if (!prefix.empty()) {
    out.push_back(':');
    out.append(prefix);
  }
  out.append("=\"");
  out.append(uri);
  out.push_back('"');
}

std::string_view local_name(const char* qname) {
  const char* colon = std::strchr(qname, ':');
  return colon != nullptr ? colon + 1 : qname;
}

std::string_view local_name(const pugi::xml_node& node) {
  return local_name(node.name());
}

pugi::xml_node child_local(const pugi::xml_node& parent, std::string_view name) {
  for (pugi::xml_node child = parent.first_child(); child; child = child.next_sibling()) {
    if (child.type() == pugi::node_element && (name.empty() || local_name(child) == name)) {
      return child;
    }
  }
  return {};
}

pugi::xml_node find_descendant(const pugi::xml_node& node, std::string_view name) {
  return node.find_node(
      [name](const pugi::xml_node& child) { return child.type() == pugi::node_element && local_name(child) == name; });
}

std::vector<pugi::xml_node> children_local(const pugi::xml_node& parent, std::string_view name) {
  std::vector<pugi::xml_node> out;
  for (pugi::xml_node child = parent.first_child(); child; child = child.next_sibling()) {
    if (child.type() == pugi::node_element && local_name(child) == name) {
      out.push_back(child);
    }
  }
  return out;
}

std::string text_children(const pugi::xml_node& node) {
  std::string text;
  for (const pugi::xml_node child : node.children()) {
    if (child.type() == pugi::node_pcdata || child.type() == pugi::node_cdata) {
      text += child.value();
    }
  }
  return text;
}

void append_xml_text_element(std::string& out, std::string_view tag, std::string_view text) {
  out.append("<").append(tag).append(xml_space_attr(text)).append(">");
  AppendXmlEscaped(out, text);
  out.append("</").append(tag).append(">");
}

void append_xml_formula_element(std::string& out, std::string_view tag, std::string_view text) {
  out.append("<").append(tag).append(xml_space_attr(text)).append(">");
  AppendXmlFormulaEscaped(out, text);
  out.append("</").append(tag).append(">");
}

void ReadFormulaElementText(std::string& out, const pugi::xml_node& node) {
  const std::string_view text = node.text().get();
  const bool preserved = std::string_view(node.attribute("xml:space").value()) == "preserve";
  out.clear();
  AppendOoxmlTextUnescaped(out, preserved ? text : trim_xml_space(text));
  if (!out.empty() && out.front() == '=') {
    out.erase(0, 1);
  }
}

void append_xml_attr_uint(std::string& out, std::string_view name, std::uint64_t value) {
  AppendAttrOpen(out, name);
  out.append(std::to_string(value));
  out.push_back('"');
}

void append_xml_attr_int(std::string& out, std::string_view name, std::int64_t value) {
  AppendAttrOpen(out, name);
  out.append(std::to_string(value));
  out.push_back('"');
}

bool append_xml_attr_number(std::string& out, std::string_view name, double value) {
  if (!std::isfinite(value)) {
    return false;
  }
  AppendAttrOpen(out, name);
  append_xml_number(out, value);
  out.push_back('"');
  return true;
}

pugi::xml_node first_element_child(const pugi::xml_node& node) {
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    if (child.type() == pugi::node_element) {
      return child;
    }
  }
  return {};
}

bool has_element_child(const pugi::xml_node& node) {
  return static_cast<bool>(first_element_child(node));
}

pugi::xml_attribute ensure_attribute(pugi::xml_node node, const char* name) {
  const pugi::xml_attribute attr = node.attribute(name);
  return attr ? attr : node.append_attribute(name);
}

void set_attr(pugi::xml_node node, const char* name, std::string_view value) {
  ensure_attribute(node, name).set_value(value.data(), value.size());
}

void set_attr(pugi::xml_node node, const char* name, std::int64_t value) {
  ensure_attribute(node, name).set_value(static_cast<long long>(value));
}

void ensure_attr(pugi::xml_node node, const char* name, const char* value) {
  if (!node.attribute(name)) {
    node.append_attribute(name).set_value(value);
  }
}

std::uint32_t parse_xml_u32_attr(const pugi::xml_attribute& attr, std::uint32_t default_value) {
  return parse_xml_u32_attr_strict(attr).value_or(default_value);
}

std::optional<std::uint32_t> parse_xml_u32_attr_strict(const pugi::xml_attribute& attr) {
  std::uint32_t value = 0U;
  if (!parse_xsd_nonneg_int(attr.value(), &value)) {
    return std::nullopt;
  }
  return value;
}

std::int32_t parse_xml_i32_attr(const pugi::xml_attribute& attr, std::int32_t default_value) {
  return attr ? parse_xml_i32(attr.value()).value_or(default_value) : default_value;
}

std::optional<std::int64_t> parse_xml_i64(const char* raw) {
  // strtoll alone would also skip leading whitespace, which Excel refuses.
  if (raw == nullptr || (*raw != '+' && *raw != '-' && !strings::is_ascii_digit(*raw))) {
    return std::nullopt;
  }
  errno = 0;
  char* end = nullptr;
  const long long parsed = std::strtoll(raw, &end, 10);
  if (end == raw || *end != '\0' || errno != 0) {
    return std::nullopt;
  }
  return static_cast<std::int64_t>(parsed);
}

namespace {

std::optional<std::uint32_t> narrow_to_u32(std::optional<std::int64_t> parsed) {
  if (!parsed || *parsed < 0 || *parsed > std::int64_t{std::numeric_limits<std::uint32_t>::max()}) {
    return std::nullopt;
  }
  return static_cast<std::uint32_t>(*parsed);
}

}  // namespace

std::optional<std::uint32_t> parse_dml_u32(const char* raw) {
  return narrow_to_u32(parse_xml_i64(raw));
}

std::optional<std::int64_t> parse_chart_i64(const char* raw) {
  while (raw != nullptr && *raw == ' ') {
    ++raw;
  }
  return parse_xml_i64(raw);
}

std::optional<std::uint32_t> parse_chart_u32(const char* raw) {
  return narrow_to_u32(parse_chart_i64(raw));
}

namespace {

std::optional<std::int32_t> narrow_to_i32(std::optional<std::int64_t> parsed) {
  if (!parsed || *parsed > std::numeric_limits<std::int32_t>::max() ||
      *parsed < std::numeric_limits<std::int32_t>::min()) {
    return std::nullopt;
  }
  return static_cast<std::int32_t>(*parsed);
}

}  // namespace

std::optional<std::int32_t> parse_xml_i32(const char* raw) {
  return narrow_to_i32(parse_xml_i64(raw));
}

std::optional<std::int32_t> parse_chart_i32(const char* raw) {
  return narrow_to_i32(parse_chart_i64(raw));
}

std::uint32_t attr_u32(const pugi::xml_node& n, const char* name, std::uint32_t def) {
  return parse_xml_u32_attr(n.attribute(name), def);
}

std::int32_t attr_i32(const pugi::xml_node& n, const char* name, std::int32_t def) {
  return parse_xml_i32_attr(n.attribute(name), def);
}

std::int64_t attr_i64(const pugi::xml_node& n, const char* name, std::int64_t def) {
  const pugi::xml_attribute a = n.attribute(name);
  return a ? parse_xml_i64(a.value()).value_or(def) : def;
}

namespace {

// `parse_ws_pcdata_single` retains whitespace-only text inside leaf
// elements (those with no element children). This is required so a
// whitespace-only string body — e.g. `<t> </t>` in a shared-string,
// inline-string, or comment part — reads back as the literal
// whitespace rather than being silently dropped to "". Because it only
// affects childless elements, it is safe for every reader that shares
// this loader: structural parts read their data from attributes and
// child elements, never from whitespace-only PCDATA in a leaf.
constexpr unsigned int kPartParseFlags = pugi::parse_default | pugi::parse_ws_pcdata_single;

/// Builds the error envelope both part loaders share, so the
/// copying and in-place paths stay indistinguishable to callers that
/// match on the message or context.
Expected<void, Error> PartParseResult(const pugi::xml_parse_result& parse, std::string_view reader_module,
                                      std::string_view part_name) {
  if (parse) {
    return Expected<void, Error>::Ok();
  }
  std::string ctx("context=");
  ctx.append(reader_module);
  ctx.append(" part=");
  ctx.append(part_name);
  ctx.append(" desc=");
  ctx.append(parse.description());
  std::string msg(part_name);
  msg.append(": pugixml parse failed");
  return make_error(xml_parse_error_code(parse), std::move(msg), std::move(ctx));
}

}  // namespace

FormulonErrorCode xml_parse_error_code(const pugi::xml_parse_result& parse) noexcept {
  return parse.status == pugi::status_out_of_memory ? FormulonErrorCode::kOutOfMemory : FormulonErrorCode::kIoXmlParse;
}

Expected<void, Error> load_xml_buffer(pugi::xml_document& doc, const std::vector<std::uint8_t>& bytes,
                                      std::string_view reader_module, std::string_view part_name) {
  const pugi::xml_parse_result parse =
      doc.load_buffer(bytes.data(), bytes.size(), kPartParseFlags, pugi::encoding_utf8);
  return PartParseResult(parse, reader_module, part_name);
}

Expected<void, Error> load_xml_buffer_inplace(pugi::xml_document& doc, std::vector<std::uint8_t>& bytes,
                                              std::string_view reader_module, std::string_view part_name) {
  // `load_buffer_inplace` (as opposed to `..._own`) leaves ownership of
  // the storage with the caller: pugixml tokenises within `bytes` and
  // never frees it. Pinning the encoding to UTF-8 matches the copying
  // overload and keeps pugixml out of the transcoding path, which is
  // what would silently reintroduce a full-size private copy.
  const pugi::xml_parse_result parse =
      doc.load_buffer_inplace(bytes.data(), bytes.size(), kPartParseFlags, pugi::encoding_utf8);
  return PartParseResult(parse, reader_module, part_name);
}

Expected<void, Error> load_xml_part(pugi::xml_document& doc, const std::vector<std::uint8_t>& bytes,
                                    std::string_view reader_module, std::string_view part_name,
                                    std::string_view default_uri) {
  const bool respell =
      declares_respelled_namespace({reinterpret_cast<const char*>(bytes.data()), bytes.size()}, default_uri);
  RETURN_IF_ERROR(load_xml_buffer(doc, bytes, reader_module, part_name));
  if (respell) {
    canonicalize_namespace_prefixes(doc, default_uri);
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> load_xml_part_inplace(pugi::xml_document& doc, std::vector<std::uint8_t>& bytes,
                                            std::string_view reader_module, std::string_view part_name,
                                            std::string_view default_uri) {
  // Scanned before the parse rewrites the buffer.
  const bool respell =
      declares_respelled_namespace({reinterpret_cast<const char*>(bytes.data()), bytes.size()}, default_uri);
  RETURN_IF_ERROR(load_xml_buffer_inplace(doc, bytes, reader_module, part_name));
  if (respell) {
    canonicalize_namespace_prefixes(doc, default_uri);
  }
  return Expected<void, Error>::Ok();
}

std::uint32_t parse_argb_hex(std::string_view hex, std::uint32_t fallback) noexcept {
  if (hex.size() != 6 && hex.size() != 8) {
    return fallback;
  }
  std::uint32_t out = 0;
  for (char c : hex) {
    const int digit = strings::hex_digit_value(c);
    if (digit < 0) {
      return fallback;
    }
    out = (out << 4U) | static_cast<std::uint32_t>(digit);
  }
  if (hex.size() == 6) {
    out |= 0xFF000000U;
  }
  return out;
}

std::optional<std::uint32_t> parse_hex_color_rgb(std::string_view text) noexcept {
  constexpr std::size_t kRgbDigits = 6U;
  const std::string_view hex = trim_xml_space(text);
  if (hex.size() > kRgbDigits) {
    return std::nullopt;
  }
  std::uint32_t rgb = 0;
  for (char c : hex) {
    const int digit = strings::hex_digit_value(c);
    if (digit < 0) {
      return std::nullopt;
    }
    rgb = (rgb << 4U) | static_cast<std::uint32_t>(digit);
  }
  // An odd count stands for one more digit, a leading 0; the bytes are then filled from the left.
  const std::size_t digits = hex.size() + hex.size() % 2U;
  rgb <<= 4U * (kRgbDigits - digits);
  return rgb | 0xFF000000U;
}

std::size_t append_rich_text(const pugi::xml_node& node, std::string& out) {
  std::size_t count = 0;

  // Direct `<t>` children: the simple inlineStr / shared-string / comment
  // shape (`<is><t>...</t></is>`).
  for (pugi::xml_node t = node.child("t"); t; t = t.next_sibling("t")) {
    AppendOoxmlTextUnescaped(out, t.text().get());
    ++count;
  }

  // Rich-text runs `<r><rPr/><t>...</t></r>` in document order. Formatting
  // attributes on `<rPr>` are intentionally not preserved — this layer is
  // plain-text only.
  for (pugi::xml_node r = node.child("r"); r; r = r.next_sibling("r")) {
    for (pugi::xml_node t = r.child("t"); t; t = t.next_sibling("t")) {
      AppendOoxmlTextUnescaped(out, t.text().get());
      ++count;
    }
  }

  // `<rPh>` phonetic-guide subtrees are deliberately not walked here.
  // Their `<t>` payload is the kana annotation surfaced by `PHONETIC()`
  // through a separate channel; concatenating it into the surface text
  // would silently leak kana into plain comment / SST output.

  return count;
}

void append_phonetic_runs(const pugi::xml_node& node, std::vector<PhoneticRun>& out) {
  for (pugi::xml_node rph = node.child("rPh"); rph; rph = rph.next_sibling("rPh")) {
    PhoneticRun run;
    run.sb = parse_xml_u32_attr(rph.attribute("sb"), 0U);
    run.eb = parse_xml_u32_attr(rph.attribute("eb"), 0U);
    for (pugi::xml_node t = rph.child("t"); t; t = t.next_sibling("t")) {
      AppendOoxmlTextUnescaped(run.text, t.text().get());
    }
    out.push_back(std::move(run));
  }
}

PhoneticProperties read_phonetic_properties(const pugi::xml_node& node) {
  PhoneticProperties props;
  if (pugi::xml_node pr = node.child("phoneticPr")) {
    props.font_id = parse_phonetic_font_id(parse_xml_u32_attr(pr.attribute("fontId"), 0U));
    props.type = parse_phonetic_type(pr.attribute("type").value());
    props.set_alignment(parse_phonetic_alignment(pr.attribute("alignment").value()));
    props.font_id_present = pr.attribute("fontId") ? 1U : 0U;
    props.type_present = pr.attribute("type") ? 1U : 0U;
    props.alignment_present = pr.attribute("alignment") ? 1U : 0U;
  }
  return props;
}

}  // namespace io
}  // namespace formulon
