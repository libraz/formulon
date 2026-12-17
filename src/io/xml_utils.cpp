//
// Implementation of the shared OOXML XML helpers. See header for the
// contracts.

#include "io/xml_utils.h"

#include <algorithm>
#include <cerrno>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <limits>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/ooxml_defs.h"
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

void AppendAttrOpen(std::string& out, std::string_view name) {
  out.push_back(' ');
  out.append(name.data(), name.size());
  out.append("=\"");
}

std::uint32_t ParsePhoneticIndex(const pugi::xml_attribute& attribute) noexcept {
  std::uint32_t value = 0U;
  return parse_xsd_nonneg_int(attribute.value(), &value) ? value : 0U;
}

}  // namespace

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

std::vector<pugi::xml_node> children_local(const pugi::xml_node& parent, std::string_view name) {
  std::vector<pugi::xml_node> out;
  for (pugi::xml_node child = parent.first_child(); child; child = child.next_sibling()) {
    if (child.type() == pugi::node_element && local_name(child) == name) {
      out.push_back(child);
    }
  }
  return out;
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

void append_xml_attr_number(std::string& out, std::string_view name, double value) {
  AppendAttrOpen(out, name);
  append_xml_number(out, value);
  out.push_back('"');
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
  if (raw == nullptr || (*raw != '+' && *raw != '-' && (*raw < '0' || *raw > '9'))) {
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

bool parse_xml_bool(std::string_view value) {
  return value == "1" || value == "true";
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

bool attr_bool(const pugi::xml_node& n, const char* name, bool def) {
  const pugi::xml_attribute a = n.attribute(name);
  if (!a) {
    return def;
  }
  const char* v = a.value();
  if (v == nullptr || *v == '\0') {
    return def;
  }
  // Fast path for the canonical "1" / "0" Excel emits.
  if (v[0] == '1' && v[1] == '\0') {
    return true;
  }
  if (v[0] == '0' && v[1] == '\0') {
    return false;
  }
  // Case-insensitive 4-char "true". Anything else (including "false",
  // "yes", garbage) maps to false — matches the lenient legacy
  // `parse_xml_bool_attr` lexicon.
  if (v[0] != '\0' && v[1] != '\0' && v[2] != '\0' && v[3] != '\0' && v[4] == '\0') {
    if (strings::case_insensitive_eq(std::string_view(v, 4), "true")) {
      return true;
    }
  }
  return false;
}

bool parse_xml_bool_attr(const pugi::xml_attribute& attr) {
  if (!attr) {
    return false;
  }
  return parse_xml_bool(attr.value());
}

std::string_view find_namespace_binding(const pugi::xml_node& node, std::string_view prefix) {
  std::string declaration;
  if (prefix.empty()) {
    declaration = "xmlns";
  } else {
    declaration = "xmlns:";
    declaration.append(prefix);
  }
  for (pugi::xml_node scope = node; scope; scope = scope.parent()) {
    if (pugi::xml_attribute decl = scope.attribute(declaration.c_str()); decl) {
      return decl.value();
    }
  }
  return {};
}

std::optional<std::string> bound_prefix(pugi::xml_node node, std::string_view uri) {
  // A declaration nearer `node` shadows the same name further up.
  std::vector<std::string_view> shadowed;
  for (pugi::xml_node n = node; n; n = n.parent()) {
    const std::size_t outer = shadowed.size();
    for (pugi::xml_attribute attr = n.first_attribute(); attr; attr = attr.next_attribute()) {
      const std::string_view name = attr.name();
      if (name != "xmlns" && !strings::starts_with(name, "xmlns:")) {
        continue;
      }
      if (std::find(shadowed.begin(), shadowed.begin() + static_cast<std::ptrdiff_t>(outer), name) !=
          shadowed.begin() + static_cast<std::ptrdiff_t>(outer)) {
        continue;
      }
      if (attr.value() == uri) {
        return name == "xmlns" ? std::string() : std::string(name.substr(6)) + ":";
      }
      shadowed.push_back(name);
    }
  }
  return std::nullopt;
}

std::string prefix_for(pugi::xml_node node, std::string_view uri, std::string_view house) {
  if (const auto bound = bound_prefix(node, uri)) {
    return *bound;
  }
  pugi::xml_node top = node.root().first_child();
  while (top && top.type() != pugi::node_element) {
    top = top.next_sibling();
  }
  std::string prefix(house);
  for (std::size_t n = 1; top; ++n) {
    const std::string declaration = "xmlns:" + prefix;
    bool taken = false;
    for (pugi::xml_node scope = node; scope && !taken; scope = scope.parent()) {
      taken = static_cast<bool>(scope.attribute(declaration.c_str()));
    }
    if (!taken) {
      top.append_attribute(declaration.c_str()).set_value(std::string(uri).c_str());
      break;
    }
    prefix = std::string(house) + std::to_string(n);
  }
  return prefix + ":";
}

namespace {

/// One in-scope `xmlns` declaration and the prefix it is respelled to.
struct PrefixBinding {
  std::string prefix;  ///< As declared; empty for the default namespace.
  std::string target;  ///< The canonical spelling.
  std::uint32_t depth = 0;
};

/// The declared prefix of `name` when it is an `xmlns` declaration.
bool DeclaredPrefix(const char* name, std::string_view* prefix) {
  if (name[0] != 'x' || std::strncmp(name, "xmlns", 5U) != 0 || (name[5] != '\0' && name[5] != ':')) {
    return false;
  }
  *prefix = name[5] == '\0' ? std::string_view{} : std::string_view(name + 6);
  return true;
}

/// True when declaring `prefix` for `uri` already uses the canonical spelling.
bool DeclarationIsCanonical(std::string_view prefix, std::string_view uri, std::string_view default_uri) {
  std::string_view canonical;
  if (uri.empty()) {
    return true;  // `xmlns=""` undeclares; nothing to map.
  }
  if (find_canonical_prefix(uri, default_uri, &canonical)) {
    return canonical == prefix;
  }
  return prefix.empty() ? default_uri.empty() : !is_canonical_prefix(prefix);
}

std::string TargetPrefix(std::string_view prefix, std::string_view uri, std::string_view default_uri) {
  std::string_view canonical;
  if (DeclarationIsCanonical(prefix, uri, default_uri)) {
    return std::string(prefix);
  }
  if (find_canonical_prefix(uri, default_uri, &canonical)) {
    return std::string(canonical);
  }
  return "_" + std::string(prefix);  // an unlisted namespace on a canonical spelling
}

/// The innermost binding of `prefix`; null when it is undeclared.
const PrefixBinding* ResolvePrefix(const std::vector<PrefixBinding>& scope, std::string_view prefix) {
  for (auto it = scope.rbegin(); it != scope.rend(); ++it) {
    if (it->prefix == prefix) {
      return &*it;
    }
  }
  return nullptr;
}

/// Respells `qname` into `*out` when its prefix is bound to a different
/// canonical spelling; false when it stays as written.
bool CanonicalName(const std::vector<PrefixBinding>& scope, std::string_view qname, std::string* out) {
  const std::string_view prefix = qname_prefix(qname);
  const PrefixBinding* binding = ResolvePrefix(scope, prefix);
  if (binding == nullptr || binding->target == binding->prefix) {
    return false;
  }
  out->assign(binding->target);
  if (!binding->target.empty()) {
    out->push_back(':');
  }
  out->append(prefix.empty() ? qname : qname.substr(prefix.size() + 1U));
  return true;
}

/// True when `attr` of `node` is a Markup Compatibility attribute whose value lists prefixes (`Requires` on
/// `mc:Choice`, or an `mc:` processing attribute); names and declarations are already respelled.
bool ListsPrefixes(const pugi::xml_node& node, std::string_view attr_name) {
  const std::string_view prefix = qname_prefix(attr_name);
  const std::string_view local = prefix.empty() ? attr_name : attr_name.substr(prefix.size() + 1U);
  if (prefix.empty()) {
    const std::string_view element = node.name();
    const std::string_view element_prefix = qname_prefix(element);
    return local == "Requires" &&
           element.substr(element_prefix.empty() ? 0U : element_prefix.size() + 1U) == "Choice" &&
           find_namespace_binding(node, element_prefix) == kNsMarkupCompat;
  }
  return (local == "Ignorable" || local == "MustUnderstand" || local == "ProcessContent" ||
          local == "PreserveElements" || local == "PreserveAttributes") &&
         find_namespace_binding(node, prefix) == kNsMarkupCompat;
}

/// Respells the prefix of every whitespace-separated token of `value` (`p` or `p:name`) bound to a different
/// canonical spelling; false when nothing changes.
bool CanonicalPrefixList(const std::vector<PrefixBinding>& scope, std::string_view value, std::string* out) {
  out->clear();
  bool changed = false;
  std::size_t i = 0;
  while (i < value.size()) {
    if (is_xml_space(value[i])) {
      out->push_back(value[i++]);
      continue;
    }
    const std::size_t end = std::min(value.size(), value.find_first_of(" \t\r\n", i));
    const std::string_view token = value.substr(i, end - i);
    const std::size_t colon = token.find(':');
    const std::string_view prefix = token.substr(0, colon);
    const PrefixBinding* binding = prefix.empty() ? nullptr : ResolvePrefix(scope, prefix);
    if (binding != nullptr && binding->target != binding->prefix && !binding->target.empty()) {
      out->append(binding->target);
      out->append(colon == std::string_view::npos ? std::string_view() : token.substr(colon));
      changed = true;
    } else {
      out->append(token);
    }
    i = end;
  }
  return changed;
}

}  // namespace

bool declares_respelled_namespace(std::string_view xml, std::string_view default_uri) {
  constexpr std::string_view kXmlns = "xmlns";
  for (std::size_t at = xml.find(kXmlns); at != std::string_view::npos; at = xml.find(kXmlns, at + kXmlns.size())) {
    if (at == 0U || !is_xml_space(xml[at - 1U])) {
      continue;  // not an attribute name
    }
    std::size_t i = at + kXmlns.size();
    std::string_view prefix;
    if (i < xml.size() && xml[i] == ':') {
      const std::size_t begin = ++i;
      while (i < xml.size() && !is_xml_space(xml[i]) && xml[i] != '=' && xml[i] != '>' && xml[i] != '/') {
        ++i;
      }
      prefix = xml.substr(begin, i - begin);
    }
    while (i < xml.size() && is_xml_space(xml[i])) {
      ++i;
    }
    if (i >= xml.size() || xml[i] != '=') {
      continue;  // `xmlnsFoo` or text
    }
    ++i;
    while (i < xml.size() && is_xml_space(xml[i])) {
      ++i;
    }
    if (i >= xml.size() || (xml[i] != '"' && xml[i] != '\'')) {
      continue;
    }
    const std::size_t close = xml.find(xml[i], i + 1U);
    if (close == std::string_view::npos) {
      return true;  // let the parse report it
    }
    const std::string_view uri = xml.substr(i + 1U, close - i - 1U);
    // A reference may spell a listed URI; only the parsed value can tell.
    if (uri.find('&') != std::string_view::npos || !DeclarationIsCanonical(prefix, uri, default_uri)) {
      return true;
    }
  }
  return false;
}

void canonicalize_namespace_prefixes(pugi::xml_document& doc, std::string_view default_uri) {
  std::vector<PrefixBinding> scope;
  std::size_t respelled = 0;  // in-scope bindings whose target differs
  std::string name;
  std::uint32_t depth = 0;
  pugi::xml_node node = doc.first_child();
  while (node) {
    if (node.type() == pugi::node_element) {
      while (!scope.empty() && scope.back().depth >= depth) {
        respelled -= scope.back().target != scope.back().prefix ? 1U : 0U;
        scope.pop_back();
      }
      bool declares_respelled = false;
      for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
        std::string_view prefix;
        if (DeclaredPrefix(attr.name(), &prefix)) {
          PrefixBinding binding{std::string(prefix), TargetPrefix(prefix, attr.value(), default_uri), depth};
          if (binding.target != binding.prefix) {
            ++respelled;
            declares_respelled = true;
          }
          scope.push_back(std::move(binding));
        }
      }
      if (declares_respelled) {
        // Declarations first, in the order they were pushed; a second one
        // landing on the same spelling names the same namespace and goes.
        std::size_t index = scope.size();
        for (pugi::xml_attribute attr = node.last_attribute(); attr; attr = attr.previous_attribute()) {
          std::string_view prefix;
          if (DeclaredPrefix(attr.name(), &prefix)) {
            const PrefixBinding& binding = scope[--index];
            if (binding.target != binding.prefix) {
              name.assign(binding.target.empty() ? "xmlns" : "xmlns:");
              name.append(binding.target);
              attr.set_name(name.c_str());
            }
          }
        }
        for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
          std::string_view prefix;
          if (!DeclaredPrefix(attr.name(), &prefix)) {
            continue;
          }
          for (pugi::xml_attribute later = attr.next_attribute(); later;) {
            const pugi::xml_attribute after = later.next_attribute();
            if (std::strcmp(later.name(), attr.name()) == 0) {
              node.remove_attribute(later);
            }
            later = after;
          }
        }
      }
      if (respelled != 0U) {
        if (CanonicalName(scope, node.name(), &name)) {
          node.set_name(name.c_str());
        }
        for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
          std::string_view prefix;
          const std::string_view attr_name = attr.name();
          // An unprefixed attribute is in no namespace, whatever the default.
          if (!DeclaredPrefix(attr.name(), &prefix) && !qname_prefix(attr_name).empty() &&
              CanonicalName(scope, attr_name, &name)) {
            attr.set_name(name.c_str());
          }
        }
        // Markup Compatibility lists name prefixes in their values; they follow the declarations.
        for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
          if (ListsPrefixes(node, attr.name()) && CanonicalPrefixList(scope, attr.value(), &name)) {
            attr.set_value(name.c_str());
          }
        }
      }
      if (pugi::xml_node child = node.first_child()) {
        node = child;
        ++depth;
        continue;
      }
    }
    while (node && !node.next_sibling()) {
      node = node.parent();
      --depth;
    }
    if (node) {
      node = node.next_sibling();
    }
  }
}

void capture_unknown_attrs(const pugi::xml_node& node, std::initializer_list<std::string_view> known,
                           std::vector<std::pair<std::string, std::string>>& out) {
  std::vector<std::pair<std::string, std::string>> captured;
  std::vector<std::pair<std::string, std::string>> bindings;

  for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
    const std::string_view name = attr.name();
    // The writer emits the declarations for the elements it generates;
    // re-emitting the source's copies would duplicate them.
    if (name == "xmlns" || strings::starts_with(name, "xmlns:")) {
      continue;
    }
    bool is_known = false;
    for (const std::string_view k : known) {
      if (k == name) {
        is_known = true;
        break;
      }
    }
    if (is_known) {
      continue;
    }
    captured.emplace_back(std::string(name), std::string(attr.value()));

    // Carry the prefix's binding across with it. Emitting the attribute
    // without one leaves the prefix unbound, which no XML parser will
    // accept -- so the loss is not confined to the attribute itself.
    const std::size_t colon = name.find(':');
    if (colon == std::string_view::npos) {
      continue;
    }
    const std::string_view prefix = name.substr(0, colon);
    std::string declaration("xmlns:");
    declaration.append(prefix);
    const bool already_bound = std::any_of(bindings.begin(), bindings.end(),
                                           [&declaration](const auto& entry) { return entry.first == declaration; });
    if (already_bound) {
      continue;
    }
    const std::string_view uri = find_namespace_binding(node, prefix);
    if (!uri.empty()) {
      bindings.emplace_back(std::move(declaration), std::string(uri));
    }
  }

  // Declarations first, so the re-emitted element reads the way Excel
  // writes it and a prefix is bound before the eye reaches its user.
  for (auto& entry : bindings) {
    out.emplace_back(std::move(entry.first), std::move(entry.second));
  }
  for (auto& entry : captured) {
    out.emplace_back(std::move(entry.first), std::move(entry.second));
  }
}

namespace {

/// pugixml writer sink that appends straight into a caller-owned string.
struct StringXmlWriter : pugi::xml_writer {
  std::string* dst = nullptr;
  bool saw_cr = false;
  bool escape_pcdata_cr = false;

  void write(const void* data, std::size_t size) override {
    if (dst == nullptr || size == 0U) {
      return;
    }
    const char* bytes = static_cast<const char*>(data);
    const bool contains_cr = std::memchr(bytes, '\r', size) != nullptr;
    saw_cr = saw_cr || contains_cr;
    if (!escape_pcdata_cr || !contains_cr) {
      dst->append(bytes, size);
      return;
    }

    std::size_t start = 0;
    for (std::size_t i = 0; i < size; ++i) {
      if (bytes[i] == '\r') {
        dst->append(bytes + start, i - start);
        dst->append("&#13;");
        start = i + 1U;
      }
    }
    dst->append(bytes + start, size - start);
  }
};

bool HasCarriageReturn(const char* value) {
  return value != nullptr && std::string_view(value).find('\r') != std::string_view::npos;
}

/// Checks this node and its descendants without visiting a sibling of `root`.
bool HasPcdataCarriageReturn(const pugi::xml_node& root) {
  for (pugi::xml_node current = root; current;) {
    if ((current.type() == pugi::node_pcdata || current.type() == pugi::node_element) &&
        HasCarriageReturn(current.value())) {
      return true;
    }
    if (pugi::xml_node child = current.first_child(); child) {
      current = child;
      continue;
    }
    while (current && current != root && !current.next_sibling()) {
      current = current.parent();
    }
    if (!current || current == root) {
      break;
    }
    current = current.next_sibling();
  }
  return false;
}

void AppendPcdataWithCarriageReturnReferences(StringXmlWriter& sink, const pugi::xml_node& pcdata) {
  const bool previous_mode = sink.escape_pcdata_cr;
  sink.escape_pcdata_cr = true;
  pcdata.print(sink, /*indent=*/"", pugi::format_raw);
  sink.escape_pcdata_cr = previous_mode;
}

void AppendElementName(std::string& out, const pugi::xml_node& element) {
  const char* name = element.name();
  if (name == nullptr || *name == '\0') {
    out.append(":anonymous");
  } else {
    out.append(name);
  }
}

void AppendElementStart(StringXmlWriter& sink, const pugi::xml_node& element, bool empty) {
  std::string& out = *sink.dst;
  out.push_back('<');
  AppendElementName(out, element);
  for (pugi::xml_attribute attribute = element.first_attribute(); attribute; attribute = attribute.next_attribute()) {
    append_xml_attr(out, attribute.name(), attribute.value());
  }
  if (empty) {
    out.append("/>");
  } else {
    out.push_back('>');
  }
}

void AppendElementEnd(std::string& out, const pugi::xml_node& element) {
  out.append("</");
  AppendElementName(out, element);
  out.push_back('>');
}

bool IsEmptyElement(const pugi::xml_node& element) {
  if (element.value() != nullptr && *element.value() != '\0') {
    return false;
  }
  const pugi::xml_node first_child = element.first_child();
  if (!first_child) {
    return true;
  }
  return first_child.type() == pugi::node_pcdata && first_child.value() != nullptr && *first_child.value() == '\0' &&
         !first_child.next_sibling();
}

void AppendSlowRawXml(std::string& out, const pugi::xml_node& root) {
  StringXmlWriter sink;
  sink.dst = &out;
  pugi::xml_node current = root;
  while (current) {
    if (current.type() == pugi::node_element) {
      const bool empty = IsEmptyElement(current);
      AppendElementStart(sink, current, empty);
      if (!empty) {
        if (current.value() != nullptr && *current.value() != '\0') {
          // Embedded pcdata; attribute escaping keeps CR as `&#13;` in text content too.
          AppendXmlRawTextEscaped(out, current.value());
        }
        if (pugi::xml_node child = current.first_child(); child) {
          current = child;
          continue;
        }
        AppendElementEnd(out, current);
      }
    } else if (current.type() == pugi::node_document) {
      if (pugi::xml_node child = current.first_child(); child) {
        current = child;
        continue;
      }
    } else if (current.type() == pugi::node_pcdata) {
      AppendPcdataWithCarriageReturnReferences(sink, current);
    } else {
      current.print(sink, /*indent=*/"", pugi::format_raw);
    }

    if (current == root) {
      break;
    }
    while (current != root) {
      if (pugi::xml_node sibling = current.next_sibling(); sibling) {
        current = sibling;
        break;
      }
      current = current.parent();
      if (current.type() == pugi::node_element) {
        AppendElementEnd(out, current);
      }
    }
    if (current == root) {
      break;
    }
  }
}

}  // namespace

void append_raw_xml(std::string& out, const pugi::xml_node& node) {
  const std::size_t output_start = out.size();
  StringXmlWriter sink;
  sink.dst = &out;
  node.print(sink, /*indent=*/"", pugi::format_raw);
  if (sink.saw_cr && HasPcdataCarriageReturn(node)) {
    out.resize(output_start);
    AppendSlowRawXml(out, node);
  }
}

std::string raw_xml(const pugi::xml_node& node) {
  std::string out;
  append_raw_xml(out, node);
  return out;
}

void store_root_xml(std::string& xml, const pugi::xml_document& doc) {
  const pugi::xml_node root = doc.document_element();
  xml = has_element_child(root) ? raw_xml(root) : std::string();
}

namespace {

/// True when `node` is an element whose name is absent from `known`.
bool IsUnknownElementChild(const pugi::xml_node& node, std::initializer_list<std::string_view> known) {
  if (node.type() != pugi::node_element) {
    return false;
  }
  const std::string_view name = node.name();
  for (const std::string_view k : known) {
    if (k == name) {
      return false;
    }
  }
  return true;
}

}  // namespace

void capture_unknown_children(const pugi::xml_node& parent, std::initializer_list<std::string_view> known,
                              std::string& out) {
  for (pugi::xml_node child = parent.first_child(); child; child = child.next_sibling()) {
    if (IsUnknownElementChild(child, known)) {
      append_raw_xml(out, child);
    }
  }
}

void capture_unknown_children(const pugi::xml_node& parent, std::initializer_list<std::string_view> known,
                              std::vector<std::string>& out) {
  for (pugi::xml_node child = parent.first_child(); child; child = child.next_sibling()) {
    if (IsUnknownElementChild(child, known)) {
      out.push_back(raw_xml(child));
    }
  }
}

void append_raw_attrs(std::string& out, const std::vector<std::pair<std::string, std::string>>& attrs) {
  for (const auto& [name, value] : attrs) {
    out.push_back(' ');
    out.append(name);
    out.append("=\"");
    AppendXmlAttrEscaped(out, value);
    out.push_back('"');
  }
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

/// Builds the `kIoXmlParse` envelope both part loaders share, so the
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
  return make_error(FormulonErrorCode::kIoXmlParse, std::move(msg), std::move(ctx));
}

}  // namespace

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

std::uint32_t parse_rgb_hex(std::string_view hex, std::uint32_t fallback) noexcept {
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
    run.sb = ParsePhoneticIndex(rph.attribute("sb"));
    run.eb = ParsePhoneticIndex(rph.attribute("eb"));
    for (pugi::xml_node t = rph.child("t"); t; t = t.next_sibling("t")) {
      AppendOoxmlTextUnescaped(run.text, t.text().get());
    }
    out.push_back(std::move(run));
  }
}

PhoneticProperties read_phonetic_properties(const pugi::xml_node& node) {
  PhoneticProperties props;
  if (pugi::xml_node pr = node.child("phoneticPr")) {
    props.font_id = static_cast<std::uint16_t>(ParsePhoneticIndex(pr.attribute("fontId")));
    props.type = parse_phonetic_type(pr.attribute("type").value());
    props.alignment = parse_phonetic_alignment(pr.attribute("alignment").value());
  }
  return props;
}

std::string capture_root_extra_ns_attrs(const pugi::xml_node& root) {
  std::string out;
  for (pugi::xml_attribute attr = root.first_attribute(); attr; attr = attr.next_attribute()) {
    const std::string_view name = attr.name();
    if (name == "xmlns" || name == "xmlns:r") {
      continue;  // the writer always emits these two itself.
    }
    append_xml_attr(out, name, attr.value());
  }
  return out;
}

}  // namespace io
}  // namespace formulon
