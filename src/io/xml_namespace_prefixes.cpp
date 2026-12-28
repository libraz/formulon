//
// Finding, choosing and respelling XML namespace prefixes.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/ooxml_defs.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/strings.h"

namespace formulon {
namespace io {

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

}  // namespace io
}  // namespace formulon
