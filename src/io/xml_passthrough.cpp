//
// Carrying unmodelled attributes, children and subtrees through unchanged.

#include <algorithm>
#include <cstddef>
#include <cstring>
#include <initializer_list>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"

namespace formulon {
namespace io {

void capture_unknown_attrs(const pugi::xml_node& node, std::initializer_list<std::string_view> known,
                           std::vector<std::pair<std::string, std::string>>& out) {
  std::vector<std::pair<std::string, std::string>> captured;
  std::vector<std::pair<std::string, std::string>> bindings;

  for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
    const std::string_view name = attr.name();
    // The writer emits the declarations for the elements it generates;
    // re-emitting the source's copies would duplicate them.
    if (is_namespace_declaration(name)) {
      continue;
    }
    if (std::find(known.begin(), known.end(), name) != known.end()) {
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

std::string kept_xml(const pugi::xml_node& node, std::string_view held) {
  return check_xml_memory() ? raw_xml(node) : std::string(held);
}

void store_root_xml(std::string& xml, const pugi::xml_document& doc) {
  const pugi::xml_node root = doc.document_element();
  xml = kept_xml(has_element_child(root) ? root : pugi::xml_node(), xml);
}

bool has_only_attrs(const pugi::xml_node& node, const std::string_view* known, std::size_t count) {
  for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
    if (std::find(known, known + count, std::string_view(attr.name())) == known + count) {
      return false;
    }
  }
  return true;
}

namespace {

/// True when `node` is an element whose name is absent from `known`.
bool IsUnknownElementChild(const pugi::xml_node& node, std::initializer_list<std::string_view> known) {
  if (node.type() != pugi::node_element) {
    return false;
  }
  const std::string_view name = node.name();
  return std::find(known.begin(), known.end(), name) == known.end();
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
    append_xml_attr(out, name, value);
  }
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
