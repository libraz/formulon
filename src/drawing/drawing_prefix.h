// Namespace prefixes for the elements a drawing edit creates: the prefix the part already binds to the
// DrawingML (`a:`) or SpreadsheetDrawing (`xdr:`) namespace at the node being edited, so new elements
// spell their names the way the surrounding XML does.

#ifndef FORMULON_DRAWING_DRAWING_PREFIX_H_
#define FORMULON_DRAWING_DRAWING_PREFIX_H_

#include <optional>
#include <string>
#include <string_view>

#include "chart/chart_ns.h"
#include "pugixml.hpp"
#include "utils/strings.h"

namespace formulon {
namespace drawing {

/// The prefix (with its colon, empty for the default namespace) binding `uri` at `node`; unset when no
/// ancestor binds it.
inline std::optional<std::string> bound_prefix(pugi::xml_node node, std::string_view uri) {
  for (pugi::xml_node n = node; n; n = n.parent()) {
    for (pugi::xml_attribute attr = n.first_attribute(); attr; attr = attr.next_attribute()) {
      const std::string_view name = attr.name();
      if (attr.value() == uri && (name == "xmlns" || strings::starts_with(name, "xmlns:"))) {
        return name == "xmlns" ? std::string() : std::string(name.substr(6)) + ":";
      }
    }
  }
  return std::nullopt;
}

/// The `a:` prefix at `node`, declared on the drawing root when nothing binds it.
inline std::string a_prefix(pugi::xml_node node) {
  if (const auto bound = bound_prefix(node, chart_ns::kNsA)) {
    return *bound;
  }
  pugi::xml_node top = node.root().first_child();
  while (top && top.type() != pugi::node_element) {
    top = top.next_sibling();
  }
  top.append_attribute("xmlns:a").set_value(chart_ns::kNsA);
  return "a:";
}

/// The `xdr:` prefix at `node`; `xdr:` when nothing binds it.
inline std::string xdr_prefix(pugi::xml_node node) {
  return bound_prefix(node, chart_ns::kNsXdr).value_or("xdr:");
}

}  // namespace drawing
}  // namespace formulon

#endif  // FORMULON_DRAWING_DRAWING_PREFIX_H_
