// Namespace prefixes for the elements a drawing edit creates: the prefix the part already binds to the
// DrawingML (`a:`) or SpreadsheetDrawing (`xdr:`) namespace at the node being edited, so new elements
// spell their names the way the surrounding XML does.

#ifndef FORMULON_DRAWING_DRAWING_PREFIX_H_
#define FORMULON_DRAWING_DRAWING_PREFIX_H_

#include <string>
#include <string_view>

#include "chart/chart_ns.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"

namespace formulon {
namespace drawing {

/// The `a:` prefix at `node`, declared on the drawing root when nothing binds it.
inline std::string a_prefix(pugi::xml_node node) {
  return io::prefix_for(node, chart_ns::kNsA, "a");
}

/// The `xdr:` prefix at `node`, declared on the drawing root when nothing binds it.
inline std::string xdr_prefix(pugi::xml_node node) {
  return io::prefix_for(node, chart_ns::kNsXdr, "xdr");
}

/// `xml`, a template written with the house prefix `house` (no colon), with that prefix's element names respelled
/// `prefix` (colon included, empty for the default namespace).
inline std::string respell_elements(std::string xml, std::string_view house, const std::string& prefix) {
  for (const std::string& from : {"<" + std::string(house) + ":", "</" + std::string(house) + ":"}) {
    const std::string to = from.substr(0, from.size() - house.size() - 1U) + prefix;
    for (std::size_t at = xml.find(from); at != std::string::npos; at = xml.find(from, at + to.size())) {
      xml.replace(at, from.size(), to);
    }
  }
  return xml;
}

}  // namespace drawing
}  // namespace formulon

#endif  // FORMULON_DRAWING_DRAWING_PREFIX_H_
