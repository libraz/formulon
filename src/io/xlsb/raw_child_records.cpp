#include "io/xlsb/raw_child_records.h"

#include <cstddef>

#include "pugixml.hpp"

namespace formulon::io::xlsb {

std::size_t encode_raw_children(const WorksheetRawExtensions& children, const char* name,
                                FunctionRef<bool(const pugi::xml_node&)> encode) {
  std::size_t dropped = 0U;
  for (const WorksheetRawChild& child : children) {
    if (!is_raw_child(child, name)) {
      continue;
    }
    pugi::xml_document doc;
    if (!doc.load_buffer(child.xml.data(), child.xml.size())) {
      ++dropped;
      continue;
    }
    for (const pugi::xml_node item : doc.child(name).children()) {
      if (!encode(item)) {
        ++dropped;
      }
    }
  }
  return dropped;
}

}  // namespace formulon::io::xlsb
