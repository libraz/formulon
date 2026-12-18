//
// Read and write OOXML colour elements (rgb, theme and tint, indexed, auto) as ColorSpec.

#ifndef FORMULON_IO_COLOR_SPEC_XML_H_
#define FORMULON_IO_COLOR_SPEC_XML_H_

#include <cstdint>
#include <string>

#include "pugixml.hpp"
#include "styles.h"

namespace formulon {
namespace io {

/// Reads the colour attributes of a `<color>`-like element (`color`, `fgColor`,
/// `bgColor`, ...). Precedence is `rgb`, `theme`, `indexed`, `auto`; any of them
/// takes a quantised `tint`. Returns `kNone` when the node is absent or carries
/// none of them.
ColorSpec read_color_spec(const pugi::xml_node& node);

/// Appends the colour attributes (with a leading space) for `spec`. A `kNone`
/// spec emits `rgb="<fallback_argb>"`; every other kind is authoritative.
void append_color_spec_attrs(std::string& out, const ColorSpec& spec, std::uint32_t fallback_argb);

/// Replaces `node`'s attributes with those `append_color_spec_attrs` writes for
/// `spec`; a `kNone` spec writes `rgb="00000000"`, so callers drop the element instead.
void set_color_spec_attrs(pugi::xml_node node, const ColorSpec& spec);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_COLOR_SPEC_XML_H_
