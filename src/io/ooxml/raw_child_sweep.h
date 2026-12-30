//
// Retention of unmodelled children of an OOXML root element.

#ifndef FORMULON_IO_OOXML_RAW_CHILD_SWEEP_H_
#define FORMULON_IO_OOXML_RAW_CHILD_SWEEP_H_

#include <cstddef>
#include <string_view>

#include "pugixml.hpp"
#include "sheet_passthrough.h"

namespace formulon {
namespace io {
namespace ooxml {

/// Captures every child of `root` that `is_modelled` rejects into `out`, tagged
/// with its schema slot (`slot_of`, `slot_count` for a name outside the
/// sequence).
///
/// The sweep is by exclusion, so an element no release has modelled yet
/// survives a round trip. A name outside the sequence takes the slot of the
/// child before it, keeping it between the same two siblings. The result is
/// stable-sorted by slot so the writer can emit it with a single forward
/// cursor, which also repairs a source whose children were not in schema order.
void CaptureUnmodelledChildren(const pugi::xml_node& root, std::size_t (*slot_of)(std::string_view),
                               std::size_t slot_count, bool (*is_modelled)(std::string_view),
                               WorksheetRawExtensions& out);

}  // namespace ooxml
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_RAW_CHILD_SWEEP_H_
