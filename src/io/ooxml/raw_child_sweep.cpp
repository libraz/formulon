#include "io/ooxml/raw_child_sweep.h"

#include <cstdint>

#include "io/xml_utils.h"
#include "utils/index_sort.h"

namespace formulon {
namespace io {
namespace ooxml {

void CaptureUnmodelledChildren(const pugi::xml_node& root, std::size_t (*slot_of)(std::string_view),
                               std::size_t slot_count, bool (*is_modelled)(std::string_view),
                               WorksheetRawExtensions& out) {
  out.clear();
  std::size_t previous_slot = 0;
  for (pugi::xml_node child = root.first_child(); child; child = child.next_sibling()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    const std::string_view name = child.name();
    const std::size_t slot = slot_of(name);
    if (slot != slot_count) {
      previous_slot = slot;
    }
    if (is_modelled(name)) {
      continue;
    }
    out.push_back(
        WorksheetRawChild{static_cast<std::uint32_t>(slot == slot_count ? previous_slot : slot), raw_xml(child)});
  }
  sort_by_index(out, [](const WorksheetRawChild& lhs, const WorksheetRawChild& rhs) { return lhs.slot < rhs.slot; });
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
