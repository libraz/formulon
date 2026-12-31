#include "io/xlsb/raw_child_records.h"

#include <cstddef>
#include <optional>
#include <vector>

#include "io/sqref_text.h"
#include "io/xlsb/record.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/a1_ref.h"

namespace formulon::io::xlsb {
namespace {

/// The rectangle of a record without a range.
constexpr MergeRange kNoRange{a1::kMaxRows, a1::kMaxCols, a1::kMaxRows, a1::kMaxCols};

}  // namespace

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

std::optional<MergeRange> read_range_or_none(ByteSpan& cursor, bool has_range) {
  auto rect = read_rfx(cursor);
  if (!rect || !(has_range ? in_grid(rect.value()) : rect.value() == kNoRange)) {
    return std::nullopt;
  }
  return rect.value();
}

std::optional<MergeRange> parse_range_or_none(const pugi::xml_node& node, const char* attr) {
  if (!node.attribute(attr)) {
    return kNoRange;
  }
  std::vector<MergeRange> ranges;
  if (!parse_sqref_text(attr_str(node, attr), ranges) || ranges.size() != 1U) {
    return std::nullopt;
  }
  return ranges.front();
}

}  // namespace formulon::io::xlsb
