#include "io/xlsb/cell_watch_records.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/a1_ref.h"

namespace formulon::io::xlsb {
namespace {

constexpr std::string_view kCellWatches = "cellWatches";
constexpr std::size_t kCellWatchSize = 8U;

bool IsCellWatches(const WorksheetRawChild& child) {
  return child.xml.compare(0, kCellWatches.size() + 1U, "<cellWatches") == 0;
}

/// Appends a BrtCellWatch per watch of the retained `<cellWatches>` children; returns the watches it cannot write, an
/// unparsable child counting as one.
std::size_t EncodeCellWatches(const WorksheetRawExtensions& children, std::vector<std::uint8_t>& block) {
  std::size_t dropped = 0U;
  for (const WorksheetRawChild& child : children) {
    if (!IsCellWatches(child)) {
      continue;
    }
    pugi::xml_document doc;
    if (!doc.load_buffer(child.xml.data(), child.xml.size())) {
      ++dropped;
      continue;
    }
    for (const pugi::xml_node watch : doc.child(kCellWatches.data()).children("cellWatch")) {
      std::uint32_t row = 0;
      std::uint32_t col = 0;
      if (!a1::parse_a1_ref(attr_str(watch, "r"), &row, &col)) {
        ++dropped;
        continue;
      }
      std::vector<std::uint8_t> payload;
      emit_u32(payload, row);
      emit_u32(payload, col);
      emit_record(block, kBrtCellWatch, payload);
    }
  }
  return dropped;
}

}  // namespace

bool precedes_cell_watches(std::uint16_t type) {
  switch (type) {
    case kBrtPrintOptions:
    case kBrtMargins:
    case kBrtPageSetup:
    case kBrtBeginHeaderFooter:
    case kBrtEndHeaderFooter:
    case kBrtBeginRwBrk:
    case kBrtBrk:
    case kBrtEndRwBrk:
    case kBrtBeginColBrk:
    case kBrtEndColBrk:
    case kBrtBigName:
      return true;
    default:
      return false;
  }
}

std::optional<std::string> decode_cell_watch(ByteSpan payload) {
  if (payload.size != kCellWatchSize) {
    return std::nullopt;
  }
  const std::uint32_t row = load_u32(payload.data);
  const std::uint32_t col = load_u32(payload.data + 4);
  if (row >= a1::kMaxRows || col >= a1::kMaxCols) {
    return std::nullopt;
  }
  return a1::encode_a1(row, col);
}

void write_cell_watches(WorksheetRawExtensions& children, const std::vector<std::string>& refs) {
  for (std::size_t i = children.size(); i-- > 0;) {
    if (IsCellWatches(children[i])) {
      children.erase(children.begin() + static_cast<std::ptrdiff_t>(i));
    }
  }
  if (refs.empty()) {
    return;
  }
  std::string xml = "<cellWatches>";
  for (const std::string& ref : refs) {
    xml.append("<cellWatch");
    append_xml_attr(xml, "r", ref);
    xml.append("/>");
  }
  xml.append("</cellWatches>");
  insert_raw_child(
      children, WorksheetRawChild{static_cast<std::uint32_t>(worksheet_child::slot_of(kCellWatches)), std::move(xml)});
}

std::size_t unwritten_cell_watches(const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> scratch;
  return EncodeCellWatches(children, scratch);
}

void splice_cell_watches(std::vector<std::uint8_t>& after_hyperlinks, const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> block;
  EncodeCellWatches(children, block);
  insert_framed_block(after_hyperlinks, block, precedes_cell_watches, kBrtBeginCellWatches, kBrtEndCellWatches);
}

}  // namespace formulon::io::xlsb
