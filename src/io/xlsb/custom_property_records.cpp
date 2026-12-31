#include "io/xlsb/custom_property_records.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xlsb/cell_watch_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"

namespace formulon::io::xlsb {
namespace {

constexpr std::string_view kCustomProperties = "customProperties";

/// Appends a BrtBigName per property of the retained child; returns the properties it cannot write.
std::size_t EncodeCustomProperties(const WorksheetRawExtensions& children, std::vector<std::uint8_t>& block) {
  static constexpr std::string_view kAttrs[] = {"name", "r:id"};
  std::size_t dropped = 0U;
  for (const WorksheetRawChild& child : children) {
    if (!is_raw_child(child, kCustomProperties)) {
      continue;
    }
    pugi::xml_document doc;
    if (!doc.load_buffer(child.xml.data(), child.xml.size())) {
      ++dropped;
      continue;
    }
    for (const pugi::xml_node property : doc.child(kCustomProperties.data()).children()) {
      if (std::string_view(property.name()) != "customPr" || !has_only_attrs(property, kAttrs) ||
          !property.attribute("name") || !property.attribute("r:id")) {
        ++dropped;
        continue;
      }
      std::vector<std::uint8_t> payload;
      emit_xlwidestring(payload, attr_str(property, "name"));
      emit_xlwidestring(payload, attr_str(property, "r:id"));
      emit_record(block, kBrtBigName, payload);
    }
  }
  return dropped;
}

}  // namespace

std::optional<std::string> decode_custom_property(ByteSpan payload) {
  auto name = read_xlwidestring(payload);
  if (!name) {
    return std::nullopt;
  }
  auto id = read_xlwidestring(payload);
  if (!id || payload.size != 0U) {
    return std::nullopt;
  }
  std::string xml = "<customPr";
  append_xml_attr(xml, "name", name.value());
  append_xml_attr(xml, "r:id", id.value());
  xml.append("/>");
  return xml;
}

void write_custom_properties(WorksheetRawExtensions& children, const std::vector<std::string>& properties) {
  std::string xml = "<customProperties>";
  for (const std::string& property : properties) {
    xml.append(property);
  }
  xml.append("</customProperties>");
  replace_raw_child(children, kCustomProperties, std::move(xml));
}

void splice_custom_properties(std::vector<std::uint8_t>& after_hyperlinks, const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> block;
  EncodeCustomProperties(children, block);
  // The records ahead of a sheet's cell watches are the print records and these.
  insert_block(after_hyperlinks, block, precedes_cell_watches);
}

std::size_t unwritten_custom_properties(const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> scratch;
  return EncodeCustomProperties(children, scratch);
}

}  // namespace formulon::io::xlsb
