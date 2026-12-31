#include "io/xlsb/web_publish_records.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "io/sqref_text.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/sheet_reader.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/a1_ref.h"
#include "utils/xsd_bool.h"

namespace formulon::io::xlsb {
namespace {

constexpr std::string_view kWebPublishItems = "webPublishItems";

/// The `sourceType` names by their BrtBeginWebPubItem code; code 0 is not one of them.
constexpr std::array<std::string_view, 5> kSourceTypes = {"", "sheet", "printArea", "autoFilter", "range"};

constexpr std::uint8_t kAutoRepublish = 0x02U;
constexpr std::uint8_t kNoTitle = 0x05U;
constexpr std::uint8_t kWithTitle = 0x0DU;
constexpr std::size_t kItemHead = 5U;

/// The rectangle an item without a range holds.
constexpr MergeRange kNoRange{a1::kMaxRows, a1::kMaxCols, a1::kMaxRows, a1::kMaxCols};

bool DecodeItem(ByteSpan payload, std::string& xml) {
  ByteSpan head;
  if (!take_span(payload, kItemHead, &head)) {
    return false;
  }
  const std::uint8_t source = head.data[0];
  const std::uint8_t flags = head.data[1];
  if (source == 0U || source >= kSourceTypes.size() || (flags & ~kAutoRepublish) != 0 || head.data[2] != 0U ||
      head.data[3] != 0U || head.data[4] != 0U) {
    return false;
  }
  auto id = read_u32(payload);
  if (!id) {
    return false;
  }
  auto rect = read_rfx(payload);
  if (!rect || (source == kWebPublishRange ? !in_grid(rect.value()) : !(rect.value() == kNoRange))) {
    return false;
  }
  auto strings = read_u8(payload);
  if (!strings || (strings.value() != kNoTitle && strings.value() != kWithTitle)) {
    return false;
  }
  auto div_id = read_xlwidestring(payload);
  if (!div_id) {
    return false;
  }
  auto file = read_xlwidestring(payload);
  if (!file) {
    return false;
  }
  xml.append("<webPublishItem");
  append_xml_attr_uint(xml, "id", id.value());
  append_xml_attr(xml, "divId", div_id.value());
  append_xml_attr(xml, "sourceType", kSourceTypes[source]);
  if (source == kWebPublishRange) {
    append_xml_attr(xml, "sourceRef", format_sqref_text({rect.value()}));
  }
  append_xml_attr(xml, "destinationFile", file.value());
  if (strings.value() == kWithTitle) {
    auto title = read_xlwidestring(payload);
    if (!title) {
      return false;
    }
    append_xml_attr(xml, "title", title.value());
  }
  if (flags != 0U) {
    append_xml_attr(xml, "autoRepublish", "1");
  }
  xml.append("/>");
  return payload.size == 0U;
}

/// The records of the items by source code.
using ItemsBySource = std::array<std::vector<std::uint8_t>, kSourceTypes.size()>;

/// Appends the records of one `<webPublishItem>` to those of its source; false when they have no place for it.
bool EncodeItem(const pugi::xml_node& item, ItemsBySource& by_source) {
  static constexpr std::string_view kItemAttrs[] = {
      "id", "divId", "sourceType", "sourceRef", "destinationFile", "title", "autoRepublish"};
  const std::string_view source = attr_str(item, "sourceType");
  std::size_t code = 1U;
  while (code < kSourceTypes.size() && kSourceTypes[code] != source) {
    ++code;
  }
  const std::optional<std::uint32_t> id = parse_xml_u32_attr_strict(item.attribute("id"));
  const bool by_range = code == kWebPublishRange;
  if (std::string_view(item.name()) != "webPublishItem" || !has_only_attrs(item, kItemAttrs) ||
      code == kSourceTypes.size() || !id || !item.attribute("divId") || !item.attribute("destinationFile") ||
      by_range != static_cast<bool>(item.attribute("sourceRef"))) {
    return false;
  }
  MergeRange rect = kNoRange;
  if (by_range) {
    std::vector<MergeRange> ranges;
    if (!parse_sqref_text(attr_str(item, "sourceRef"), ranges) || ranges.size() != 1U) {
      return false;
    }
    rect = ranges.front();
  }
  // An empty title is saved as none.
  const std::string_view title = attr_str(item, "title");
  std::vector<std::uint8_t> payload = {static_cast<std::uint8_t>(code),
                                       read_xsd_bool(item, "autoRepublish", false) ? kAutoRepublish : std::uint8_t{0},
                                       0U, 0U, 0U};
  emit_u32(payload, *id);
  emit_rfx(payload, rect);
  emit_u8(payload, title.empty() ? kNoTitle : kWithTitle);
  emit_xlwidestring(payload, attr_str(item, "divId"));
  emit_xlwidestring(payload, attr_str(item, "destinationFile"));
  if (!title.empty()) {
    emit_xlwidestring(payload, title);
  }
  std::vector<std::uint8_t>& out = by_source[code];
  emit_record(out, kBrtBeginWebPubItem, payload);
  emit_empty_record(out, kBrtEndWebPubItem);
  return true;
}

/// Appends the web-publish block of the retained `<webPublishItems>` children; returns the items it cannot write.
std::size_t EncodeWebPublishItems(const WorksheetRawExtensions& children, std::vector<std::uint8_t>& block) {
  ItemsBySource items;
  std::size_t written = 0U;
  std::size_t dropped = 0U;
  for (const WorksheetRawChild& child : children) {
    if (!is_raw_child(child, kWebPublishItems)) {
      continue;
    }
    pugi::xml_document doc;
    if (!doc.load_buffer(child.xml.data(), child.xml.size())) {
      ++dropped;
      continue;
    }
    for (const pugi::xml_node item : doc.child(kWebPublishItems.data()).children()) {
      const std::string_view source = attr_str(item, "sourceType");
      if (source == "chart" || source == "pivotTable") {
        continue;
      }
      if (EncodeItem(item, items)) {
        ++written;
      } else {
        ++dropped;
      }
    }
  }
  if (written != 0U) {
    emit_count_record(block, kBrtBeginWebPubItems, written);
    // Excel saves the items by the kind of their source, those of one kind in stated order.
    for (const std::vector<std::uint8_t>& of_source : items) {
      block.insert(block.end(), of_source.begin(), of_source.end());
    }
    emit_empty_record(block, kBrtEndWebPubItems);
  }
  return dropped;
}

bool PrecedesWebPublishItems(std::uint16_t type) {
  switch (type) {
    case kBrtBeginTableParts:
    case kBrtTablePart:
    case kBrtEndTableParts:
      return false;
    default:
      return is_after_hyperlinks(type);
  }
}

}  // namespace

std::optional<std::string> decode_web_publish_items(const std::vector<XlsbRecord>& records) {
  if (records.empty() || records.front().type != kBrtBeginWebPubItems || records.front().payload.size != 4U ||
      records.size() % 2U != 1U) {
    return std::nullopt;
  }
  const std::size_t count = records.size() / 2U;
  if (count == 0U || load_u32(records.front().payload.data) != count) {
    return std::nullopt;
  }
  std::string xml = "<webPublishItems";
  append_xml_attr_uint(xml, "count", count);
  xml.append(">");
  for (std::size_t i = 1U; i < records.size(); i += 2U) {
    if (records[i].type != kBrtBeginWebPubItem || records[i + 1U].type != kBrtEndWebPubItem ||
        records[i + 1U].payload.size != 0U || !DecodeItem(records[i].payload, xml)) {
      return std::nullopt;
    }
  }
  xml.append("</webPublishItems>");
  return xml;
}

std::size_t unwritten_web_publish_items(const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> scratch;
  return EncodeWebPublishItems(children, scratch);
}

void splice_web_publish_items(std::vector<std::uint8_t>& after_hyperlinks, const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> block;
  EncodeWebPublishItems(children, block);
  const std::vector<FramedRecord> recs = split_records(after_hyperlinks);
  if (block.empty() || (!after_hyperlinks.empty() && recs.empty())) {
    return;
  }
  std::size_t insert_at = 0U;
  for (const FramedRecord& rec : recs) {
    if (rec.type == kBrtBeginWebPubItems) {
      return;
    }
    if (PrecedesWebPublishItems(rec.type)) {
      insert_at = rec.end;
    }
  }
  after_hyperlinks.insert(after_hyperlinks.begin() + static_cast<std::ptrdiff_t>(insert_at), block.begin(),
                          block.end());
}

}  // namespace formulon::io::xlsb
