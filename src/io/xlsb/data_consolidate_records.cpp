#include "io/xlsb/data_consolidate_records.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/sqref_text.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/a1_ref.h"
#include "utils/xsd_bool.h"

namespace formulon::io::xlsb {
namespace {

constexpr std::string_view kDataConsolidate = "dataConsolidate";

/// The `function` names by their BrtBeginDCon code.
constexpr std::array<std::string_view, 11> kFunctions = {"average", "countNums", "count", "max", "min", "product",
                                                         "stdDev",  "stdDevp",   "sum",   "var", "varp"};
constexpr std::size_t kSum = 8U;

constexpr std::uint8_t kStartLabels = 0x01U;
constexpr std::uint8_t kTopLabels = 0x02U;
constexpr std::uint8_t kLink = 0x04U;

constexpr std::uint16_t kRangeRef = 0U;
constexpr std::uint16_t kNameRef = 1U;

/// The rectangle a reference by name holds.
constexpr MergeRange kNoRange{a1::kMaxRows, a1::kMaxCols, a1::kMaxRows, a1::kMaxCols};

bool DecodeRef(ByteSpan payload, std::string& xml) {
  auto kind = read_u16(payload);
  if (!kind) {
    return false;
  }
  auto rect = read_rfx(payload);
  if (!rect) {
    return false;
  }
  auto name = read_xlwidestring(payload);
  if (!name) {
    return false;
  }
  auto sheet = read_xlwidestring(payload);
  if (!sheet) {
    return false;
  }
  auto rel_id = read_xlwidestring(payload);
  if (!rel_id || payload.size != 0U) {
    return false;
  }
  const bool by_range = kind.value() == kRangeRef && in_grid(rect.value()) && name.value().empty();
  const bool by_name = kind.value() == kNameRef && rect.value() == kNoRange && !name.value().empty();
  if (!by_range && !by_name) {
    return false;
  }
  xml.append("<dataRef");
  if (by_range) {
    append_xml_attr(xml, "ref", format_sqref_text({rect.value()}));
  } else {
    append_xml_attr(xml, "name", name.value());
  }
  if (!sheet.value().empty()) {
    append_xml_attr(xml, "sheet", sheet.value());
  }
  if (!rel_id.value().empty()) {
    append_xml_attr(xml, "r:id", rel_id.value());
  }
  xml.append("/>");
  return true;
}

bool EncodeRef(const pugi::xml_node& node, std::vector<std::uint8_t>& out) {
  static constexpr std::string_view kRefAttrs[] = {"ref", "name", "sheet", "r:id"};
  const bool by_range = static_cast<bool>(node.attribute("ref"));
  const std::string_view name = attr_str(node, "name");
  if (std::string_view(node.name()) != "dataRef" || !has_only_attrs(node, kRefAttrs) ||
      by_range == static_cast<bool>(node.attribute("name")) || (!by_range && name.empty())) {
    return false;
  }
  MergeRange rect = kNoRange;
  if (by_range) {
    std::vector<MergeRange> ranges;
    if (!parse_sqref_text(attr_str(node, "ref"), ranges) || ranges.size() != 1U) {
      return false;
    }
    rect = ranges.front();
  }
  std::vector<std::uint8_t> payload;
  emit_u16(payload, by_range ? kRangeRef : kNameRef);
  emit_rfx(payload, rect);
  emit_xlwidestring(payload, name);
  emit_xlwidestring(payload, attr_str(node, "sheet"));
  emit_xlwidestring(payload, attr_str(node, "r:id"));
  emit_record(out, kBrtDRef, payload);
  return true;
}

bool EncodeRefs(const pugi::xml_node& refs, std::vector<std::uint8_t>& out) {
  static constexpr std::string_view kRefsAttrs[] = {"count"};
  if (std::string_view(refs.name()) != "dataRefs" || !has_only_attrs(refs, kRefsAttrs)) {
    return false;
  }
  std::vector<std::uint8_t> items;
  std::size_t count = 0U;
  for (const pugi::xml_node ref : refs.children()) {
    if (!EncodeRef(ref, items)) {
      return false;
    }
    ++count;
  }
  // An empty list has no record.
  if (count != 0U) {
    emit_count_record(out, kBrtBeginDRefs, count);
    out.insert(out.end(), items.begin(), items.end());
    emit_empty_record(out, kBrtEndDRefs);
  }
  return true;
}

bool EncodeConsolidation(const pugi::xml_node& root, std::vector<std::uint8_t>& out) {
  // Excel ignores a loaded `leftLabels`, so it sets no flag here.
  static constexpr std::string_view kRootAttrs[] = {"function", "startLabels", "leftLabels", "topLabels", "link"};
  if (!root || !has_only_attrs(root, kRootAttrs)) {
    return false;
  }
  std::size_t function = kSum;
  if (const pugi::xml_attribute attr = root.attribute("function")) {
    function = 0U;
    while (function < kFunctions.size() && kFunctions[function] != attr.value()) {
      ++function;
    }
    if (function == kFunctions.size()) {
      return false;
    }
  }
  std::uint8_t flags = 0U;
  if (read_xsd_bool(root, "startLabels", false)) {
    flags |= kStartLabels;
  }
  if (read_xsd_bool(root, "topLabels", false)) {
    flags |= kTopLabels;
  }
  if (read_xsd_bool(root, "link", false)) {
    flags |= kLink;
  }
  emit_record(out, kBrtBeginDCon, std::vector<std::uint8_t>{static_cast<std::uint8_t>(function), flags});
  const pugi::xml_node refs = root.first_child();
  if (refs && (refs.next_sibling() || !EncodeRefs(refs, out))) {
    return false;
  }
  emit_empty_record(out, kBrtEndDCon);
  return true;
}

/// Appends the consolidation block of the retained `<dataConsolidate>` child; returns the children it cannot write.
std::size_t EncodeConsolidations(const WorksheetRawExtensions& children, std::vector<std::uint8_t>& block) {
  std::size_t dropped = 0U;
  for (const WorksheetRawChild& child : children) {
    if (!is_raw_child(child, kDataConsolidate)) {
      continue;
    }
    std::vector<std::uint8_t> encoded;
    pugi::xml_document doc;
    // The schema allows one; a second has no place in the block.
    if (!block.empty() || !doc.load_buffer(child.xml.data(), child.xml.size()) ||
        !EncodeConsolidation(doc.child(kDataConsolidate.data()), encoded)) {
      ++dropped;
      continue;
    }
    block = std::move(encoded);
  }
  return dropped;
}

bool PrecedesConsolidation(std::uint16_t type) {
  switch (type) {
    case kBrtSheetProtection:
    case kBrtSheetProtectionIso:
    case kBrtRangeProtection:
    case kBrtRangeProtectionIso:
    case kBrtEndScenMan:
    case kBrtEndAFilter:
    case kBrtEndSortState:
      return true;
    default:
      return false;
  }
}

}  // namespace

std::optional<std::string> decode_data_consolidate(const std::vector<XlsbRecord>& records) {
  if (records.empty() || records.front().type != kBrtBeginDCon || records.front().payload.size != 2U) {
    return std::nullopt;
  }
  const std::uint8_t function = records.front().payload.data[0];
  const std::uint8_t flags = records.front().payload.data[1];
  if (function >= kFunctions.size() || (flags & ~(kStartLabels | kTopLabels | kLink)) != 0) {
    return std::nullopt;
  }
  std::string xml = "<dataConsolidate";
  if (function != kSum) {
    append_xml_attr(xml, "function", kFunctions[function]);
  }
  // `startLabels` is the spelling Excel reads the flag back from.
  if ((flags & kStartLabels) != 0U) {
    append_xml_attr(xml, "startLabels", "1");
  }
  if ((flags & kTopLabels) != 0U) {
    append_xml_attr(xml, "topLabels", "1");
  }
  if ((flags & kLink) != 0U) {
    append_xml_attr(xml, "link", "1");
  }
  if (records.size() == 1U) {
    xml.append("/>");
    return xml;
  }
  const std::size_t count = records.size() - 3U;
  if (records.size() < 4U || records[1].type != kBrtBeginDRefs || records[1].payload.size != 4U ||
      load_u32(records[1].payload.data) != count || records.back().type != kBrtEndDRefs ||
      records.back().payload.size != 0U) {
    return std::nullopt;
  }
  xml.append("><dataRefs");
  append_xml_attr_uint(xml, "count", count);
  xml.append(">");
  for (std::size_t i = 0; i < count; ++i) {
    if (records[i + 2U].type != kBrtDRef || !DecodeRef(records[i + 2U].payload, xml)) {
      return std::nullopt;
    }
  }
  xml.append("</dataRefs></dataConsolidate>");
  return xml;
}

std::size_t unwritten_data_consolidates(const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> scratch;
  return EncodeConsolidations(children, scratch);
}

void splice_data_consolidate(std::vector<std::uint8_t>& before_merges, const WorksheetRawExtensions& children) {
  std::vector<std::uint8_t> block;
  EncodeConsolidations(children, block);
  if (block.empty()) {
    return;
  }
  std::size_t insert_at = 0U;
  bool in_views = false;
  for (const FramedRecord& rec : split_records(before_merges)) {
    if (rec.type == kBrtBeginDCon) {
      return;
    }
    // A custom view's filter is the view's own.
    in_views = (in_views || rec.type == kBrtBeginUserShViews) && rec.type != kBrtEndUserShViews;
    if (!in_views && PrecedesConsolidation(rec.type)) {
      insert_at = rec.end;
    }
  }
  before_merges.insert(before_merges.begin() + static_cast<std::ptrdiff_t>(insert_at), block.begin(), block.end());
}

}  // namespace formulon::io::xlsb
