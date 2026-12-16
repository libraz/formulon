//
// `xl/metadata.xml` and its model. See metadata_xml.h.

#include "io/metadata_xml.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/ooxml/part_dom.h"
#include "io/ooxml_defs.h"
#include "io/rich_values.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"

namespace formulon {
namespace io {
namespace {

constexpr std::string_view kTypeAttrs =
    " minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" "
    "rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\"";

// The XLDAPR block Excel writes for every dynamic-array formula.
bool StandardDynamicArrayBlock(const pugi::xml_node& bk) {
  pugi::xml_node props;
  std::size_t count = 0;
  for (pugi::xml_node ext : child_local(bk, "extLst").children()) {
    for (pugi::xml_node p : ext.children()) {
      props = p;
      ++count;
    }
  }
  return count == 1U && local_name(props) == "dynamicArrayProperties" &&
         std::string_view(props.attribute("fDynamic").value()) == "1" &&
         std::string_view(props.attribute("fCollapsed").as_string("0")) == "0";
}

// A counted element's `count`, when present, equals its element children.
bool CountAgrees(const pugi::xml_node& node) {
  const pugi::xml_attribute count = node.attribute("count");
  if (!count) {
    return true;
  }
  std::size_t children = 0;
  for (pugi::xml_node c : node.children()) {
    children += c.type() == pugi::node_element ? 1U : 0U;
  }
  const std::optional<std::uint32_t> declared = parse_xml_u32_attr_strict(count);
  return declared.has_value() && *declared == children;
}

// `xl/metadata.xml` as a model; on refusal `*reason` names why.
std::optional<MetadataModel> ParseMetadataXmlModel(const std::vector<std::uint8_t>& metadata_xml,
                                                   std::string_view* reason) {
  const auto refuse = [reason](std::string_view why) -> std::optional<MetadataModel> {
    *reason = why;
    return std::nullopt;
  };
  pugi::xml_document doc;
  if (!load_xml_part(doc, metadata_xml, "metadata_xml", "metadata.xml", kNsSpreadsheetMl)) {
    return refuse(kRichFallbackMetadataBlock);
  }
  const pugi::xml_node root = doc.child("metadata");
  MetadataModel model;
  const auto unmodelled = [&model](std::string_view why) {
    if (model.unmodelled.empty()) {
      model.unmodelled = why;
    }
  };
  const pugi::xml_node types = child_local(root, "metadataTypes");
  if (!CountAgrees(types)) {
    return refuse(kRichFallbackMetadataBlock);
  }
  for (pugi::xml_node type : types.children()) {
    const std::string_view name = type.attribute("name").value();
    if (name == kDynamicArrayMetadataType || name == kRichValueMetadataType) {
      if (!add_metadata_type(model, name)) {
        return refuse(kRichFallbackMetadataType);
      }
      continue;
    }
    if (local_name(type) != "metadataType" || name.empty()) {
      return refuse(kRichFallbackMetadataType);
    }
    OpaqueMetadataType opaque{++model.type_count, std::string(name), {}};
    for (pugi::xml_attribute attr = type.first_attribute(); attr; attr = attr.next_attribute()) {
      if (std::string_view(attr.name()) != "name") {
        opaque.attributes.emplace_back(attr.name(), attr.value());
      }
    }
    model.opaque_types.push_back(std::move(opaque));
  }
  bool cell_list_seen = false;
  bool value_list_seen = false;
  for (pugi::xml_node child : root.children()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    const std::string_view element = local_name(child);
    const std::string_view name = child.attribute("name").value();
    if (element == "metadataTypes") {
      continue;
    }
    if (!CountAgrees(child)) {
      return refuse(kRichFallbackMetadataBlock);
    }
    if (element == "futureMetadata" && name == kDynamicArrayMetadataType) {
      std::size_t blocks = 0;
      bool standard = model.dynamic_type != 0U && model.dynamic_blocks == 0U;
      for (pugi::xml_node bk : child.children()) {
        standard = standard && StandardDynamicArrayBlock(bk);
        ++blocks;
      }
      if (standard && blocks == 1U) {
        model.dynamic_blocks = 1U;
      } else {
        unmodelled(kRichFallbackMetadataBlock);
      }
    } else if (element == "futureMetadata" && name == kRichValueMetadataType) {
      if (model.rich_type == 0U || !model.rich_blocks.empty()) {
        unmodelled(kRichFallbackMetadataBlock);
      }
      for (pugi::xml_node bk : child.children()) {
        pugi::xml_node ext = child_local(child_local(bk, "extLst"), "ext");
        const pugi::xml_node rvb = child_local(ext, "rvb");
        const std::optional<std::uint32_t> i = parse_xml_u32_attr_strict(rvb.attribute("i"));
        if (!i) {
          unmodelled(kRichFallbackMetadataBlock);
        }
        for (pugi::xml_attribute attr = rvb.first_attribute(); attr; attr = attr.next_attribute()) {
          const std::string_view attr_name = attr.name();
          if (attr_name != "i" && attr_name.compare(0, 5, "xmlns") != 0) {
            unmodelled(kRichFallbackRvbAttribute);
          }
        }
        // A block the model does not carry still holds its place, so later entries keep their ids.
        model.rich_blocks.push_back(i.value_or(0U));
      }
    } else if (element == "cellMetadata" || element == "valueMetadata") {
      const bool cell = element == "cellMetadata";
      bool& seen = cell ? cell_list_seen : value_list_seen;
      if (seen) {
        return refuse(kRichFallbackMetadataBlock);
      }
      seen = true;
      for (pugi::xml_node bk : child.children()) {
        std::optional<MetadataEntry> entry;
        std::size_t pairs = 0;
        for (pugi::xml_node rc = child_local(bk, "rc"); rc; rc = rc.next_sibling()) {
          const std::optional<std::uint32_t> type = parse_xml_u32_attr_strict(rc.attribute("t"));
          const std::optional<std::uint32_t> id = parse_xml_u32_attr_strict(rc.attribute("v"));
          if (local_name(rc) != "rc" || !type || !id) {
            return refuse(kRichFallbackMetadataBlock);
          }
          // An entry naming several types keeps its XLDAPR pair, else its first.
          if (!entry.has_value() || (cell && *type == model.dynamic_type && model.dynamic_type != 0U)) {
            entry = MetadataEntry{*type, *id};
          }
          ++pairs;
        }
        if (!entry.has_value()) {
          return refuse(kRichFallbackMetadataBlock);
        }
        if (pairs != 1U) {
          unmodelled(kRichFallbackMetadataBlock);
        }
        // A rich-value entry names a block declared before it.
        if (!cell && model.rich_type != 0U && entry->type == model.rich_type && entry->id >= model.rich_blocks.size()) {
          return refuse(kRichFallbackMetadataBlock);
        }
        (cell ? model.cell_entries : model.value_entries).push_back(*entry);
      }
    } else {
      unmodelled(kRichFallbackMetadataBlock);
    }
  }
  return model;
}

}  // namespace

MetadataModel metadata_model(bool dynamic_arrays, std::size_t rich_values, bool rich_first) {
  MetadataModel model;
  const auto add_dynamic = [&]() {
    if (dynamic_arrays) {
      model.dynamic_type = ++model.type_count;
      model.dynamic_blocks = 1U;
      model.cell_entries.push_back({model.dynamic_type, 0U});
    }
  };
  const auto add_rich = [&]() {
    if (rich_values != 0U) {
      model.rich_type = ++model.type_count;
      for (std::size_t i = 0; i < rich_values; ++i) {
        model.rich_blocks.push_back(static_cast<std::uint32_t>(i));
        model.value_entries.push_back({model.rich_type, static_cast<std::uint32_t>(i)});
      }
    }
  };
  if (rich_first) {
    add_rich();
    add_dynamic();
  } else {
    add_dynamic();
    add_rich();
  }
  return model;
}

bool add_metadata_type(MetadataModel& model, std::string_view name) {
  const bool dynamic = name == kDynamicArrayMetadataType;
  std::uint32_t& slot = dynamic ? model.dynamic_type : model.rich_type;
  if ((!dynamic && name != kRichValueMetadataType) || slot != 0U) {
    return false;
  }
  slot = ++model.type_count;
  return true;
}

RichValueMetadata resolve_metadata(const MetadataModel& model) {
  RichValueMetadata out;
  out.value_entries = model.value_entries.size();
  if (!model.opaque_types.empty() || !model.unmodelled.empty()) {
    return out;
  }
  for (const MetadataEntry& e : model.cell_entries) {
    if (model.dynamic_type == 0U || e.type != model.dynamic_type || e.id != 0U) {
      return out;
    }
  }
  for (const MetadataEntry& e : model.value_entries) {
    if (model.rich_type == 0U || e.type != model.rich_type || e.id >= model.rich_blocks.size()) {
      out.vm_rv.clear();
      return out;
    }
    out.vm_rv.push_back(model.rich_blocks[e.id]);
  }
  out.consumable = true;
  return out;
}

std::uint32_t dynamic_array_cell_entry(const MetadataModel& model) {
  if (model.dynamic_type == 0U) {
    return 0U;
  }
  for (std::size_t i = 0; i < model.cell_entries.size(); ++i) {
    if (model.cell_entries[i].type == model.dynamic_type) {
      return static_cast<std::uint32_t>(i + 1U);
    }
  }
  return 0U;
}

bool operator==(const OpaqueMetadataType& a, const OpaqueMetadataType& b) noexcept {
  return a.ordinal == b.ordinal && a.name == b.name && a.attributes == b.attributes && a.flags == b.flags &&
         a.min_supported_version == b.min_supported_version;
}

bool operator==(const MetadataEntry& a, const MetadataEntry& b) noexcept {
  return a.type == b.type && a.id == b.id;
}

bool operator==(const MetadataModel& a, const MetadataModel& b) noexcept {
  return a.type_count == b.type_count && a.dynamic_type == b.dynamic_type && a.rich_type == b.rich_type &&
         a.dynamic_blocks == b.dynamic_blocks && a.rich_blocks == b.rich_blocks && a.cell_entries == b.cell_entries &&
         a.value_entries == b.value_entries && a.opaque_types == b.opaque_types && a.unmodelled == b.unmodelled;
}

std::string build_metadata_xml(bool dynamic_arrays, std::size_t rich_values, bool rich_first) {
  return serialize_metadata_xml(metadata_model(dynamic_arrays, rich_values, rich_first));
}

std::string serialize_metadata_xml(const MetadataModel& model) {
  std::string out(kXmlDeclCrLf);
  out.append("<metadata");
  append_xml_ns_decl(out, "", kNsSpreadsheetMl);
  if (model.rich_type != 0U) {
    append_xml_ns_decl(out, "xlrd", kNsRichData);
  }
  if (model.dynamic_type != 0U) {
    append_xml_ns_decl(out, "xda", kNsDynamicArray);
  }
  out.push_back('>');
  append_xml_open_counted(out, "<metadataTypes", model.type_count);
  auto opaque = model.opaque_types.begin();
  for (std::uint32_t t = 1; t <= model.type_count; ++t) {
    if (opaque != model.opaque_types.end() && opaque->ordinal == t) {
      out.append("<metadataType");
      append_xml_attr(out, "name", opaque->name);
      for (const auto& [name, value] : opaque->attributes) {
        append_xml_attr(out, name, value);
      }
      out.append("/>");
      ++opaque;
      continue;
    }
    const bool dynamic = t == model.dynamic_type;
    out.append("<metadataType name=\"")
        .append(dynamic ? kDynamicArrayMetadataType : kRichValueMetadataType)
        .append("\"")
        .append(kTypeAttrs)
        .append(dynamic ? " cellMeta=\"1\"/>" : "/>");
  }
  out.append("</metadataTypes>");
  const auto append_dynamic = [&]() {
    if (model.dynamic_blocks != 0U) {
      append_xml_open_counted(out, "<futureMetadata name=\"XLDAPR\"", model.dynamic_blocks);
      for (std::size_t i = 0; i < model.dynamic_blocks; ++i) {
        out.append(
            "<bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">"
            "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk>");
      }
      out.append("</futureMetadata>");
    }
  };
  const auto append_rich = [&]() {
    if (!model.rich_blocks.empty()) {
      append_xml_open_counted(out, "<futureMetadata name=\"XLRICHVALUE\"", model.rich_blocks.size());
      for (const std::uint32_t rv : model.rich_blocks) {
        out.append("<bk><extLst><ext uri=\"{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}\"><xlrd:rvb");
        append_xml_attr_uint(out, "i", rv);
        out.append("/></ext></extLst></bk>");
      }
      out.append("</futureMetadata>");
    }
  };
  // Future-metadata blocks follow the type order.
  if (model.rich_type != 0U && model.rich_type < model.dynamic_type) {
    append_rich();
    append_dynamic();
  } else {
    append_dynamic();
    append_rich();
  }
  const auto append_entries = [&out](const char* open, const char* close, const std::vector<MetadataEntry>& entries) {
    if (entries.empty()) {
      return;
    }
    append_xml_open_counted(out, open, entries.size());
    for (const MetadataEntry& e : entries) {
      out.append("<bk><rc");
      append_xml_attr_uint(out, "t", e.type);
      append_xml_attr_uint(out, "v", e.id);
      out.append("/></bk>");
    }
    out.append(close);
  };
  append_entries("<cellMetadata", "</cellMetadata>", model.cell_entries);
  append_entries("<valueMetadata", "</valueMetadata>", model.value_entries);
  out.append("</metadata>");
  return out;
}
std::optional<MetadataModel> parse_metadata_xml_model(const std::vector<std::uint8_t>& metadata_xml) {
  std::string_view reason;
  return ParseMetadataXmlModel(metadata_xml, &reason);
}

RichValueMetadata parse_metadata_xml(const std::vector<std::uint8_t>& metadata_xml) {
  RichValueMetadata out;
  const std::optional<MetadataModel> model = ParseMetadataXmlModel(metadata_xml, &out.fallback_reason);
  if (!model.has_value()) {
    return out;
  }
  out = resolve_metadata(*model);
  if (!out.consumable) {
    out.fallback_reason = !model->opaque_types.empty() ? kRichFallbackMetadataType
                          : !model->unmodelled.empty() ? model->unmodelled
                                                       : kRichFallbackMetadataBlock;
  }
  return out;
}

std::uint32_t xldapr_cell_metadata_index(const std::vector<std::uint8_t>& metadata_xml) {
  const std::optional<MetadataModel> model = parse_metadata_xml_model(metadata_xml);
  return model.has_value() ? dynamic_array_cell_entry(*model) : 0U;
}

}  // namespace io
}  // namespace formulon
