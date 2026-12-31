#include "io/xlsb/pivot_cache_bridge.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "io/cell_parser.h"
#include "io/ooxml_defs.h"
#include "io/pivot_built_defaults.h"
#include "io/sqref_text.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/pivot_cache_bridge_internal.h"
#include "io/xlsb/pivot_cache_definition_records.h"
#include "io/xlsb/pivot_cache_records.h"
#include "io/xlsb/pivot_calc_item_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_escape.h"
#include "io/xsd_double.h"
#include "pivot/record_access.h"
#include "pugixml.hpp"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using namespace pivot_cache_bridge_detail;
using cache_records::CellKind;

/// Attribute values Excel writes on the root of an xlsx cache definition that carries `xr:uid`.
constexpr std::string_view kXrPrefix = "xr";

/// The cache extLst, as the xlsx reader keeps it, for the x14 extension the definition records hold; the
/// dataSourceClean one is the cache's session state, not kept text.
constexpr std::string_view kExtLstOpen = "<extLst>";
constexpr std::string_view kExtLstClose = "</extLst>";
/// A rich cache's richInfo extension follows the version-info one, its pivotCacheGuid and r:id spliced in between the
/// parts.
constexpr std::string_view kRichInfoExtOpen =
    "<ext uri=\"{2C874A73-7782-4A18-856F-96AC7E287872}\" "
    "xmlns:xprd=\"http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData\"><xprd:richInfo "
    "pivotCacheGuid=\"";
constexpr std::string_view kRichInfoExtRelId = "\" pivotIgnoreInvalidCache=\"1\" r:id=\"";
constexpr std::string_view kRichInfoExtClose = "\"/></ext>";
/// The root attribute of a cache whose records Excel keeps as rich.
constexpr std::string_view kInvalidAttr = "invalid";
constexpr std::string_view kXsdTrue = "1";
/// dataSourceClean payload of the `1` text, the only one Excel's parts show.
constexpr std::uint8_t kDataSourceCleanTrue = 1U;

/// The character data of an element whose content is `text` (references resolved), or nullopt when it is not text.
std::optional<std::string> XmlElementText(std::string_view text) {
  std::string wrapped = "<t>";
  wrapped.append(text).append("</t>");
  pugi::xml_document doc;
  if (!doc.load_buffer(wrapped.data(), wrapped.size(), pugi::parse_default | pugi::parse_ws_pcdata)) {
    return std::nullopt;
  }
  return std::string(doc.first_child().text().get());
}

std::string RefreshedDateText(double value) {
  std::string text;
  append_xml_number(text, value);
  return text;
}

void ReadRoot(const pcd::Document& doc, pivot::PivotCache& cache) {
  std::vector<std::pair<std::string, std::string>>& attrs = cache.mutable_passthrough_attrs();
  if (doc.uid) {
    attrs.emplace_back("xmlns:mc", std::string(kNsMarkupCompat));
    attrs.emplace_back("xmlns:xr", std::string(kNsXr));
    attrs.emplace_back("mc:Ignorable", std::string(kXrPrefix));
  }
  // Without rich records `invalid` marks the saved records invalid, which the cache models.
  const bool invalid = (doc.flags & pcd::kCacheInvalid) != 0U;
  if (invalid && doc.rich) {
    attrs.emplace_back(std::string(kInvalidAttr), std::string(kXsdTrue));
  }
  if (doc.refreshed_by) {
    attrs.emplace_back("refreshedBy", *doc.refreshed_by);
  }
  attrs.emplace_back("refreshedDate", RefreshedDateText(doc.refreshed_date));
  attrs.emplace_back("createdVersion", std::to_string(doc.created_version));
  attrs.emplace_back("refreshedVersion", std::to_string(doc.refreshed_version));
  attrs.emplace_back("minRefreshableVersion", std::to_string(doc.min_refreshable_version));
  if (doc.uid) {
    attrs.emplace_back("xr:uid", FormatGuid(doc.uid->data()));
  }
  cache.set_save_data((doc.flags & pcd::kCacheSaveData) != 0U);
  cache.set_records_invalid(invalid && !doc.rich);
  if (!cache.save_data() || cache.records_invalid()) {
    cache.set_unsaved_record_count(doc.record_count);
  }
  if (doc.missing_items_limit != 0xFFFFFFFFU) {
    cache.set_missing_items_limit(doc.missing_items_limit);
  }
  if ((doc.flags & pcd::kCacheRefreshOnLoad) != 0U) {
    cache.set_refresh_on_load(true);
  }
  cache.mutable_cache_source_attrs().emplace_back("type", "worksheet");
  if (doc.source.connection_id != 0U) {
    cache.mutable_cache_source_attrs().emplace_back("connectionId", std::to_string(doc.source.connection_id));
  }
  pivot::WorksheetSource& source = cache.mutable_worksheet_source();
  source.present = true;
  source.sheet = doc.source.sheet;
  source.name = doc.source.name;
  if (doc.source.name.empty()) {
    source.ref = format_sqref_text({doc.source.ref});
  }
}

Expected<void, Error> ReadExtLst(const pcd::Document& doc, pivot::PivotCache& cache) {
  // dataSourceClean is session state: every load starts clean whatever the file says.
  if (doc.data_source_clean && *doc.data_source_clean != kDataSourceCleanTrue) {
    return Unmeasured("dataSourceClean other than 1");
  }
  if (doc.has_pcd14) {
    std::string& xml = cache.mutable_trailing_children_after_calculated_xml();
    xml.append(kExtLstOpen).append(kCache14Ext);
    if (!doc.last_refresh_features.empty()) {
      xml.append(kCacheVersionExtOpen);
      for (const std::string& feature : doc.last_refresh_features) {
        xml.append(kRefreshFeatureOpen);
        AppendXmlEscaped(xml, feature);
        xml.append(kRefreshFeatureClose);
      }
      xml.append(kCacheVersionExtClose);
    }
    if (doc.rich) {
      xml.append(kRichInfoExtOpen).append(FormatGuid(doc.rich->cache_guid.data()));
      xml.append(kRichInfoExtRelId).append(doc.rich->records_rel_id).append(kRichInfoExtClose);
    }
    xml.append(kExtLstClose);
  } else if (!doc.last_refresh_features.empty() || doc.rich) {
    return Unmeasured("cache version info or richInfo without the x14 cache definition");
  }
  return Expected<void, Error>::Ok();
}

bool WriteRoot(const pivot::PivotCache& cache, pcd::Document* doc) {
  enum : unsigned {
    kBy = 1U,
    kDate = 2U,
    kCreated = 4U,
    kRefreshed = 8U,
    kMinRefreshable = 16U,
    // A cache no refresh dated keeps refreshedDate 0, as Excel saves one.
    kRequired = kCreated | kRefreshed | kMinRefreshable,
    kNsMc = 32U,
    kNsXrDecl = 64U,
    kIgnorable = 128U,
    kUidBookkeeping = 224U,
    kInvalid = 256U,
  };
  unsigned seen = 0;
  if (cache_built_in_memory(cache)) {
    // What Excel's re-save of the xlsx writer's part holds: refreshedDate 0 and no refreshedBy.
    doc->created_version = kBuiltCacheCreatedVersion;
    doc->refreshed_version = kBuiltCacheRefreshedVersion;
    doc->min_refreshable_version = kBuiltCacheMinRefreshableVersion;
    seen = kRequired;
  }
  const auto take = [&seen](unsigned bit) {
    if ((seen & bit) != 0U) {
      return false;
    }
    seen |= bit;
    return true;
  };
  const auto version = [](std::string_view text, std::uint8_t* out) {
    const std::optional<std::uint32_t> v = ParseUnsigned(text, 0xFFU);
    if (v) {
      *out = static_cast<std::uint8_t>(*v);
    }
    return v.has_value();
  };
  for (const auto& [name, value] : cache.passthrough_attrs()) {
    bool ok = false;
    if (name == "xmlns:mc") {
      ok = take(kNsMc) && value == kNsMarkupCompat;
    } else if (name == "xmlns:xr") {
      ok = take(kNsXrDecl) && value == kNsXr;
    } else if (name == "mc:Ignorable") {
      ok = take(kIgnorable) && value == kXrPrefix;
    } else if (name == kInvalidAttr) {
      ok = take(kInvalid) && parse_xsd_bool(value, false);
    } else if (name == "refreshedBy") {
      ok = take(kBy);
      doc->refreshed_by = value;
    } else if (name == "refreshedDate") {
      ok = take(kDate) && parse_xsd_double(value, &doc->refreshed_date) &&
           RefreshedDateText(doc->refreshed_date) == value;
    } else if (name == "createdVersion") {
      ok = take(kCreated) && version(value, &doc->created_version);
    } else if (name == "refreshedVersion") {
      ok = take(kRefreshed) && version(value, &doc->refreshed_version);
    } else if (name == "minRefreshableVersion") {
      ok = take(kMinRefreshable) && version(value, &doc->min_refreshable_version);
    } else if (name == "xr:uid") {
      std::array<std::uint8_t, kGuidBytes> guid{};
      ok = !doc->uid.has_value() && ParseGuid(value, guid);
      doc->uid = guid;
    }
    if (!ok) {
      return false;
    }
  }
  // The namespace bookkeeping is read exactly when the uid is, so any other combination would not read back.
  const unsigned bookkeeping = seen & kUidBookkeeping;
  // Every Excel save of a cache without its data names the user who refreshed it.
  if ((seen & kRequired) != kRequired || bookkeeping != (doc->uid ? kUidBookkeeping : 0U) ||
      (!cache.save_data() && !doc->refreshed_by)) {
    return false;
  }
  const bool refresh_on_load = cache.refresh_on_load() || built_cache_refreshes_on_load(cache);
  // Records kept unread are written back, so the cache is not saved invalid for them.
  const bool invalid = (seen & kInvalid) != 0U || (cache.records_invalid() && cache.unread_records_xlsb().empty());
  doc->flags = static_cast<std::uint8_t>(pcd::kCacheEnableRefresh | (cache.save_data() ? pcd::kCacheSaveData : 0U) |
                                         (refresh_on_load ? pcd::kCacheRefreshOnLoad : 0U) |
                                         (invalid ? pcd::kCacheInvalid : 0U));
  if (const std::optional<std::uint32_t> limit = cache.missing_items_limit(); limit) {
    if (*limit == 0xFFFFFFFFU) {
      return false;
    }
    doc->missing_items_limit = *limit;
  }
  for (const auto& [name, value] : cache.cache_source_attrs()) {
    if (name == "type") {
      if (value != "worksheet") {
        return false;
      }
    } else if (name == "connectionId") {
      const std::optional<std::uint32_t> id = ParseUnsigned(value, 0xFFFFFFFFU);
      if (!id) {
        return false;
      }
      doc->source.connection_id = *id;
    } else {
      return false;
    }
  }
  const pivot::WorksheetSource& source = cache.worksheet_source();
  if (!cache.cache_source_children_xml().empty() || !source.present) {
    return false;
  }
  // A defined name or table is written by its name alone, with the sheet of a sheet-scoped name.
  if (!source.name.empty()) {
    if (!source.ref.empty()) {
      return false;
    }
    doc->source.name = source.name;
    doc->source.sheet = source.sheet;
    return true;
  }
  if (source.sheet.empty() || !parse_a1_range(source.ref, &doc->source.ref) ||
      format_sqref_text({doc->source.ref}) != source.ref) {
    return false;
  }
  doc->source.sheet = source.sheet;
  return true;
}

bool WriteExtLst(const pivot::PivotCache& cache, pcd::Document* doc) {
  if (!cache.trailing_children_xml().empty()) {
    return false;
  }
  if (cache.source_clean()) {
    doc->data_source_clean = kDataSourceCleanTrue;
  }
  const std::string extensions = with_saved_cache_extensions(cache);
  std::string_view xml = extensions;
  if (xml.empty()) {
    return true;
  }
  const auto consume = [&xml](std::string_view part) {
    if (xml.substr(0, part.size()) != part) {
      return false;
    }
    xml.remove_prefix(part.size());
    return true;
  };
  if (!consume(kExtLstOpen)) {
    return false;
  }
  doc->has_pcd14 = consume(kCache14Ext);
  if (consume(kCacheVersionExtOpen)) {
    while (consume(kRefreshFeatureOpen)) {
      const std::string_view text = xml.substr(0, xml.find('<'));
      std::optional<std::string> feature = XmlElementText(text);
      if (!feature) {
        return false;
      }
      doc->last_refresh_features.push_back(std::move(*feature));
      xml.remove_prefix(text.size());
      if (!consume(kRefreshFeatureClose)) {
        return false;
      }
    }
    if (doc->last_refresh_features.empty() || !consume(kCacheVersionExtClose)) {
      return false;
    }
  }
  if (xml.substr(0, kRichInfoExtOpen.size()) == kRichInfoExtOpen) {
    constexpr std::size_t kGuidTextSize = 38;
    pcd::RichInfo rich;
    if (!consume(kRichInfoExtOpen) || !ParseGuid(xml.substr(0, kGuidTextSize), rich.cache_guid)) {
      return false;
    }
    xml.remove_prefix(kGuidTextSize);
    if (!consume(kRichInfoExtRelId)) {
      return false;
    }
    const std::size_t end = xml.find('"');
    if (end == std::string_view::npos) {
      return false;
    }
    rich.records_rel_id = std::string(xml.substr(0, end));
    xml.remove_prefix(end);
    if (!consume(kRichInfoExtClose)) {
      return false;
    }
    doc->rich = std::move(rich);
  }
  return consume(kExtLstClose) && xml.empty() && doc->has_pcd14;
}

/// `pivot_cache_from_xlsb`, or with `keep_records_unread` the cache without reading `records_part`: it is kept as
/// read, with the records invalid and the definition's record count.
Expected<pivot::PivotCache, Error> CacheFromXlsb(ByteSpan definition_part, ByteSpan records_part, bool date1904,
                                                 bool keep_records_unread, const std::vector<XlsbName>& names) {
  ASSIGN_OR_RETURN(const pcd::Document doc, decode_pivot_cache_definition(definition_part));
  // The records of an invalid cache are not the cache, so a part its header names is not read.
  const bool holds_records =
      (doc.flags & pcd::kCacheSaveData) != 0U && ((doc.flags & pcd::kCacheInvalid) == 0U || doc.rich.has_value());
  cache_records::PivotCacheRecordsDoc records;
  if (holds_records && !keep_records_unread) {
    ASSIGN_OR_RETURN(const std::vector<CellKind> kinds, cell_kinds_of_cache_definition(definition_part));
    ASSIGN_OR_RETURN(records, decode_pivot_cache_records(records_part, kinds));
    if (records.rows.size() != doc.record_count) {
      return Corrupt("definition record count does not match the records part");
    }
  }
  pivot::PivotCache cache;
  ReadRoot(doc, cache);
  for (const pcd::Field& in : doc.fields) {
    ASSIGN_OR_RETURN(pivot::PivotCacheField field, ReadField(in, cache, date1904));
    cache.mutable_fields().push_back(std::move(field));
  }
  // A calculated field may name any field, so formulas resolve once every field is read.
  for (std::size_t i = 0; i < doc.fields.size(); ++i) {
    if (doc.fields[i].formula_rgce) {
      ASSIGN_OR_RETURN(std::string formula, ReadFieldFormula(doc.fields[i], cache, names));
      cache.mutable_fields()[i].formula = std::move(formula);
    }
  }
  if (!doc.calculated_items.empty()) {
    std::size_t pos = 0;
    ASSIGN_OR_RETURN(const std::vector<pivot_calc::CalcItem> items,
                     pivot_calc::decode_calc_items(doc.calculated_items, &pos));
    if (pos != doc.calculated_items.size()) {
      return Corrupt("calculated items are followed by records outside their block");
    }
    for (const pivot_calc::CalcItem& in : items) {
      ASSIGN_OR_RETURN(pivot::PivotCalculatedItem item, ReadCalcItem(in, cache, names));
      cache.mutable_calculated_items().push_back(std::move(item));
    }
  }
  RETURN_IF_ERROR(ReadExtLst(doc, cache));
  RETURN_IF_ERROR(ReadRecords(records, cache, date1904));
  if (holds_records && keep_records_unread) {
    cache.set_records_invalid(true);
    cache.set_unsaved_record_count(doc.record_count);
    cache.set_unread_records_xlsb(std::vector<std::uint8_t>(records_part.data, records_part.data + records_part.size));
  }
  return cache;
}

}  // namespace

Expected<pivot::PivotCache, Error> pivot_cache_from_xlsb(ByteSpan definition_part, ByteSpan records_part, bool date1904,
                                                         const std::vector<XlsbName>& names) {
  return CacheFromXlsb(definition_part, records_part, date1904, /*keep_records_unread=*/false, names);
}

Expected<pivot::PivotCache, Error> pivot_cache_keeping_unread_records(ByteSpan definition_part, ByteSpan records_part,
                                                                      bool date1904,
                                                                      const std::vector<XlsbName>& names) {
  return CacheFromXlsb(definition_part, records_part, date1904, /*keep_records_unread=*/true, names);
}

std::vector<std::uint8_t> with_saved_version_info(const std::vector<std::uint8_t>& definition) {
  const std::vector<FramedRecord> recs = split_records(definition);
  const auto insert_at = [&definition](std::size_t at, const std::vector<std::uint8_t>& bytes) {
    std::vector<std::uint8_t> out(definition);
    out.insert(out.begin() + static_cast<std::ptrdiff_t>(at), bytes.begin(), bytes.end());
    return out;
  };
  std::vector<std::uint8_t> stamp;
  emit_version_info_feature(stamp, kAutorefreshFeature);
  for (std::size_t i = 0; i < recs.size(); ++i) {
    if (recs[i].type != pivot_records::kBeginPCDVersionInfo) {
      continue;
    }
    std::size_t end = i + 1U;
    for (; end < recs.size() && recs[end].type == pivot_records::kVersionInfoFeature; ++end) {
      if (std::equal(stamp.begin(), stamp.end(), definition.begin() + static_cast<std::ptrdiff_t>(recs[end].begin),
                     definition.begin() + static_cast<std::ptrdiff_t>(recs[end].end))) {
        return definition;
      }
    }
    return end < recs.size() && recs[end].type == pivot_records::kEndPCDVersionInfo ? insert_at(recs[end].begin, stamp)
                                                                                    : definition;
  }
  for (std::size_t i = 0; i + 1U < recs.size(); ++i) {
    if (recs[i].type == pivot_records::kEndPCD14 && recs[i + 1U].type == kFrtEnd) {
      std::vector<std::uint8_t> block;
      emit_version_info(block, {std::string(kAutorefreshFeature)});
      return insert_at(recs[i + 1U].end, block);
    }
  }
  return definition;
}

Expected<XlsbPivotCacheParts, Error> pivot_cache_to_xlsb(const pivot::PivotCache& cache,
                                                         pivot::ParsedCacheFormulas formulas, bool date1904,
                                                         ExcelHost host, std::string_view records_rel_id,
                                                         const PivotCacheWritePlan* plan, const NameTable& names) {
  const auto slot = [](std::vector<std::optional<pivot::ParsedFormula>>& parsed,
                       std::size_t index) -> std::optional<pivot::ParsedFormula>* {
    return index < parsed.size() ? &parsed[index] : nullptr;
  };
  pcd::Document doc;
  if (!WriteRoot(cache, &doc) || !WriteExtLst(cache, &doc)) {
    return NotWritable();
  }
  // An invalid cache is saved without its records, unless it keeps an unread records stream; one holding a record
  // whose index does not read is saved invalid with its records stopped there, as Excel saves it.
  const bool unread_records = !cache.unread_records_xlsb().empty();
  const bool holds_records = cache.save_data() && (!cache.records_invalid() || unread_records);
  if (holds_records &&
      std::any_of(cache.records().begin(), cache.records().end(), pivot::record_has_unreadable_index)) {
    if (doc.rich) {
      return NotWritable();
    }
    doc.flags = static_cast<std::uint8_t>(doc.flags | pcd::kCacheInvalid);
  }
  // A rich cache names its records in richInfo, which must name the relationship the writer relates them under.
  if (doc.rich) {
    if (doc.rich->records_rel_id != records_rel_id) {
      return NotWritable();
    }
  } else if (holds_records) {
    doc.records_rel_id = std::string(records_rel_id);
  }
  if (static_cast<std::uint64_t>(cache.record_count_to_save()) > 0xFFFFFFFFULL) {
    return NotWritable();
  }
  doc.record_count = static_cast<std::uint32_t>(cache.record_count_to_save());
  for (std::size_t i = 0; i < cache.fields().size(); ++i) {
    pcd::Field field;
    const PivotCacheFieldWritePlan* field_plan = field_write_plan(plan, i);
    RETURN_IF_ERROR(
        WriteField(cache.fields()[i], field_plan, slot(formulas.fields, i), cache, date1904, host, names, &field));
    doc.fields.push_back(std::move(field));
  }
  if (!cache.calculated_items().empty()) {
    std::vector<pivot_calc::CalcItem> items;
    for (std::size_t i = 0; i < cache.calculated_items().size(); ++i) {
      pivot_calc::CalcItem item;
      if (!WriteCalcItem(cache.calculated_items()[i], slot(formulas.items, i), cache, host, names, &item)) {
        return NotWritable();
      }
      items.push_back(std::move(item));
    }
    pivot_calc::encode_calc_items(items, &doc.calculated_items);
  }
  XlsbPivotCacheParts parts;
  parts.definition = encode_pivot_cache_definition(doc);
  const ByteSpan definition{parts.definition.data(), parts.definition.size()};
  // The codec encodes any flag or record kind; only a layout it decodes has an Excel-saved sample.
  if (!decode_pivot_cache_definition(definition)) {
    return NotWritable();
  }
  if (unread_records && holds_records) {
    parts.records = cache.unread_records_xlsb();
  } else if (holds_records) {
    ASSIGN_OR_RETURN(parts.records, WriteRecords(cache, definition, date1904, plan));
  }
  return parts;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
